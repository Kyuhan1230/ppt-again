import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {randomUUID} from 'node:crypto';
import {isDeepStrictEqual} from 'node:util';
import {createJobStore} from './job-store.mjs';
import {createSessionManager} from './session.mjs';
import {runConversion} from './job-runner.mjs';
import {diagnostic} from './model.mjs';
import {publicDiagnostic} from './public-diagnostics.mjs';
import {writeErrorLog,writeConversionLog} from './error-log.mjs';
import {isPartialSlideError} from './partial-policy.mjs';
import {validSizePolicy} from './size-policy-input.mjs';
import {publicPaginationReport} from './pagination-report.mjs';
const root=fileURLToPath(new URL('../../',import.meta.url));
const json=(res,status,data)=>{if(res.destroyed)return;res.writeHead(status,{'content-type':'application/json; charset=utf-8','cache-control':'no-store','x-content-type-options':'nosniff'});res.end(JSON.stringify(data));};
const pptxMime='application/vnd.openxmlformats-officedocument.presentationml.presentation';
const validOperationId=value=>typeof value==='string'&&/^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i.test(value);
const mime={'.html':'text/html; charset=utf-8','.js':'text/javascript; charset=utf-8','.css':'text/css; charset=utf-8'};
const downloadName=job=>(job.fileName.replace(/[\\/]/g,'_').replace(/[\x00-\x1f\x7f<>:"|?*]/g,'_').replace(/\.(?:html?|pptx)$/i,'').slice(0,120).toWellFormed()||'slides')+(job.partialExport?'-partial':'')+'.'+(job.targetType??'pptx');
function partialSlides(job){
  const measured=job.measured,slides=measured?.model?.slides??[],errors=(measured?.diagnostics??[]).filter(d=>d.severity==='error'),ids=new Set(slides.map(s=>s.id));
  if(job.pageMode==='paginate'||job.sourceType!=='html'||job.targetType!=='pptx'||!errors.length||ids.size!==slides.length||errors.some(d=>!isPartialSlideError(d,ids)))return null;
  const blocked=new Set(errors.map(d=>d.slideId)),included=slides.filter(s=>!blocked.has(s.id));
  if(!included.length||included.length===slides.length)return null;
  return {included,excludedSlideNumbers:slides.flatMap((s,i)=>blocked.has(s.id)?[i+1]:[])};
}
function editableCharts(job){
  if(job.sourceType!=='html'||!job.input?.source?.html||!job.measured?.model||job.measured.diagnostics.some(d=>d.severity==='error'))return [];
  const charts=[];
  for(const [index,slide] of job.measured.model.slides.entries()){
    let number=0;
    for(const node of slide.nodes)if(node.kind==='image'&&node.content?.preservedNative?.kind==='chart')charts.push({index:charts.length,slideNumber:index+1,number:++number,slide,node});
  }
  return charts;
}
// A resized slide may have a solid source background drawn over its margins.
// The isolated chart preview needs the color actually under the chart.
function chartPreviewBackground(slide,box){
  const unavailable=()=>{throw Object.assign(new Error('차트 뒤의 배경을 하나의 색으로 확인할 수 없습니다.'),{code:'CHART_PREVIEW_BACKGROUND_UNSUPPORTED',chartPreviewBackgroundUnsupported:true});};
  const solid=(background,fallback)=>{
    if(background!==undefined&&(!background||typeof background!=='object'||Array.isArray(background)||Object.entries(background).some(([key,value])=>value!=null&&!['color','image'].includes(key))||background.image!=null&&background.image!=='none'))unavailable();
    const value=background?.color??fallback;if(typeof value!=='string')unavailable();
    if(value==='transparent')return {value,r:0,g:0,b:0,a:0};
    let match=/^#([\da-f]{3}|[\da-f]{4}|[\da-f]{6}|[\da-f]{8})$/i.exec(value);
    if(match){let hex=match[1];if(hex.length===3||hex.length===4)hex=[...hex].map(c=>c+c).join('');return {value,r:parseInt(hex.slice(0,2),16),g:parseInt(hex.slice(2,4),16),b:parseInt(hex.slice(4,6),16),a:hex.length===8?parseInt(hex.slice(6),16)/255:1};}
    match=/^rgba?\(([^)]+)\)$/i.exec(value);
    if(match){const nums=match[1].split(/[, /]+/).filter(Boolean).map(Number);if(nums.length===3||nums.length===4){const [r,g,b,a=1]=nums;if([r,g,b].every(n=>Number.isFinite(n)&&n>=0&&n<=255)&&Number.isFinite(a)&&a>=0&&a<=1)return {value,r,g,b,a};}}
    return unavailable();
  };
  const fit=slide.fitBackground;
  if(!fit)return solid(slide.background,'#fff').value;
  const bounds=fit.boxCssPx;
  if(!bounds||!box||![bounds,box].every(b=>['x','y','w','h'].every(k=>Number.isFinite(b[k]))&&b.w>0&&b.h>0))return unavailable();
  const inside=box.x>=bounds.x&&box.y>=bounds.y&&box.x+box.w<=bounds.x+bounds.w&&box.y+box.h<=bounds.y+bounds.h;
  const outside=box.x+box.w<=bounds.x||box.y+box.h<=bounds.y||box.x>=bounds.x+bounds.w||box.y>=bounds.y+bounds.h;
  if(outside)return solid(slide.background,'#fff').value;
  if(!inside)return unavailable();
  if(!fit.background)return unavailable();
  const front=solid(fit.background,'transparent');if(front.a===1)return front.value;
  const back=solid(slide.background,'#fff');if(front.a===0)return back.value;if(back.a===0)return front.value;
  const alpha=front.a+back.a*(1-front.a);
  const mix=key=>Math.round((front[key]*front.a+back[key]*back.a*(1-front.a))/alpha);
  return `rgba(${mix('r')}, ${mix('g')}, ${mix('b')}, ${alpha})`;
}
function decodeBase64(value,maxBytes){
  const fail=statusCode=>{throw Object.assign(new Error('잘못된 파일 바이트입니다.'),{statusCode});};
  if(typeof value!=='string')fail(400);
  if(value.length>4*Math.ceil(maxBytes/3))fail(413);
  if(value.length%4||!/^[A-Za-z0-9+/]*={0,2}$/.test(value)||value&&Buffer.from(value.slice(-4),'base64').toString('base64')!==value.slice(-4))fail(400);
  const bytes=Buffer.from(value,'base64');if(bytes.length>maxBytes)fail(413);return bytes;
}
async function readBody(req,limit) {
  let size=0;const chunks=[];
  for await(const c of req){size+=c.length;if(size>limit){const e=new Error('입력 크기 제한을 초과했습니다.');e.statusCode=413;throw e;}chunks.push(c);}
  try{return JSON.parse(Buffer.concat(chunks).toString('utf8'));}catch{const e=new Error('올바른 JSON 입력이 필요합니다.');e.statusCode=400;throw e;}
}
export function summarizeJob(job,{developmentReports=false}={}) {
  const sourceType=job.sourceType??'html',targetType=job.targetType??'pptx';
  if(job.inspection&&!job.measured)return {id:job.id,fileName:job.fileName,sourceType,targetType,status:job.selecting?'analyzing':'selection-required',inspection:job.inspection,previewUrl:job.inspectionPreview?`/api/jobs/${job.id}/inspection.png`:null,exportAvailable:false,diagnostics:[],slides:[]};
  if(!job.measured)return {id:job.id,sourceType,targetType,status:'analyzing',exportAvailable:false,diagnostics:[],slides:[]};
  const measured=job.measured,slideCount=measured.model?.slides.length??0;
  const pagination=job.pageMode==='paginate'?publicPaginationReport(measured.pagination,slideCount):null;
  const analysisFailed=measured.diagnostics.some(d=>d.severity==='error');
  const invalidPagination=job.pageMode==='paginate'&&!analysisFailed&&!pagination;
  const failed=analysisFailed||invalidPagination;
  const diagnostics=invalidPagination
    ?[...measured.diagnostics,diagnostic('PAGINATION_INVALID','분할한 문서 범위를 확인할 수 없습니다.')]
    :job.exportResult?.diagnostics??measured.diagnostics;
  const partial=partialSlides(job);
  const policy=measured.sizePolicy;
  const safePolicy=policy&&policy.targetWidthEmu!==undefined&&policy.targetHeightEmu!==undefined&&validSizePolicy({mode:policy.mode,targetWidthEmu:policy.targetWidthEmu,targetHeightEmu:policy.targetHeightEmu,marginColor:policy.marginColor})&&['original','first-slide','custom'].includes(policy.source)?{
    mode:'contain',targetWidthEmu:policy.targetWidthEmu,targetHeightEmu:policy.targetHeightEmu,marginColor:policy.marginColor,source:policy.source,...(policy.originalAspectMismatch===true?{originalAspectMismatch:true}:{}),
    slides:(Array.isArray(policy.slides)?policy.slides:[]).map((item,i)=>({slideId:`slide-${i+1}`,...Object.fromEntries(['sourceWidth','sourceHeight','scale','physicalScale','offsetX','offsetY','offsetXEmu','offsetYEmu'].filter(key=>Number.isFinite(item?.[key])).map(key=>[key,item[key]]))}))
  }:null;
  return {id:job.id,fileName:job.fileName,sourceType,targetType,status:failed?'failed':'analyzed',profile:job.input.profile,sourceDigest:job.input.source.sha256,
    ...(safePolicy?{sizePolicy:safePolicy}:{}),...(!failed&&pagination?{pagination}:{}),...(measured.environment?.previewKind==='source'?{previewKind:'source'}:{}),
    slideCount,objectCount:measured.model?.slides.flatMap(s=>s.nodes).filter(n=>n.kind!=='group').length??0,
    diagnostics:developmentReports?diagnostics:diagnostics.map(d=>publicDiagnostic(d,measured.model?.slides)),exportAvailable:!failed&&!job.exporting,partialExportAvailable:Boolean(partial&&!job.exporting),partialSlideCount:partial?.included.length??0,excludedSlideNumbers:partial?.excludedSlideNumbers??[],downloadSlideCount:job.partialExport?partial?.included.length??0:measured.model?.slides.length??0,visualQuality:'unmeasured',
    exportStatus:job.exporting?'converting':job.exportResult?.status??'pending',
    downloadUrl:job.exportResult?.status==='generated'?`/api/jobs/${job.id}/download`:null,
    downloadFileName:downloadName(job),objectMapUrl:targetType==='pptx'&&developmentReports&&job.exportResult?.status==='generated'?`/api/jobs/${job.id}/object-map`:null,
    editableCharts:editableCharts(job).map(({index,slideNumber,number})=>({index,slideNumber,number})),editedHtmlUrl:job.chartEdited?`/api/jobs/${job.id}/edited-html`:null,
    slides:measured.model?.slides.map((s,i)=>({id:developmentReports?s.id:`slide-${i+1}`,number:i+1,widthCssPx:s.widthCssPx,heightCssPx:s.heightCssPx,objectCount:s.nodes.filter(n=>n.kind!=='group').length,
      previewUrl:measured.previews.some(p=>p.slideId===s.id)?`/api/jobs/${job.id}/preview/${i+1}.png`:null}))??[]};
}
export async function createHtmlServer({port=42337,host='127.0.0.1',maxBodyBytes=96*1024*1024,developmentReports=false,jobTtlMs=1800000,maxJobBytes=268435456,conversionLimits={},errorLogger=writeErrorLog,conversionLogger=writeConversionLog,chartActionRunner=runConversion,conversionRunner=runConversion}={}) {
  if(host!=='127.0.0.1')throw new Error('HTML 입력 서버는 로컬 루프백에서만 실행합니다.');
  const serveDev=developmentReports?(await import('./dev-reports.mjs')).serveDevelopmentRoute:null;
  const summarize=job=>summarizeJob(job,{developmentReports});
  const sessions=createSessionManager();
  // Client request IDs cover the window before a job ID reaches the browser.
  // Tombstones prevent cancellation racing ahead of the original POST.
  const clientRequests=new Map(),requestToken=/^[a-f0-9]{32}$/;
  const expireRequest=(key,record)=>{
    if(clientRequests.get(key)!==record)return;
    clientRequests.delete(key);clearTimeout(record.timer);record.controller?.abort();
    if(record.request&&!record.request.complete)record.request.destroy();
    if(record.jobId)void jobs.delete(record.ownerId,record.jobId).catch(()=>{});
  };
  const pruneRequests=()=>{const now=Date.now();for(const [key,value] of clientRequests)if(value.expiresAt<=now)expireRequest(key,value);};
  const requestKey=(ownerId,token)=>`${ownerId}:${token}`;
  const reserveRequest=(ownerId,token,state='pending')=>{
    pruneRequests();const key=requestKey(ownerId,token),existing=clientRequests.get(key);
    if(existing)return {key,record:existing,existing:true};
    const activeCount=[...clientRequests.values()].filter(value=>value.ownerId===ownerId&&['pending','running'].includes(value.state)).length;
    if(clientRequests.size>=4096||activeCount>=128)throw Object.assign(new Error('JOB_STORAGE_LIMIT'),{code:'JOB_STORAGE_LIMIT',statusCode:429});
    const record={ownerId,state,controller:new AbortController(),jobId:null,request:null,expiresAt:Date.now()+jobTtlMs};
    record.timer=setTimeout(()=>expireRequest(key,record),jobTtlMs);record.timer.unref();clientRequests.set(key,record);
    return {key,record,existing:false};
  };
  const jobs=createJobStore({ttlMs:jobTtlMs,maxBytes:maxJobBytes,onDispose:async job=>{
    job.abortController?.abort();await job.pending?.catch(()=>{});
    const record=job.clientRequestKey&&clientRequests.get(job.clientRequestKey);
    if(record?.jobId===job.id){record.jobId=null;record.request=null;record.controller=null;if(record.state!=='cancelled')record.state='retired';}
  }});
  let active=0,url;
  const server=http.createServer(async(req,res)=>{
    const requestId=randomUUID();
    let logContext={operation:'http',requestId},conversionPhase=null,logRecorded=false;
    const startedAt=Date.now();
    const respond=async(response,status,data)=>{
      if(!conversionPhase)return json(response,status,data);
      logRecorded=true;
      const outcome=['JOB_CANCELLED','ABORTED'].includes(logContext.error?.code)?'cancelled':status>=400?'failed':conversionPhase==='analyze'?'analyzed':'generated';
      let logSaved=false;
      try{logSaved=await conversionLogger({...logContext,phase:conversionPhase,outcome,statusCode:status,elapsedMs:Date.now()-startedAt})===true;}catch{}
      const result={...data,logSaved,logId:logContext.jobId??requestId};
      if(result.job&&typeof result.job==='object')result.job={...result.job,logSaved,logId:result.logId};
      return json(response,status,result);
    };
    const missing=response=>respond(response,404,{error:'결과가 없거나 만료됐습니다. 다시 분석해 주세요.'});
    try {
      if(req.headers.host!==new URL(url).host)return await respond(res,403,{error:'허용되지 않은 호스트입니다.'});
      if(req.headers.origin&&req.headers.origin!==url)return await respond(res,403,{error:'같은 로컬 화면에서 요청해 주세요.'});
      const route=new URL(req.url,url).pathname;
      if(req.method==='GET'&&route==='/api/session')return await respond(res,200,{csrfToken:sessions.bootstrap(req,res).csrfToken});
      const session=sessions.read(req),ownerId=session?.ownerId;
      if(['POST','DELETE'].includes(req.method)&&route.startsWith('/api/')&&!sessions.permitsWrite(req,session))return await respond(res,403,{error:'화면을 새로 연 뒤 다시 실행해 주세요.'});
      if(req.method==='POST'&&(route==='/api/analyze'||route==='/api/inspect'||/^\/api\/jobs\/[a-f0-9-]+\/select$/.test(route)||route==='/api/export'||route==='/api/chart-edit'))conversionPhase=route==='/api/export'?'export':route==='/api/chart-edit'?'edit':'analyze';
      let clientRequest=null,clientRequestKey=null;
      if(req.method==='POST'&&(route==='/api/analyze'||route==='/api/inspect')&&req.headers['x-job-request-id']!==undefined){
        const token=req.headers['x-job-request-id'];if(typeof token!=='string'||!requestToken.test(token))return await respond(res,400,{error:'올바른 요청 식별자가 필요합니다.'});
        const reserved=reserveRequest(ownerId,token);clientRequest=reserved.record;clientRequestKey=reserved.key;
        if(reserved.existing)return await respond(res,409,{code:clientRequest.state==='cancelled'?'JOB_CANCELLED':'REQUEST_ALREADY_USED',error:clientRequest.state==='cancelled'?'요청이 취소되었습니다.':'이미 사용한 요청 식별자입니다.'});
        clientRequest.request=req;req.once('end',()=>{clientRequest.request=null;});
        res.once('finish',()=>{if(!clientRequest.jobId&&clientRequest.state==='pending'){clientRequest.state='retired';clientRequest.controller=null;clientRequest.request=null;}});
        res.once('close',()=>{if(!res.writableEnded&&clientRequest.state==='pending'){clientRequest.state='cancelled';clientRequest.controller?.abort();}});
      }
      const cancelRequest=/^\/api\/requests\/([a-f0-9]{32})$/.exec(route);
      if(req.method==='DELETE'&&cancelRequest){
        const reserved=reserveRequest(ownerId,cancelRequest[1],'cancelled'),record=reserved.record;record.state='cancelled';record.controller?.abort();if(!reserved.existing)record.controller=null;
        if(record.request&&!record.request.complete)record.request.destroy();
        if(record.jobId)await jobs.delete(ownerId,record.jobId);
        res.writeHead(204,{'cache-control':'no-store'});return res.end();
      }

      if(req.method==='POST'&&route==='/api/inspect'){
        if(active>=2)return await respond(res,429,{error:'현재 입력을 분석 중입니다. 잠시 뒤 다시 실행해 주세요.'});
        active++;
        try{
          const body=await readBody(req,maxBodyBytes);
          if(!body||typeof body!=='object'||Array.isArray(body)||typeof body.html!=='string'||body.assets!==undefined&&!Array.isArray(body.assets)||body.sizePolicy!==undefined&&!validSizePolicy(body.sizePolicy)||Object.keys(body).some(k=>!['html','assets','fileName','slideSelector','viewport','sizePolicy'].includes(k)))return await respond(res,400,{error:'올바른 HTML 입력과 PPT 크기 설정(각 변 1~56인치)이 필요합니다.'});
          const assets=(body.assets??[]).map(a=>({path:a?.path,mime:a?.mime||undefined,bytes:decodeBase64(a?.base64,16*1024*1024)}));
          const input={html:body.html,assets,slideSelector:body.slideSelector??null,allowTableOverlay:true,...(body.viewport!==undefined?{viewport:body.viewport}:{}),...(body.sizePolicy!==undefined?{sizePolicy:body.sizePolicy}:{})};
          const abortController=clientRequest?.controller??new AbortController(),id=jobs.create(ownerId,{sourceType:'html',targetType:'pptx',fileName:typeof body.fileName==='string'?body.fileName.slice(0,200):'입력 HTML',sourceInput:input,sourceAssets:assets,abortController,clientRequestKey});
          if(clientRequest){clientRequest.jobId=id;clientRequest.state='running';}
          if(abortController.signal.aborted){await jobs.delete(ownerId,id);return await respond(res,409,{code:'JOB_CANCELLED',error:'요청이 취소되었습니다.'});}
          const disconnected=()=>{if(!res.writableEnded)abortController.abort();};res.on('close',disconnected);
          try{
            Object.assign(logContext,{operation:'inspect-html',jobId:id,sourceType:'html',targetType:'pptx',inputBytes:Buffer.byteLength(input.html)});
            const pending=conversionRunner({input,operation:'inspect-html',signal:abortController.signal,limits:conversionLimits});
            if(!jobs.update(ownerId,id,{pending})){abortController.abort();await pending.catch(()=>{});return missing(res);}
            const result=await pending;
            if(abortController.signal.aborted||!jobs.update(ownerId,id,{inspection:result.inspection,inspectionPreview:result.preview,pending:null}))return missing(res);
            const saved=jobs.get(ownerId,id);return saved?await respond(res,200,summarize(saved)):await missing(res);
          }catch(error){await jobs.delete(ownerId,id);throw error;}
          finally{res.off('close',disconnected);}
        }finally{active--;}
      }
      const selectRoute=/^\/api\/jobs\/([a-f0-9-]+)\/select$/.exec(route);
      if(req.method==='POST'&&selectRoute){
        const body=await readBody(req,4096),job=jobs.get(ownerId,selectRoute[1]);if(!job)return missing(res);
        if(!body||typeof body.snapshotId!=='string'||typeof body.choiceId!=='string'||Object.keys(body).some(k=>!['snapshotId','choiceId'].includes(k)))return await respond(res,400,{error:'후보 선택 정보를 확인해 주세요.'});
        if(!job.inspection||!job.sourceInput)return await respond(res,409,{error:'먼저 후보를 조사해 주세요.'});
        if(job.selecting||job.exporting)return await respond(res,409,{error:'이미 선택한 영역을 분석 중입니다.'});
        if(body.snapshotId!==job.inspection.snapshotId||!job.inspection.choices.some(c=>c.id===body.choiceId))return await respond(res,409,{code:'STALE_INSPECTION',error:'후보가 변경되었습니다. 다시 조사해 주세요.'});
        const choice=job.inspection.choices.find(c=>c.id===body.choiceId);
        if(!choice.convertible)return await respond(res,422,{code:'REGION_UNSUPPORTED',error:'이 범위는 아직 변환할 수 없습니다.',reasons:choice.reasons});
        if(active>=2)return await respond(res,429,{error:'현재 입력을 분석 중입니다. 잠시 뒤 다시 실행해 주세요.'});
        active++;
        const abortController=new AbortController(),disconnected=()=>{if(!res.writableEnded)abortController.abort();};res.on('close',disconnected);
        try{
          if(!jobs.update(ownerId,job.id,{selecting:true,measured:null,exportResult:null,partialExport:false,abortController}))return missing(res);
          const input={...job.sourceInput,snapshotId:body.snapshotId,choiceId:body.choiceId};
          Object.assign(logContext,{operation:'analyze-html-selection',jobId:job.id,sourceType:'html',targetType:'pptx',inputBytes:Buffer.byteLength(input.html)});
          const pending=conversionRunner({input,operation:'analyze-html-selection',signal:abortController.signal,limits:conversionLimits});
          if(!jobs.update(ownerId,job.id,{pending})){abortController.abort();await pending.catch(()=>{});return missing(res);}
          const result=await pending;
          if(abortController.signal.aborted||!jobs.update(ownerId,job.id,{input:result.input,measured:result.measured,resourceUsage:result.resourceUsage,selecting:false,pending:null}))return missing(res);
          const saved=jobs.get(ownerId,job.id);if(!saved)return missing(res);
          const summary=summarize(saved);return await respond(res,summary.status==='failed'?422:200,summary);
        }catch(error){jobs.update(ownerId,job.id,{selecting:false,pending:null});throw error;}
        finally{res.off('close',disconnected);active--;}
      }
      if(req.method==='POST'&&route==='/api/analyze') {
        if(active>=2)return await respond(res,429,{error:'현재 입력을 분석 중입니다. 잠시 뒤 다시 실행해 주세요.'});
        active++;
        try {
          const body=await readBody(req,maxBodyBytes);
          if(!body||typeof body!=='object'||Array.isArray(body))return await respond(res,400,{error:'변환할 파일이 필요합니다.'});
          const sourceType=body.sourceType===undefined?'html':body.sourceType;
          if(!['html','pptx'].includes(sourceType))return await respond(res,400,{error:'HTML 또는 PPTX 파일이 필요합니다.'});
          const targetType=sourceType==='html'?'pptx':'html';let input;
          if(sourceType==='pptx'){
            if(body.html!==undefined||body.assets!==undefined||body.slideSelector!==undefined||body.sizePolicy!==undefined||body.viewport!==undefined||body.pageMode!==undefined||body.fileName!==undefined&&(typeof body.fileName!=='string'||!/\.pptx$/i.test(body.fileName)))return await respond(res,400,{error:'PPTX 파일 하나를 선택해 주세요.'});
            const options=body.pptxOptions===undefined?{}:body.pptxOptions;
            if(!options||typeof options!=='object'||Array.isArray(options)||Object.keys(options).some(k=>!['fontPolicy','allowPartial'].includes(k))||options.fontPolicy!==undefined&&!['original','malgun-gothic','pretendard'].includes(options.fontPolicy)||options.allowPartial!==undefined&&typeof options.allowPartial!=='boolean')return await respond(res,400,{error:'PPTX 글꼴과 부분 변환 설정을 확인해 주세요.'});
            input={bytes:decodeBase64(body.pptxBase64,64*1024*1024),options:{fontPolicy:options.fontPolicy??'original',allowPartial:options.allowPartial??false}};
          }else{
            if(body.pptxBase64!==undefined||body.pptxOptions!==undefined)return await respond(res,400,{error:'HTML과 PPTX를 한 번에 입력할 수 없습니다.'});
            if(body.pageMode!==undefined&&(body.pageMode!=='paginate'||body.slideSelector!=null||
              Object.keys(body).some(key=>!['sourceType','html','assets','fileName','slideSelector','viewport','sizePolicy','pageMode'].includes(key)))){
              return await respond(res,400,{error:'문서 분할은 영역을 지정하지 않은 HTML 전체에만 적용할 수 있습니다.'});
            }
            if(body.sizePolicy!==undefined&&!validSizePolicy(body.sizePolicy))return await respond(res,400,{error:'PPT 크기는 각 변이 1~56인치여야 합니다. 크기와 여백 설정을 확인해 주세요.'});
            if(body.assets!==undefined&&!Array.isArray(body.assets))return await respond(res,400,{error:'자산 목록은 배열이어야 합니다.'});
            const assets=(body.assets??[]).map(a=>({path:a?.path,mime:a?.mime||undefined,bytes:decodeBase64(a?.base64,16*1024*1024)}));
            input={html:body.html,assets,slideSelector:body.slideSelector??null,allowTableOverlay:true,...(body.viewport!==undefined?{viewport:body.viewport}:{}),...(body.sizePolicy!==undefined?{sizePolicy:body.sizePolicy}:{}),...(body.pageMode==='paginate'?{pageMode:'paginate'}:{})};
          }
          const abortController=clientRequest?.controller??new AbortController();
          const id=jobs.create(ownerId,{direction:`${sourceType}-to-${targetType}`,sourceType,targetType,pageMode:input.pageMode,fileName:typeof body.fileName==='string'?body.fileName.slice(0,200):(sourceType==='pptx'?'입력.pptx':'입력 HTML'),input,...(sourceType==='html'?{sourceInput:input}:{}),sourceAssets:sourceType==='html'?input.assets:[],abortController,clientRequestKey});
          if(clientRequest){clientRequest.jobId=id;clientRequest.state='running';}
          if(abortController.signal.aborted){await jobs.delete(ownerId,id);return await respond(res,409,{code:'JOB_CANCELLED',error:'요청이 취소되었습니다.'});}
          const operation=sourceType==='pptx'?'analyze-pptx':'analyze-html';
          const inputBytes=sourceType==='pptx'?input.bytes.byteLength:typeof input.html==='string'?Buffer.byteLength(input.html):undefined;
          logContext={operation,requestId,jobId:id,sourceType,targetType,inputBytes};
          const disconnected=()=>{if(!res.writableEnded)abortController.abort();};res.on('close',disconnected);
          try{
            const pending=conversionRunner({input,operation,signal:abortController.signal,limits:conversionLimits});
            if(!jobs.update(ownerId,id,{pending})){abortController.abort();await pending.catch(()=>{});return missing(res);}
            const result=await pending;
            if(abortController.signal.aborted||!jobs.update(ownerId,id,{input:result.input,measured:result.measured,resourceUsage:result.resourceUsage,pending:null}))return missing(res);
            const saved=jobs.get(ownerId,id);if(!saved)return missing(res);
            const summary=summarize(saved),statusCode=summary.status==='failed'?422:200;
            const {diagnostics,model}=result.measured;
            Object.assign(logContext,{diagnostics,slides:model?.slides,slideCount:model?.slides?.length??0,resourceUsage:result.resourceUsage});
            const failures=statusCode===422?(diagnostics.some(item=>item.severity==='error')?diagnostics:summary.diagnostics):diagnostics.filter(item=>item.code==='PPTX_PREVIEW_UNAVAILABLE'&&item.reasonKey!=='PPTX_PREVIEW_SKIPPED_SIZE');
            if(failures.length)await errorLogger({...logContext,operation:statusCode===422?operation:'preview-pptx',statusCode,diagnostics:failures,slides:model?.slides,resourceUsage:result.resourceUsage});
            return await respond(res,statusCode,summary);
          }catch(error){await jobs.delete(ownerId,id);throw error;}
          finally{res.off('close',disconnected);}
        }finally{active--;}
      }
      const cancelRoute=/^\/api\/jobs\/([a-f0-9-]+)\/cancel$/.exec(route);
      if(req.method==='POST'&&cancelRoute){
        const job=jobs.get(ownerId,cancelRoute[1]);if(!job)return missing(res);
        const body=await readBody(req,4096);
        if(!validOperationId(body?.operationId))return await respond(res,400,{error:'중단할 작업을 확인해 주세요.'});
        if(!job.pending||job.currentOperationId!==body.operationId)return await respond(res,409,{error:'작업이 이미 끝났거나 다른 작업으로 바뀌어 취소하지 않았습니다.'});
        const pending=job.pending;
        if(pending){job.abortController?.abort();await pending.catch(()=>{});}
        const current=jobs.get(ownerId,cancelRoute[1]);if(!current)return missing(res);
        if(current.pending===pending)jobs.update(ownerId,current.id,{exporting:false,pending:null,currentOperationId:null});
        return await respond(res,200,summarize(current));
      }
      if(req.method==='POST'&&route==='/api/export'){
        const body=await readBody(req,4096);
        if(!body||typeof body.jobId!=='string'||!body.jobId)return await respond(res,400,{error:'분석 작업 식별자가 필요합니다.'});
        if(body.operationId!==undefined&&!validOperationId(body.operationId))return await respond(res,400,{error:'작업 식별자를 확인해 주세요.'});
        const job=jobs.get(ownerId,body.jobId);
        if(!job)return missing(res);
        const target=body.target===undefined?(job.targetType??'pptx'):body.target;
        Object.assign(logContext,{operation:target==='html'?'export-html':'export-pptx',jobId:job.id,sourceType:job.sourceType,targetType:target,
          diagnostics:job.measured?.diagnostics,slides:job.measured?.model?.slides,slideCount:job.measured?.model?.slides?.length??0});
        if(target!==(job.targetType??'pptx'))return await respond(res,400,{error:'HTML은 PPTX로, PPTX는 HTML로 변환할 수 있습니다.'});
        if(job.exporting||!job.measured)return await respond(res,409,{error:'이미 장표를 처리 중입니다.'});
        const partial=body.partial===true?partialSlides(job):null;
        if(body.partial!==undefined&&typeof body.partial!=='boolean'||body.partial===true&&!partial)return await respond(res,422,summarize(job));
        const summary=summarize(job);
        if(!partial&&summary.status==='failed')return await respond(res,422,summary);
        if(job.exportResult?.status==='generated')return await respond(res,200,summarize(job));
        if(active>=2)return await respond(res,429,{error:'다른 장표를 처리 중입니다. 잠시 뒤 다시 실행해 주세요.'});
        active++;
        const abortController=new AbortController(),disconnected=()=>{if(!res.writableEnded)abortController.abort();};res.on('close',disconnected);
        const operation=target==='html'?'export-html':'export-pptx';
        Object.assign(logContext,{operation,partial:Boolean(partial)});
        let pending=null;
        try{
          if(!jobs.update(ownerId,job.id,{exporting:true,abortController}))return missing(res);
          const {previews,...whole}=job.measured;
          const ids=partial?new Set(partial.included.map(s=>s.id)):null;
          const measured=partial?{...whole,model:{...whole.model,slides:partial.included},measurements:whole.measurements.filter(m=>ids.has(m.slideId)),diagnostics:whole.diagnostics.filter(d=>d.severity!=='error'&&(!d.slideId||ids.has(d.slideId)))}:whole;
          pending=conversionRunner({input:target==='html'?measured.model:measured,operation,signal:abortController.signal,limits:conversionLimits});
          if(!jobs.update(ownerId,job.id,{pending,currentOperationId:body.operationId??randomUUID()})){abortController.abort();await pending.catch(()=>{});return missing(res);}
          const exportResult=await pending;
          exportResult.diagnostics=[...new Map([...whole.diagnostics,...exportResult.diagnostics].map(d=>[JSON.stringify(d),d])).values()];
          Object.assign(logContext,{diagnostics:exportResult.diagnostics,slides:measured.model.slides,slideCount:measured.model.slides.length,
            outputBytes:target==='html'?Buffer.byteLength(exportResult.html??''):exportResult.pptxBytes?.byteLength??0,resourceUsage:exportResult.resourceUsage});
          if(abortController.signal.aborted||!jobs.update(ownerId,body.jobId,{exportResult,partialExport:Boolean(partial),exporting:false,pending:null,currentOperationId:null}))return missing(res);
          const statusCode=exportResult.status==='generated'?200:422,summary=summarize(job);
          if(statusCode===422)await errorLogger({...logContext,statusCode,diagnostics:exportResult.diagnostics,slides:measured.model.slides,resourceUsage:exportResult.resourceUsage});
          return await respond(res,statusCode,summary);
        }catch(error){
          const current=jobs.get(ownerId,body.jobId);
          if(current?.pending===pending){
            if(job.chartEdited||error.code==='JOB_CANCELLED')jobs.update(ownerId,body.jobId,{exporting:false,pending:null,currentOperationId:null,exportResult:null});
            else await jobs.delete(ownerId,body.jobId);
          }
          throw error;
        }
        finally{res.off('close',disconnected);active--;}
      }
      if(req.method==='POST'&&(route==='/api/chart-inspect'||route==='/api/chart-edit')){
        const editing=route==='/api/chart-edit',body=await readBody(req,2*1024*1024);
        if(!body||typeof body.jobId!=='string'||!Number.isSafeInteger(body.chartIndex)||body.chartIndex<0)return await respond(res,400,{error:'편집할 차트를 선택해 주세요.'});
        if(body.operationId!==undefined&&!validOperationId(body.operationId))return await respond(res,400,{error:'작업 식별자를 확인해 주세요.'});
        const job=jobs.get(ownerId,body.jobId);if(!job)return missing(res);
        if(job.exporting||!job.measured)return await respond(res,409,{error:'이미 장표를 처리 중입니다.'});
        if(editing&&(job.inspection||job.pageMode==='paginate'))return await respond(res,409,{code:'CHART_SCOPE_UNSUPPORTED',error:'선택하거나 분할한 문서에서 차트 숫자를 안전하게 수정하는 기능은 아직 지원하지 않습니다.'});
        const selected=editableCharts(job)[body.chartIndex];if(!selected)return await respond(res,400,{error:'선택한 차트를 확인할 수 없습니다.'});
        if(editing&&(typeof body.expectedFingerprint!=='string'||!Array.isArray(body.edits)))return await respond(res,400,{error:'차트 수정 내용을 확인해 주세요.'});
        if(editing&&(typeof job.sourceInput?.html!=='string'||!Array.isArray(job.sourceInput.assets)))return await respond(res,409,{error:'원본 분석 설정을 확인할 수 없어 차트를 수정하지 않았습니다.'});
        if(active>=2)return await respond(res,429,{error:'다른 장표를 처리 중입니다. 잠시 뒤 다시 실행해 주세요.'});
        const operation=editing?'edit-chart':'inspect-chart';
        logContext={operation,requestId,jobId:job.id,sourceType:job.sourceType,targetType:job.targetType,slideCount:job.measured.model.slides.length};
        const abortController=new AbortController(),disconnected=()=>{if(!res.writableEnded)abortController.abort();};res.on('close',disconnected);active++;
        let pending=null;
        try{
          const params={html:job.input.source.html,slideId:selected.slide.id,nodeId:selected.node.id};
          if(editing)Object.assign(params,{expectedFingerprint:body.expectedFingerprint,edits:body.edits,geometry:{slideWidthCssPx:selected.slide.widthCssPx,slideHeightCssPx:selected.slide.heightCssPx,boxCssPx:selected.node.boxCssPx,pptxSizeEmu:job.measured.model.pptxSizeEmu,backgroundColor:chartPreviewBackground(selected.slide,selected.node.boxCssPx)}});
          pending=(async()=>{
            const result=await chartActionRunner({input:params,operation,signal:abortController.signal,limits:conversionLimits});
            if(abortController.signal.aborted)throw Object.assign(new Error('차트 수정을 취소했습니다.'),{code:'JOB_CANCELLED'});
            if(!editing||!result.changedCells)return {result};
            const sourceInput={...job.sourceInput,html:result.html};
            const next=await conversionRunner({input:sourceInput,operation:'analyze-html',signal:abortController.signal,limits:conversionLimits});
            if(abortController.signal.aborted)throw Object.assign(new Error('차트 수정을 취소했습니다.'),{code:'JOB_CANCELLED'});
            if(next.measured.diagnostics.some(d=>d.severity==='error'))throw Object.assign(new Error('차트 변경 후 장표를 다시 분석할 수 없습니다.'),{code:'INPUT_INVALID',diagnostics:next.measured.diagnostics,slides:next.measured.model?.slides,resourceUsage:next.resourceUsage});
            const matchingMarkers=next.input?.preservedNative?.filter(marker=>marker.slideId===selected.slide.id&&marker.nodeId===selected.node.id&&marker.kind==='chart')??[];
            const matchingSlides=next.measured.model?.slides?.filter(slide=>slide.id===selected.slide.id)??[];
            const matchingCharts=matchingSlides.length===1?matchingSlides[0].nodes.filter(node=>node.id===selected.node.id&&node.kind==='image'&&node.content?.preservedNative?.kind==='chart'):[];
            if(next.input?.source?.html!==result.html||matchingMarkers.length!==1||matchingCharts.length!==1||!isDeepStrictEqual(matchingCharts[0].content.preservedNative.payload,matchingMarkers[0].payload))throw Object.assign(new Error('수정한 차트를 다시 확인할 수 없습니다.'),{code:'INPUT_INVALID'});
            return {result,next,sourceInput};
          })();
          if(!jobs.update(ownerId,job.id,{exporting:true,abortController,pending,currentOperationId:body.operationId??randomUUID()})){abortController.abort();await pending.catch(()=>{});return missing(res);}
          const {result,next,sourceInput}=await pending;
          if(abortController.signal.aborted)throw Object.assign(new Error('차트 수정을 취소했습니다.'),{code:'JOB_CANCELLED'});
          const patch=next?{input:next.input,sourceInput,measured:next.measured,exportResult:null,partialExport:false,chartEdited:true}:{},updated=jobs.update(ownerId,job.id,{...patch,exporting:false,pending:null,currentOperationId:null});
          if(!updated)return missing(res);
          if(editing){Object.assign(logContext,{outputBytes:result.htmlBytes??0,diagnostics:next?.measured?.diagnostics??job.measured.diagnostics,slides:next?.measured?.model?.slides??job.measured.model.slides});return await respond(res,200,{changedCells:result.changedCells,changedPoints:result.changedPoints,job:summarize(job)});}
          return await respond(res,200,result.view);
        }catch(error){
          if(abortController.signal.aborted&&!['JOB_CANCELLED','ABORTED'].includes(error?.code))error=Object.assign(new Error('차트 수정을 취소했습니다.',{cause:error}),{code:'JOB_CANCELLED',diagnostics:error?.diagnostics,slides:error?.slides,resourceUsage:error?.resourceUsage});
          const slides=Array.isArray(error.slides)?error.slides:[];
          Object.assign(logContext,{error,resourceUsage:error.resourceUsage,...(Array.isArray(error.diagnostics)?{diagnostics:error.diagnostics,slides}:{})});await errorLogger({...logContext,error});
          const messages={CHART_EDIT_CONFLICT:'차트가 바뀌었습니다. 숫자 원문을 다시 열어 주세요.',CHART_SHARED_DATA_UNSUPPORTED:'이 차트는 다른 차트와 데이터를 공유하므로 안전하게 단독 수정할 수 없습니다.',PRESERVED_PREVIEW_CHANGED:'차트 미리보기가 변경되어 편집 내용을 적용할 수 없습니다.',POWERPOINT_BUSY:'다른 PowerPoint 작업을 보호하기 위해 미리보기를 만들지 못했습니다. 작업을 저장하고 PowerPoint를 닫은 뒤 다시 시도해 주세요.',POWERPOINT_UNAVAILABLE:'PowerPoint를 사용할 수 없어 차트 미리보기를 만들지 못했습니다.',POWERPOINT_TIMEOUT:'차트 미리보기를 만드는 시간이 초과됐습니다.',POWERPOINT_OPEN_FAILED:'PowerPoint에서 임시 차트를 열지 못했습니다.',POWERPOINT_EXPORT_FAILED:'PowerPoint에서 차트 미리보기를 저장하지 못했습니다.',POWERPOINT_SECURITY_FAILED:'PowerPoint의 문서 보호 설정을 확인하지 못해 차트 수정을 중단했습니다.',POWERPOINT_CHART_NOT_FOUND:'임시 문서에서 수정할 차트를 찾지 못했습니다.',ABORTED:'차트 수정을 취소했습니다.',JOB_CANCELLED:'차트 수정을 취소했습니다.',INPUT_LIMIT:'수정한 HTML이 크기 한도를 초과했습니다.',INPUT_INVALID:'차트의 입력값이나 형식을 확인해 주세요.'};
          const status=error.chartPreviewBackgroundUnsupported?409:error.code==='INPUT_LIMIT'?413:['CHART_EDIT_CONFLICT','CHART_SHARED_DATA_UNSUPPORTED','PRESERVED_PREVIEW_CHANGED','POWERPOINT_BUSY','ABORTED','JOB_CANCELLED'].includes(error.code)?409:400;
          return await respond(res,status,{error:error.chartPreviewBackgroundUnsupported?'차트 뒤의 배경이 한 가지 색인지 확인할 수 없어 수정하지 않았습니다. 배경과 차트 위치를 확인해 주세요.':messages[error.code]??'차트 숫자 또는 새 미리보기를 확인할 수 없어 수정하지 않았습니다.',...(error.chartPreviewBackgroundUnsupported?{code:'CHART_PREVIEW_BACKGROUND_UNSUPPORTED'}:error.code==='JOB_CANCELLED'?{code:error.code}:{}),...(Array.isArray(error.diagnostics)?{diagnostics:error.diagnostics.map(item=>publicDiagnostic(item,slides))}:{})});
        }finally{
          res.off('close',disconnected);active--;
          const current=jobs.get(ownerId,job.id);if(current?.pending===pending)jobs.update(ownerId,job.id,{exporting:false,pending:null,currentOperationId:null});
        }
      }
      const jobRoute=/^\/api\/jobs\/([a-f0-9-]+)$/.exec(route);
      if(req.method==='DELETE'&&jobRoute){
        if(!await jobs.delete(ownerId,jobRoute[1]))return missing(res);
        res.writeHead(204,{'cache-control':'no-store'});return res.end();
      }
      if(req.method==='GET') {
        if(serveDev&&await serveDev({route,res,root}))return;
        const edited=/^\/api\/jobs\/([a-f0-9-]+)\/edited-html$/.exec(route);
        if(edited){const job=jobs.get(ownerId,edited[1]);if(!job||!job.chartEdited||!job.input?.source?.html)return missing(res);const bytes=Buffer.from(job.input.source.html);res.writeHead(200,{'content-type':mime['.html'],'content-length':bytes.length,'content-disposition':'attachment; filename="edited-slides.html"','cache-control':'no-store','x-content-type-options':'nosniff'});return res.end(bytes);}
        const inspectionImage=/^\/api\/jobs\/([a-f0-9-]+)\/inspection\.png$/.exec(route);
        if(inspectionImage){const job=jobs.get(ownerId,inspectionImage[1]);if(!job?.inspectionPreview)return missing(res);res.writeHead(200,{'content-type':'image/png','cache-control':'no-store','x-content-type-options':'nosniff'});return res.end(Buffer.from(job.inspectionPreview));}
        const output=/^\/api\/jobs\/([a-f0-9-]+)\/(download|object-map)$/.exec(route);
        if(output){
          if(output[2]==='object-map'&&!developmentReports)return await respond(res,404,{error:'요청한 경로를 찾을 수 없습니다.'});
          const job=jobs.get(ownerId,output[1]);if(!job)return missing(res);
          if(output[2]==='object-map'&&job.targetType==='html')return await respond(res,404,{error:'요청한 경로를 찾을 수 없습니다.'});
          if(job.exportResult?.status!=='generated')return await respond(res,409,{error:'완료된 변환 파일이 없습니다. 변환 결과를 확인해 주세요.'});
          if(output[2]==='object-map')return await respond(res,200,job.exportResult.objectMap);
          const html=job.targetType==='html',bytes=Buffer.from(html?job.exportResult.html:job.exportResult.pptxBytes);
          res.writeHead(200,{'content-type':html?mime['.html']:pptxMime,'content-length':bytes.length,'content-disposition':`attachment; filename="slides.${html?'html':'pptx'}"; filename*=UTF-8''${encodeURIComponent(downloadName(job))}`,'cache-control':'no-store','x-content-type-options':'nosniff'});
          return res.end(bytes);
        }
        const preview=/^\/api\/jobs\/([a-f0-9-]+)\/preview\/(\d+)\.png$/.exec(route);
        if(preview){const j=jobs.get(ownerId,preview[1]);if(!j)return missing(res);const s=j.measured?.model?.slides[Number(preview[2])-1],image=j.measured?.previews.find(p=>p.slideId===s?.id);if(!image)return missing(res);res.writeHead(200,{'content-type':'image/png','cache-control':'no-store','x-content-type-options':'nosniff'});return res.end(Buffer.from(image.bytes));}
        if(jobRoute){const j=jobs.get(ownerId,jobRoute[1]);return j?json(res,200,summarize(j)):missing(res);}
        const relative={'/':'web/html-to-pptx/index.html','/app.js':'web/html-to-pptx/app.js','/chart-exact-editor.js':'web/html-to-pptx/chart-exact-editor.js','/input-policy.js':'web/html-to-pptx/input-policy.js','/diagnostic-view.js':'web/html-to-pptx/diagnostic-view.js','/style.css':'web/html-to-pptx/style.css'}[route];
        if(typeof relative==='string'){
          const file=path.join(root,relative),bytes=await fs.readFile(file);
          res.writeHead(200,{'content-type':mime[path.extname(file)],'x-content-type-options':'nosniff','cache-control':'no-store','Content-Security-Policy':"default-src 'none'; img-src 'self' data:; style-src 'self'; script-src 'self'; connect-src 'self'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'"});return res.end(bytes);
        }
      }
      return await respond(res,404,{error:'요청한 경로를 찾을 수 없습니다.'});
    }catch(e){
      const status=[400,408,409,413,422,429].includes(e.statusCode)?e.statusCode:500;
      Object.assign(logContext,{error:e,resourceUsage:e.resourceUsage??logContext.resourceUsage});
      await errorLogger({...logContext,statusCode:status,error:e,resourceUsage:e.resourceUsage});
      const messages={JOB_TIMEOUT:'처리 시간을 초과해 작업을 중단했습니다. 파일을 확인한 뒤 다시 시도해 주세요.',JOB_CANCELLED:'작업을 취소했습니다.',JOB_MEMORY_LIMIT:'작업 메모리 기준을 초과해 중단했습니다.',JOB_BUSY:'다른 장표를 처리 중입니다. 잠시 뒤 다시 실행해 주세요.',STALE_INSPECTION:'화면 또는 후보가 달라졌습니다. 다시 조사해 주세요.',REGION_UNSUPPORTED:'이 범위는 아직 변환할 수 없습니다.'};
      const message=messages[e.code]??(status===429?'보관 가능한 작업 용량을 초과했습니다. 이전 작업을 지운 뒤 다시 시도해 주세요.':status===413?'입력 크기 제한을 초과했습니다.':status===400?'올바른 입력이 필요합니다.':'분석 중 오류가 발생했습니다. 파일을 확인한 뒤 다시 시도해 주세요.');
      if(!res.headersSent)await respond(res,status,{error:message,...(e.code==='STALE_INSPECTION'||e.code==='REGION_UNSUPPORTED'?{code:e.code}:{}),diagnostics:Array.isArray(e.diagnostics)&&e.diagnostics.length?e.diagnostics.map(item=>publicDiagnostic(item)):[developmentReports?diagnostic('RENDER_INCOMPLETE',e.message):publicDiagnostic({code:'RENDER_INCOMPLETE'})]});else res.end();
    }finally{
      if(conversionPhase&&!logRecorded){
        const outcome=!res.writableEnded||['JOB_CANCELLED','ABORTED'].includes(logContext.error?.code)?'cancelled':res.statusCode>=400?'failed':conversionPhase==='analyze'?'analyzed':'generated';
        try{await conversionLogger({...logContext,phase:conversionPhase,outcome,statusCode:res.statusCode,elapsedMs:Date.now()-startedAt});}catch{}
      }
    }
  });
  try{
    await new Promise((resolve,reject)=>{server.once('error',reject);server.listen(port,host,resolve);});
  }catch(error){
    await errorLogger({operation:'server-start',error});
    throw error;
  }
  url=`http://${host}:${server.address().port}`;
  let closing;
  return {url,jobs,close:()=>closing??=(async()=>{const stopped=new Promise(resolve=>server.close(resolve));for(const record of clientRequests.values()){clearTimeout(record.timer);record.controller?.abort();if(record.request&&!record.request.complete)record.request.destroy();}await jobs.close();clientRequests.clear();server.closeAllConnections();await stopped;})()};
}
if(process.argv[1]&&pathToFileURL(path.resolve(process.argv[1])).href===import.meta.url){
  const app=await createHtmlServer({port:Number(process.env.HTML_PPT_PORT??42337),developmentReports:process.env.HTML_PPT_DEV_REPORTS==='1'});console.log(`Slidehandoff: ${app.url}`);
  for(const signal of ['SIGINT','SIGTERM'])process.once(signal,()=>app.close().then(()=>process.exit(0)));
}
