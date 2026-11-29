import {readInput} from './input.mjs';
import {measureInput} from './measure.mjs';
import {measurePaginatedInput} from './measure-pagination.mjs';
import {inspectInput,verifySelection} from './html-regions.mjs';
import {measureSelectedInput} from './html-selection.mjs';
import {exportPptx} from './export.mjs';
import {readPptx} from './read-pptx.mjs';
import {exportHtml} from './export-html.mjs';
import {createBrowserRuntime} from './browser-runtime.mjs';
import {chartText,validateChart} from './charts.mjs';
import {sha256} from './assets.mjs';
import {renderPowerPointChartImages} from './powerpoint-chart-images.mjs';
import {renderPowerPointEquationImages} from './powerpoint-equation-images.mjs';
import {safeError} from './error-log.mjs';
import {inspectExactChartHtml,editExactChartHtml} from './chart-exact-html.mjs';
import {createExactChartPreviewRenderer} from './chart-exact-preview.mjs';
import {publicDiagnostic} from './public-diagnostics.mjs';

let runtime=null,cancelled=false,started=false,finished=false;
const limit=condition=>{if(condition)throw Object.assign(new Error('INPUT_LIMIT'),{code:'INPUT_LIMIT'});};
function checkModel(model){
  if(!model)return;
  const slides=model.slides??[];let objects=0,text=0;
  limit(slides.length>200);
  for(const slide of slides){
    limit(slide.nodes.length>10000||(objects+=slide.nodes.length)>100000);
    for(const node of slide.nodes){
      if(node.kind==='chart'&&!validateChart(node.content).valid)throw Object.assign(new Error('INPUT_INVALID'),{code:'INPUT_INVALID'});
      const contents=node.kind==='table'?(node.content?.cells??[]):node.kind==='chart'?chartText(node.content).map(text=>({text})):[node.content??node];
      for(const content of contents)for(const run of content.runs??[{text:content.text??''}]){const length=typeof run.text==='string'?run.text.length:0;limit(length>100000||(text+=length)>2000000);}
    }
  }
}
function rejectInvalidInspectionInput(input){
  const errors=input.diagnostics.filter(d=>d.severity==='error');
  if(errors.length)throw Object.assign(new Error('INPUT_INVALID'),{code:'INPUT_INVALID',publicDiagnostics:errors.map(d=>publicDiagnostic(d))});
}
async function analyzeHtml(source,selected=false){
  const input=await readInput(source);
  if(selected)rejectInvalidInspectionInput(input);
  checkModel(input.project);
  limit(input.fontFaces.length>32||input.assets.filter(asset=>asset.mime.startsWith('font/')).reduce((n,asset)=>n+asset.bytes.length,0)>32*1024*1024);
  const omitLargePreview=source.capturePreview!==false&&['editable-slides-v1','editable-slides-v2'].includes(input.profile)&&input.declaredSlideCount>=50&&Buffer.byteLength(source.html,'utf8')>12*1024*1024;
  runtime=await createBrowserRuntime({capture:source.capturePreview!==false&&!omitLargePreview,checkLimits:true,onBrowserProcess:pid=>{if(process.connected)process.send({type:'browser',pid});}});
  if(cancelled)return null;
  let measured;
  if (selected) {
    measured = await measureSelectedInput(input, runtime, { viewport: source.viewport, snapshotId: source.snapshotId, choiceId: source.choiceId });
  } else if (source.pageMode === 'paginate') {
    measured = await measurePaginatedInput(input, runtime, { viewport: source.viewport });
  } else {
    measured = await measureInput(input, runtime, { viewport: source.viewport });
  }
  limit(runtime.limitExceeded);
  checkModel(measured.model);
  if(omitLargePreview)measured.diagnostics.push({code:'HTML_PREVIEW_UNAVAILABLE',severity:'warning',slideId:null,nodeId:null,sourceRef:null,message:'장표가 많고 HTML 크기가 커 미리보기를 생략했습니다. 진단과 결과 파일을 확인해 주세요.'});
  return {input,measured};
}
async function inspectHtml(source,verify=false){
  const input=await readInput(source);
  rejectInvalidInspectionInput(input);
  checkModel(input.project);
  limit(input.fontFaces.length>32||input.assets.filter(asset=>asset.mime.startsWith('font/')).reduce((n,asset)=>n+asset.bytes.length,0)>32*1024*1024);
  runtime=await createBrowserRuntime({checkLimits:true,onBrowserProcess:pid=>{if(process.connected)process.send({type:'browser',pid});}});
  if(cancelled)return null;
  const result=verify
    ?{verification:await verifySelection(input,runtime,{viewport:source.viewport,snapshotId:source.snapshotId,choiceId:source.choiceId})}
    :await (async()=>{const {preview,...inspection}=await inspectInput(input,runtime,{viewport:source.viewport,includePreview:true});return {inspection,preview};})();
  limit(runtime.limitExceeded);
  return result;
}
async function cancel(){cancelled=true;await runtime?.close().catch(()=>{});}
process.on('disconnect',()=>{if(!finished)void cancel().finally(()=>process.exit(1));});
process.on('message',async message=>{
  if(message?.type==='cancel'){await cancel();if(!started&&process.connected){finished=true;process.disconnect();}return;}
  if(started||message?.type!=='run')return;
  started=true;let result,error;
  try{
    if(cancelled)return;
    if(message.operation==='inspect-chart'){
      result={view:inspectExactChartHtml(message.input.html,message.input)};
    }else if(message.operation==='edit-chart'){
      result=await editExactChartHtml(message.input.html,message.input,{renderPreview:createExactChartPreviewRenderer(message.input.geometry)});
    }else if(message.operation==='analyze-html'){
      result=await analyzeHtml(message.input);
    }else if(message.operation==='analyze-html-selection'){
      result=await analyzeHtml(message.input,true);
    }else if(message.operation==='inspect-html'){
      result=await inspectHtml(message.input);
    }else if(message.operation==='verify-html-selection'){
      result=await inspectHtml(message.input,true);
    }else if(message.operation==='analyze-pptx'){
      const bytes=message.input instanceof Uint8Array?message.input:message.input.bytes,options=message.input instanceof Uint8Array?{}:message.input.options;
      const parsed=await readPptx(bytes,options,{renderChartImages:renderPowerPointChartImages,renderEquationImages:renderPowerPointEquationImages});checkModel(parsed.model);
      const input={profile:'pptx-v1',source:{sha256:sha256(bytes)},options};
      let measured={model:parsed.model,measurements:[],environment:{},diagnostics:[...parsed.diagnostics],previews:[]};
      if(parsed.status==='parsed'){
        const generated=exportHtml(parsed.model);measured.diagnostics.push(...generated.diagnostics);
        if(generated.status==='generated'){
          // Exported HTML comes from the validated current PPT model. A preview
          // renderer is optional for this direction, never for HTML→PPTX.
          // Keep analysis and its DOM/resource limits even when screenshots of
          // a large document would exhaust the worker's browser memory budget.
          const omitLargePreview=Buffer.byteLength(generated.html,'utf8')>12*1024*1024;
          try{
            const preview=await analyzeHtml({html:generated.html,capturePreview:!omitLargePreview});
            if(cancelled)return;
            const fatal=preview.measured.diagnostics.find(d=>d.severity==='error'&&['INPUT_INVALID','INPUT_LIMIT','LIMIT_EXCEEDED'].includes(d.code));
            if(fatal)throw Object.assign(new Error('INPUT_LIMIT'),{code:'INPUT_LIMIT'});
            if(omitLargePreview){
              measured.diagnostics.push({code:'PPTX_PREVIEW_UNAVAILABLE',severity:'warning',reasonKey:'PPTX_PREVIEW_SKIPPED_SIZE',message:'HTML 크기가 커 미리보기를 생략했습니다. HTML을 직접 확인해 주세요.'});
            }else{
            const previewIds=new Set(preview.measured.previews.map(p=>p.slideId));
            const previewDiagnostics=preview.measured.diagnostics.filter(d=>!['SOURCE_PLACEHOLDER_PRESENT','PPTX_IMAGE_DUOTONE_BAKED','PPTX_ANIMATION_OMITTED','PPTX_TRANSITION_NATIVE_PRESERVED','PPTX_SHAPE_IMAGE_APPROXIMATED','PPTX_GRADIENT_IMAGE_FALLBACK','PPTX_GRADIENT_NATIVE_PRESERVED','PPTX_SYSTEM_COLOR_APPROXIMATED'].includes(d.code)).map(d=>{
              if(d.severity!=='error')return d;
              if(d.code==='FONT_UNAVAILABLE')return {...d,code:'FONT_PREVIEW_SUBSTITUTED',severity:'warning'};
              const captured=d.slideId?previewIds.has(d.slideId):previewIds.size===parsed.model.slides.length;
              return captured?{code:'PPTX_PREVIEW_LAYOUT_APPROXIMATED',severity:'warning',slideId:d.slideId??null,message:'미리보기 일부 배치가 원본과 다를 수 있습니다. 원본과 비교해 주세요.'}:{code:'PPTX_PREVIEW_UNAVAILABLE',severity:'warning',reasonKey:'PREVIEW_UNAVAILABLE',slideId:d.slideId??null,message:'HTML은 만들었지만 미리보기를 확인하지 못했습니다.',error:d.error};
            });
            for(const slide of parsed.model.slides)if(!previewIds.has(slide.id)&&!previewDiagnostics.some(d=>d.code==='PPTX_PREVIEW_UNAVAILABLE'&&d.slideId===slide.id))previewDiagnostics.push({code:'PPTX_PREVIEW_UNAVAILABLE',severity:'warning',reasonKey:'PREVIEW_UNAVAILABLE',slideId:slide.id,message:'HTML은 만들었지만 미리보기를 확인하지 못했습니다.'});
            const diagnostics=[...measured.diagnostics,...previewDiagnostics];
            measured={...preview.measured,model:parsed.model,diagnostics:[...new Map(diagnostics.map(d=>[JSON.stringify(d),d])).values()]};
            }
          }catch(error){
            if(cancelled||['INPUT_INVALID','INPUT_LIMIT','LIMIT_EXCEEDED','JOB_CANCELLED','JOB_MEMORY_LIMIT','JOB_TIMEOUT'].includes(error.code))throw error;
            measured.diagnostics.push({code:'PPTX_PREVIEW_UNAVAILABLE',severity:'warning',reasonKey:'PREVIEW_UNAVAILABLE',message:'HTML은 만들었지만 미리보기를 확인하지 못했습니다.',error:safeError(error)});
          }
        }
      }
      result={input,measured};
    }else if(message.operation==='export-pptx'){
      checkModel(message.input.model);result=await exportPptx(message.input,{fontEmbedding:message.input.model.fonts?.length?'auto':'off'});
      limit(result.pptxBytes?.length>64*1024*1024);
    }else if(message.operation==='read-pptx'){
      result=await readPptx(message.input instanceof Uint8Array?message.input:message.input.bytes,message.input instanceof Uint8Array?{}:message.input.options,{renderChartImages:renderPowerPointChartImages,renderEquationImages:renderPowerPointEquationImages});checkModel(result.model);
    }else if(message.operation==='export-html'){
      checkModel(message.input);result=exportHtml(message.input);
    }else throw new Error('INPUT_INVALID');
  }catch(caught){error=caught;}
  finally{
    try{await runtime?.close();}catch(cause){error=Object.assign(new Error('JOB_CLEANUP_FAILED',{cause:error??cause}),{code:'JOB_CLEANUP_FAILED'});}
    runtime=null;finished=true;
    if(process.connected){
      const response=error?{type:'error',code:error.code??'JOB_FAILED',error:safeError(error),...(error.publicDiagnostics?{diagnostics:error.publicDiagnostics}:{})}:cancelled?{type:'error',code:'JOB_CANCELLED'}:{type:'result',result};
      process.send(response,()=>process.disconnect());
    }
  }
});
