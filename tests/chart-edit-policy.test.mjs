import test from 'node:test';
import assert from 'node:assert/strict';
import {randomUUID} from 'node:crypto';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {inspectExactChartHtml,editExactChartHtml} from '../src/html-to-pptx/chart-exact-html.mjs';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measurePaginatedInput} from '../src/html-to-pptx/measure-pagination.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {createTestSession} from './http-session.mjs';

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
const policy={mode:'contain',targetWidthEmu:9144000,targetHeightEmu:6858000,marginColor:'#123456'};
const viewport={width:1280,height:960};
let fixturePromise;
async function fixtureData(){
 fixturePromise??=(async()=>{
  const ppt=new PptxGenJS(),slide=ppt.addSlide();
  addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),chart=Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));
  const xml=strFromU8(parts[chart]);parts[chart]=strToU8(xml.replace(/<c:roundedCorners(?:\s+val="[^"]*")?\s*\/>/,'<c:roundedCorners val="1"/><c:style val="9"/>'));
  const parsed=await readPptx(zipSync(parts),{}, {renderChartImages:async(_bytes,items)=>items.map(item=>({...item,bytes:png}))});
  assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));return {html:exportHtml(parsed.model).html,model:parsed.model};
 })();return fixturePromise;
}
async function fixture(){return (await fixtureData()).html;}
const chartRunner=async({operation,input})=>operation==='inspect-chart'?{view:inspectExactChartHtml(input.html,input)}:editExactChartHtml(input.html,input,{renderPreview:async()=>png});
async function withApp(t,{conversionRunner}={}){const calls=[];const runner=args=>{calls.push({operation:args.operation,viewport:args.input?.viewport,sizePolicy:args.input?.sizePolicy,slideSelector:args.input?.slideSelector,assets:args.input?.assets,html:args.input?.html});return (conversionRunner??runConversion)(args);};const app=await createHtmlServer({port:0,chartActionRunner:chartRunner,conversionRunner:runner,errorLogger:async()=>{},conversionLogger:async()=>true});t.after(()=>app.close());const request=await createTestSession(app.url);return {calls,request,post:(route,body)=>request(route,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)})};}
async function edit(post,job,value){const viewed=await post('/api/chart-inspect',{jobId:job.id,chartIndex:0}),view=await viewed.json();assert.equal(viewed.status,200,JSON.stringify(view));const edited=await post('/api/chart-edit',{jobId:job.id,chartIndex:0,expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value}]});return {response:edited,result:await edited.json()};}

async function syntheticRunner(args,{stale=false}={}){
 if(args.operation==='inspect-html')return {inspection:{snapshotId:'snapshot',choices:[{id:'candidate',convertible:true}],regions:[],uncertainties:[]}};
 if(['analyze-html','analyze-html-selection'].includes(args.operation)){
  const input=await readInput(args.input),model=structuredClone((await fixtureData()).model),chosen=args.input.sizePolicy??{mode:'contain',targetWidthEmu:12192000,targetHeightEmu:6858000,marginColor:'#ffffff'};
  if(!stale)for(const marker of input.preservedNative??[]){
   const node=model.slides.find(slide=>slide.id===marker.slideId)?.nodes.find(item=>item.id===marker.nodeId);
   if(node)node.content.preservedNative={kind:marker.kind,payload:marker.payload};
  }
  return {input,measured:{model,measurements:[],environment:{},diagnostics:[],previews:[],sizePolicy:{...chosen,source:'custom',slides:[]}}};
 }
 throw new Error(`Unexpected operation: ${args.operation}`);
}

async function browserRunner({input:source,operation}){
 if(operation==='export-pptx')return exportPptx(source);
 if(operation!=='analyze-html')throw new Error(`Unexpected operation: ${operation}`);
 const input=await readInput(source),runtime=await createBrowserRuntime();
 try{return {input,measured:await measureInput(input,runtime,{viewport:source.viewport})};}
 finally{await runtime.close();}
}

test('chart reanalysis receives the original size and viewport',{timeout:30000},async t=>{
 const {post,calls}=await withApp(t,{conversionRunner:syntheticRunner}),html=await fixture();
 const response=await post('/api/analyze',{html,fileName:'chart.html',viewport,sizePolicy:policy}),job=await response.json();assert.equal(response.status,200,JSON.stringify(job));
 const changed=await edit(post,job,'2.5');assert.equal(changed.response.status,200,JSON.stringify(changed.result));
 const analyses=calls.filter(call=>call.operation==='analyze-html');assert.equal(analyses.length,2);assert.deepEqual(analyses[1].viewport,viewport);assert.deepEqual(analyses[1].sizePolicy,policy);assert.equal(changed.result.job.sizePolicy.targetWidthEmu,policy.targetWidthEmu);
});

test('a stale reanalysis cannot replace the existing job after a chart edit',{timeout:30000},async t=>{
 const {post,request}=await withApp(t,{conversionRunner:args=>syntheticRunner(args,{stale:true})}),html=await fixture();
 const response=await post('/api/analyze',{html,fileName:'chart.html',viewport,sizePolicy:policy});
 const before=await response.json();assert.equal(response.status,200,JSON.stringify(before));
 // This runner reuses the original measured model even when given edited HTML.
 // Its matching slide/node IDs must not make that stale payload authoritative.
 const changed=await edit(post,before,'2.5');assert.equal(changed.response.status,400,JSON.stringify(changed.result));
 const afterResponse=await request(`/api/jobs/${before.id}`),after=await afterResponse.json();
 assert.equal(afterResponse.status,200);assert.equal(after.sourceDigest,before.sourceDigest);
 assert.deepEqual(after.sizePolicy,before.sizePolicy);assert.equal(after.editedHtmlUrl,null);
 const viewed=await post('/api/chart-inspect',{jobId:before.id,chartIndex:0}),view=await viewed.json();
 assert.equal(viewed.status,200,JSON.stringify(view));assert.equal(view.rows.find(row=>row.cell==='B2').workbookValue,'10');
});

test('reanalysis of different source HTML cannot replace the existing job',{timeout:30000},async t=>{
 const html=await fixture();let analyses=0;
 const conversionRunner=async args=>{
  const result=await syntheticRunner(args);
  if(args.operation==='analyze-html'&&++analyses===2)result.input.source.html=html;
  return result;
 };
 const {post,request}=await withApp(t,{conversionRunner});
 const analyzed=await post('/api/analyze',{html,viewport,sizePolicy:policy}),before=await analyzed.json();assert.equal(analyzed.status,200,JSON.stringify(before));
 const changed=await edit(post,before,'2.5');assert.equal(changed.response.status,400,JSON.stringify(changed.result));
 const after=await (await request(`/api/jobs/${before.id}`)).json();assert.equal(after.sourceDigest,before.sourceDigest);assert.equal(after.editedHtmlUrl,null);assert.equal(after.exportAvailable,true);
});

test('repeated chart edits preserve the complete source settings and a failed later edit',{timeout:30000},async t=>{
 let analyses=0;
 const conversionRunner=args=>syntheticRunner(args,{stale:args.operation==='analyze-html'&&++analyses===4});
 const {post,request,calls}=await withApp(t,{conversionRunner}),html=await fixture();
 const slideSelector='[data-slide-id="slide-1"]',assets=[{path:'unused.png',mime:'image/png',base64:png.toString('base64')}];
 const response=await post('/api/analyze',{html,fileName:'chart.html',viewport,sizePolicy:policy,slideSelector,assets});
 const original=await response.json();assert.equal(response.status,200,JSON.stringify(original));
 const first=await edit(post,original,'2.5');assert.equal(first.response.status,200,JSON.stringify(first.result));
 const second=await edit(post,first.result.job,'3.75');assert.equal(second.response.status,200,JSON.stringify(second.result));
 const beforeResponse=await request(second.result.job.editedHtmlUrl),beforeHtml=await beforeResponse.text();
 const failed=await edit(post,second.result.job,'8.5');assert.equal(failed.response.status,400,JSON.stringify(failed.result));
 const afterResponse=await request(second.result.job.editedHtmlUrl);assert.equal(afterResponse.status,200);assert.equal(await afterResponse.text(),beforeHtml);
 const after=await (await request(`/api/jobs/${original.id}`)).json();
 assert.equal(after.sourceDigest,second.result.job.sourceDigest);assert.deepEqual(after.sizePolicy,second.result.job.sizePolicy);assert.equal(after.exportAvailable,true);
 const current=inspectExactChartHtml(beforeHtml,{slideId:'slide-1',nodeId:'chart'});
 assert.equal(current.rows.find(row=>row.cell==='B2').workbookValue,'3.75');
 const inputs=calls.filter(call=>call.operation==='analyze-html');assert.equal(inputs.length,4);
 for(const input of inputs){
  assert.deepEqual(input.viewport,viewport);assert.deepEqual(input.sizePolicy,policy);assert.equal(input.slideSelector,slideSelector);
  assert.equal(input.assets.length,1);assert.equal(input.assets[0].path,'unused.png');assert.equal(input.assets[0].mime,'image/png');assert.deepEqual(input.assets[0].bytes,png);
 }
 assert.equal(inputs[0].html,html);assert.notEqual(inputs[1].html,html);assert.equal(inputs[2].html,beforeHtml);assert.notEqual(inputs[3].html,beforeHtml);
 const retry=await edit(post,after,'4.25');assert.equal(retry.response.status,200,JSON.stringify(retry.result));
 const retryHtml=await (await request(retry.result.job.editedHtmlUrl)).text();
 assert.equal(inspectExactChartHtml(retryHtml,{slideId:'slide-1',nodeId:'chart'}).rows.find(row=>row.cell==='B2').workbookValue,'4.25');
});

test('cancelling a reanalysis preserves the last applied chart even if the runner finishes',{timeout:30000},async t=>{
 let analyses=0,signalStarted;const started=new Promise(resolve=>{signalStarted=resolve;});
 const conversionRunner=async args=>{
  if(args.operation==='analyze-html'&&++analyses===3){
   signalStarted();await new Promise(resolve=>{if(args.signal.aborted)resolve();else args.signal.addEventListener('abort',resolve,{once:true});});
  }
  return syntheticRunner(args);
 };
 const {post,request}=await withApp(t,{conversionRunner}),html=await fixture();
 const analyzed=await post('/api/analyze',{html,viewport,sizePolicy:policy}),job=await analyzed.json();assert.equal(analyzed.status,200,JSON.stringify(job));
 const first=await edit(post,job,'2.5');assert.equal(first.response.status,200,JSON.stringify(first.result));
 const before=await (await request(first.result.job.editedHtmlUrl)).text();
 const inspect=await post('/api/chart-inspect',{jobId:job.id,chartIndex:0}),view=await inspect.json();assert.equal(inspect.status,200,JSON.stringify(view));
 const operationId=randomUUID(),pending=post('/api/chart-edit',{jobId:job.id,chartIndex:0,operationId,expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value:'3.75'}]});
 await started;
 const cancelled=await post(`/api/jobs/${job.id}/cancel`,{operationId});assert.equal(cancelled.status,200,JSON.stringify(await cancelled.json()));
 await pending;
 const afterResponse=await request(first.result.job.editedHtmlUrl);assert.equal(afterResponse.status,200);assert.equal(await afterResponse.text(),before);
 const after=await (await request(`/api/jobs/${job.id}`)).json();assert.equal(after.sourceDigest,first.result.job.sourceDigest);assert.equal(after.exportAvailable,true);
 assert.equal(inspectExactChartHtml(before,{slideId:'slide-1',nodeId:'chart'}).rows.find(row=>row.cell==='B2').workbookValue,'2.5');
 const retry=await edit(post,after,'4.25');assert.equal(retry.response.status,200,JSON.stringify(retry.result));
 const retryHtml=await (await request(retry.result.job.editedHtmlUrl)).text();
 assert.equal(inspectExactChartHtml(retryHtml,{slideId:'slide-1',nodeId:'chart'}).rows.find(row=>row.cell==='B2').workbookValue,'4.25');
});

test('browser reanalysis and PowerPoint export keep the requested size after consecutive edits',{timeout:180000},async t=>{
 const {post,request}=await withApp(t,{conversionRunner:browserRunner}),html=await fixture();
 const analyzed=await post('/api/analyze',{html,viewport,sizePolicy:policy,slideSelector:'[data-slide-id="slide-1"]'});
 const original=await analyzed.json();assert.equal(analyzed.status,200,JSON.stringify(original));
 const first=await edit(post,original,'2.5');assert.equal(first.response.status,200,JSON.stringify(first.result));
 const second=await edit(post,first.result.job,'3.75');assert.equal(second.response.status,200,JSON.stringify(second.result));
 const output=await post('/api/export',{jobId:original.id}),exported=await output.json();assert.equal(output.status,200,JSON.stringify(exported));
 const downloaded=await request(exported.downloadUrl),parts=unzipSync(new Uint8Array(await downloaded.arrayBuffer()));
 assert.match(strFromU8(parts['ppt/presentation.xml']),/<p:sldSz[^>]*cx="9144000"[^>]*cy="6858000"/);
 const chart=Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));assert.ok(chart);
 assert.match(strFromU8(parts[chart]),/<c:v>3\.75<\/c:v>/);
});

test('chart edits retain requested size, viewport, assets and the prior edit',{timeout:180000},async t=>{
 const {post,request,calls}=await withApp(t),source=await fixture();
 const response=await post('/api/analyze',{html:source,fileName:'chart.html',viewport,sizePolicy:policy,assets:[{path:'x.png',mime:'image/png',base64:png.toString('base64')}]});
 const original=await response.json();assert.equal(response.status,200,JSON.stringify(original));assert.equal(original.editableCharts.length,1);assert.equal(original.sizePolicy.targetWidthEmu,policy.targetWidthEmu);
 const first=await edit(post,original,'2.5');assert.equal(first.response.status,200,JSON.stringify(first.result));assert.equal(first.result.job.sizePolicy.targetWidthEmu,policy.targetWidthEmu);assert.equal(first.result.job.sizePolicy.targetHeightEmu,policy.targetHeightEmu);assert.equal(first.result.job.sizePolicy.marginColor.toLowerCase(),policy.marginColor);
 const second=await edit(post,first.result.job,'3.75');assert.equal(second.response.status,200,JSON.stringify(second.result));assert.equal(second.result.job.sizePolicy.targetWidthEmu,policy.targetWidthEmu);
 const analyses=calls.filter(call=>call.operation==='analyze-html');assert.equal(analyses.length,3);for(const call of analyses){assert.deepEqual(call.viewport,viewport);assert.deepEqual(call.sizePolicy,policy);}
 const edited=await request(second.result.job.editedHtmlUrl);assert.equal(edited.status,200);const html=await edited.text();assert.equal(inspectExactChartHtml(html,{slideId:'slide-1',nodeId:'chart'}).rows.find(row=>row.cell==='B2').workbookValue,'3.75');assert.notEqual(html,source);
 const exportResponse=await post('/api/export',{jobId:original.id}),exported=await exportResponse.json();assert.equal(exportResponse.status,200,JSON.stringify(exported));
 const downloaded=await request(exported.downloadUrl),parts=unzipSync(new Uint8Array(await downloaded.arrayBuffer()));assert.match(strFromU8(parts['ppt/presentation.xml']),/<p:sldSz[^>]*cx="9144000"[^>]*cy="6858000"/);assert.ok(Object.keys(parts).some(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name)));
});

test('candidate-selected chart editing is refused without changing the existing job',{timeout:180000},async t=>{
 const {post,request}=await withApp(t,{conversionRunner:syntheticRunner}),html=await fixture();
 const response=await post('/api/inspect',{html,fileName:'selected.html',viewport,sizePolicy:policy}),inspection=await response.json();assert.equal(response.status,200,JSON.stringify(inspection));
 const selected=await post(`/api/jobs/${inspection.id}/select`,{snapshotId:'snapshot',choiceId:'candidate'}),job=await selected.json();assert.equal(selected.status,200,JSON.stringify(job));assert.equal(job.editableCharts.length,1);
 const changed=await edit(post,job,'2.5');assert.equal(changed.response.status,409,JSON.stringify(changed.result));assert.match(changed.result.error,/선택|범위/);
 const current=await request(`/api/jobs/${job.id}`),unchanged=await current.json();assert.equal(current.status,200);assert.equal(unchanged.sourceDigest,job.sourceDigest);assert.deepEqual(unchanged.sizePolicy,job.sizePolicy);assert.equal(unchanged.editedHtmlUrl,null);
});

test('document pagination refuses preserved native objects instead of silently flattening them',async()=>{
 const original=await fixture(),tag=/<img\b[^>]*data-pptx-preserved="[^"]*"[^>]*>/.exec(original)?.[0];assert.ok(tag);
 const html=`<!doctype html><html data-slidehandoff="1"><body data-slide data-slide-id="slide-1" data-ppt-width-emu="9144000" data-ppt-height-emu="5143500" style="width:960px;margin:0">${tag}</body></html>`,input=await readInput({html});assert.equal(input.preservedNative.length,1);assert.ok(!input.diagnostics.some(item=>item.severity==='error'));
 let rendered=false;const result=await measurePaginatedInput(input,{environment:{},render:async()=>{rendered=true;throw new Error('must reject before rendering');}});
 assert.ok(result.diagnostics.some(item=>item.severity==='error'&&item.code==='PAGINATION_UNSUPPORTED'&&item.reasonKey==='PAGINATION_PRESERVED_NATIVE_UNSUPPORTED'));assert.equal(result.model,null);assert.equal(rendered,false);
});
