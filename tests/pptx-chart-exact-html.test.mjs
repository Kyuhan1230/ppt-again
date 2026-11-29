import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';
import {inspectExactChartHtml,editExactChartHtml} from '../src/html-to-pptx/chart-exact-html.mjs';

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
const render=async (_bytes,charts)=>charts.map(chart=>({...chart,bytes:png}));
let fixturePromise;
async function fixture(){
 fixturePromise??=(async()=>{
  const ppt=new PptxGenJS(),slide=ppt.addSlide();
  addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),chart='ppt/charts/chart1.xml';
  parts[chart]=strToU8(strFromU8(parts[chart]).replace('<c:v>10</c:v>','<c:v>1.234567890123456789</c:v>'));
  const wp=Object.keys(parts).find(name=>name.endsWith('.xlsx')),workbook=unzipSync(parts[wp]),sheet='xl/worksheets/sheet1.xml';
  workbook[sheet]=strToU8(strFromU8(workbook[sheet]).replace('<c r="B2"><v>10</v></c>','<c r="B2"><v>1.2345678901234567</v></c>'));parts[wp]=zipSync(workbook);
  const imported=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:render});assert.equal(imported.status,'parsed',JSON.stringify(imported.diagnostics));
  const sourceSlide=imported.model.slides[0],node=sourceSlide.nodes.find(n=>n.content?.preservedNative?.kind==='chart');assert.ok(node);
  return {html:exportHtml(imported.model).html,slideId:sourceSlide.id,nodeId:node.id};
 })();return {...await fixturePromise};
}

test('an exact HTML edit preserves the requested string through PPTX reimport',async()=>{
 const {html,slideId,nodeId}=await fixture(),view=inspectExactChartHtml(html,{slideId,nodeId}),value='2.9876543210987654321';
 assert.equal(view.rows.find(row=>row.cell==='B2').differs,true);
 const updated=await editExactChartHtml(html,{slideId,nodeId,expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value}]},{renderPreview:async()=>png});
 assert.notEqual(updated.html,html);assert.equal(updated.changedCells,1);
 const after=inspectExactChartHtml(updated.html,{slideId,nodeId}).rows.find(row=>row.cell==='B2');
 assert.equal(after.workbookValue,value);assert.equal(after.chartValues[0].value,value);
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(await readInput({html:updated.html}),runtime),out=await exportPptx(measured);assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));
  const again=await readPptx(out.pptxBytes,{allowPartial:true},{renderChartImages:render});assert.equal(again.status,'parsed',JSON.stringify(again.diagnostics));
  const htmlAgain=exportHtml(again.model).html,slide=again.model.slides[0],node=slide.nodes.find(n=>n.content?.preservedNative?.kind==='chart');assert.ok(node);
  const row=inspectExactChartHtml(htmlAgain,{slideId:slide.id,nodeId:node.id}).rows.find(item=>item.cell==='B2');
  assert.equal(row.workbookValue,value);assert.equal(row.chartValues[0].value,value);
 }finally{await runtime.close();}
});

test('unchanged HTML is retained byte-for-byte and stale fingerprints are rejected',async()=>{
 const {html,slideId,nodeId}=await fixture(),view=inspectExactChartHtml(html,{slideId,nodeId});let calls=0;
 const same=await editExactChartHtml(html,{slideId,nodeId,expectedFingerprint:view.fingerprint,edits:[]},{renderPreview:async()=>{calls++;return png;}});
 assert.equal(same.html,html);assert.equal(calls,0);
 await assert.rejects(()=>editExactChartHtml(html,{slideId,nodeId,expectedFingerprint:'0'.repeat(64),edits:[{sheet:'Sheet1',cell:'B2',value:'1.5'}]},{renderPreview:async()=>png}),/변경/);
});

test('editing refuses modified previews and respects the 16 MiB HTML limit',async()=>{
 const {html,slideId,nodeId}=await fixture(),view=inspectExactChartHtml(html,{slideId,nodeId});
 const modified=html.replace('data:image/png;base64,','data:image/png;base64,A');assert.notEqual(modified,html);
 assert.throws(()=>inspectExactChartHtml(modified,{slideId,nodeId}));
 const padded=html+' '.repeat(16*1024*1024-Buffer.byteLength(html));
 await assert.rejects(()=>editExactChartHtml(padded,{slideId,nodeId,expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value:'2.'+'1234567890'.repeat(50)}]},{renderPreview:async()=>png}),/16MiB/);
});

test('a workbook duplicated across chart carriers cannot be edited independently',async()=>{
 const {html,slideId,nodeId}=await fixture(),tag=/<img\b[^>]*data-pptx-preserved="[^"]*"[^>]*>/.exec(html)?.[0];assert.ok(tag);
 const duplicate=tag.replace(`data-source-id="${nodeId}"`,`data-source-id="${nodeId}-copy"`);assert.notEqual(duplicate,tag);
 const shared=html.replace('</section>',duplicate+'</section>'),view=inspectExactChartHtml(shared,{slideId,nodeId});assert.equal(view.linkedChartCopies,1);
 await assert.rejects(()=>editExactChartHtml(shared,{slideId,nodeId,expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value:'2.5'}]},{renderPreview:async()=>png}),/다른 차트/);
 await assert.rejects(()=>runConversion({operation:'edit-chart',input:{html:shared,slideId,nodeId,expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value:'2.5'}],geometry:{slideWidthCssPx:640,slideHeightCssPx:360,boxCssPx:{x:20,y:20,w:300,h:180}}}}),{code:'CHART_SHARED_DATA_UNSUPPORTED'});
});

test('duplicate chart image attributes are rejected without altering the original',async()=>{
 const {html,slideId,nodeId}=await fixture(),duplicated=html.replace('data-pptx-preserved=', 'data-pptx-preserved="duplicate" data-pptx-preserved=');
 assert.notEqual(duplicated,html);assert.throws(()=>inspectExactChartHtml(duplicated,{slideId,nodeId}));
});

test('production 512 MB worker inspects a 15 MB HTML with large image attributes',async()=>{
 const {html,slideId,nodeId}=await fixture(),image='<img src="data:image/png;base64,'+'A'.repeat(900000)+'">',large=html.replace('</body>',image.repeat(17)+'</body>');
 assert.ok(Buffer.byteLength(large)>15_000_000&&Buffer.byteLength(large)<16*1024*1024);
 const result=await runConversion({operation:'inspect-chart',input:{html:large,slideId,nodeId}});
 assert.equal(result.view.rows.length,2);assert.equal(result.view.precisionRisk,true);
});
