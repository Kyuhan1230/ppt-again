import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {capturePreservedChart,validatePreservedChart,applyPreservedCharts} from '../src/html-to-pptx/preserved-chart.mjs';
import {createPackageBudget} from '../src/html-to-pptx/package-budget.mjs';
import {inspectExactChartValues,prepareExactChartEdits,finalizeExactChartEdits} from '../src/html-to-pptx/chart-exact-edit.mjs';
import {createExactChartPreviewRenderer} from '../src/html-to-pptx/chart-exact-preview.mjs';

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
let fixturePromise;
async function fixture(){
 fixturePromise??=(async()=>{
  const ppt=new PptxGenJS(),slide=ppt.addSlide();
  addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),chart='ppt/charts/chart1.xml';
  const source=strFromU8(parts[chart]);
  parts[chart]=strToU8(source.replace('<c:v>10</c:v>','<c:v>1.234567890123456789</c:v>').replace('<c:v>20</c:v>','<c:v>20.00000000000000001</c:v>'));
  const workbookPath=Object.keys(parts).find(k=>k.endsWith('.xlsx')),workbook=unzipSync(parts[workbookPath]),sheet='xl/worksheets/sheet1.xml',before=strFromU8(workbook[sheet]);
  workbook[sheet]=strToU8(before.replace('<c r="B2"><v>10</v></c>','<c r="B2"><v>1.2345678901234567</v></c>'));
  assert.notEqual(strFromU8(workbook[sheet]),before);parts[workbookPath]=zipSync(workbook);
  return capturePreservedChart(parts,chart,png,{budget:createPackageBudget(),contentTypeFor:p=>p.endsWith('.xlsx')?'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':p.endsWith('.xml')?'application/vnd.openxmlformats-officedocument.drawingml.chart+xml':null});
 })();return structuredClone(await fixturePromise);
}

test('exact editor exposes workbook and cached decimals separately without changing either',async()=>{
 const payload=await fixture(),before=JSON.stringify(payload),view=inspectExactChartValues(payload),b2=view.rows.find(r=>r.sheet==='Sheet1'&&r.cell==='B2'),b3=view.rows.find(r=>r.sheet==='Sheet1'&&r.cell==='B3');
 assert.ok(b2&&b3);assert.equal(b2.workbookValue,'1.2345678901234567');assert.equal(b2.chartValues[0].value,'1.234567890123456789');
 assert.equal(b2.differs,true);assert.equal(b3.workbookValue,'20');assert.equal(b3.chartValues[0].value,'20.00000000000000001');assert.equal(b3.differs,true);
 assert.equal(JSON.stringify(payload),before);assert.match(view.fingerprint,/^[a-f0-9]{64}$/);
});

test('only an explicitly edited cell is updated, and a fresh chart preview is required',async()=>{
 const payload=await fixture(),before=inspectExactChartValues(payload),value='2.9876543210987654321';
 const draft=prepareExactChartEdits(payload,{expectedFingerprint:before.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value}]});
 assert.equal(draft.requiresPreviewRefresh,true);assert.equal(draft.changedCells,1);assert.throws(()=>validatePreservedChart(draft));
 await assert.rejects(()=>finalizeExactChartEdits(draft,{}),/미리보기/);
 let calls=0;const done=await finalizeExactChartEdits(draft,{renderPreview:async candidate=>{calls++;const after=inspectExactChartValues(candidate),b2=after.rows.find(r=>r.cell==='B2'),b3=after.rows.find(r=>r.cell==='B3');
  assert.equal(b2.workbookValue,value);assert.equal(b2.chartValues[0].value,value);assert.equal(b2.differs,false);
  assert.equal(b3.workbookValue,'20');assert.equal(b3.chartValues[0].value,'20.00000000000000001');assert.equal(b3.differs,true);return png;}});
 assert.equal(calls,1);assert.ok(validatePreservedChart(done.payload));assert.deepEqual(Buffer.from(done.previewBytes),png);
});

test('stale snapshots, duplicate cell edits, invalid and unrepresentable numbers are rejected',async()=>{
 const payload=await fixture(),view=inspectExactChartValues(payload),base={sheet:'Sheet1',cell:'B2',value:'2.5'};
 assert.throws(()=>prepareExactChartEdits(payload,{expectedFingerprint:'0'.repeat(64),edits:[base]}),/변경/);
 assert.throws(()=>prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[base,base]}));
 for(const value of ['NaN','Infinity','1e400','1e-400','1,2',' 1.25',''])assert.throws(()=>prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[{...base,value}]}),value);
 assert.throws(()=>prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[{...base,cell:'Z99'}]}));
});

test('a deliberately edited workbook cell updates every chart point referencing it',async()=>{
 const original=await fixture(),xml=Buffer.from(original.chartXml,'base64').toString('utf8'),series=/<c:ser>[\s\S]*?<\/c:ser>/.exec(xml)?.[0];assert.ok(series);
 const duplicate=series.replace('<c:idx val="0"/>','<c:idx val="1"/>').replace('<c:order val="0"/>','<c:order val="1"/>');
 const payload={...original,chartXml:Buffer.from(xml.replace(series,series+duplicate)).toString('base64')};validatePreservedChart(payload);
 const view=inspectExactChartValues(payload),row=view.rows.find(item=>item.cell==='B2');assert.equal(row.chartValues.length,2);
 const draft=prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value:'7.1234567890123456789'}]});assert.equal(draft.changedPoints,2);
 const done=await finalizeExactChartEdits(draft,{renderPreview:async()=>png}),updated=inspectExactChartValues(done.payload).rows.find(item=>item.cell==='B2');
 assert.equal(updated.workbookValue,'7.1234567890123456789');assert.deepEqual(updated.chartValues.map(point=>point.value),['7.1234567890123456789','7.1234567890123456789']);
});

test('quoted sheet names and horizontal references identify the correct numeric cell',async()=>{
 const original=await fixture(),chart=Buffer.from(original.chartXml,'base64').toString('utf8'),workbook=unzipSync(Buffer.from(original.workbook,'base64'));
 const book='xl/workbook.xml',sheet='xl/worksheets/sheet1.xml';workbook[book]=strToU8(strFromU8(workbook[book]).replace('name="Sheet1"','name="Sales &apos;25"'));
 const before=strFromU8(workbook[sheet]),after=before.replace('<c r="B2"><v>1.2345678901234567</v></c>','<c r="B2"><v>1.2345678901234567</v></c><c r="C2"><v>20</v></c>');
 assert.notEqual(after,before);workbook[sheet]=strToU8(after);
 const changed=chart.replaceAll('Sheet1!',"'Sales ''25'!").replace('$B$2:$B$3','$B$2:$C$2');
 assert.notEqual(changed,chart);const payload={...original,chartXml:Buffer.from(changed).toString('base64'),workbook:Buffer.from(zipSync(workbook)).toString('base64')};validatePreservedChart(payload);
 const view=inspectExactChartValues(payload);assert.ok(view.rows.some(row=>row.sheet==="Sales '25"&&row.cell==='C2'));
 const draft=prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[{sheet:"Sales '25",cell:'C2',value:'19.1234567890123456789'}]});
 const done=await finalizeExactChartEdits(draft,{renderPreview:async()=>png}),row=inspectExactChartValues(done.payload).rows.find(item=>item.cell==='C2');
 assert.equal(row.workbookValue,'19.1234567890123456789');assert.equal(row.chartValues[0].value,'19.1234567890123456789');
});

test('opening the exact editor and submitting no edits leaves original bytes untouched',async()=>{
 const payload=await fixture(),view=inspectExactChartValues(payload),draft=prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[]});
 assert.equal(draft.requiresPreviewRefresh,false);
 const done=await finalizeExactChartEdits(draft,{});assert.deepEqual(done.payload,payload);assert.equal(done.previewBytes,null);
});

test('the same draft cannot be committed concurrently, and failed rendering can be retried',async()=>{
 const payload=await fixture(),view=inspectExactChartValues(payload),draft=prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value:'2.5'}]});
 await assert.rejects(()=>finalizeExactChartEdits(draft,{renderPreview:async()=>{throw new Error('render failed');}}),/render failed/);
 let resolvePreview;const pending=finalizeExactChartEdits(draft,{renderPreview:()=>new Promise(resolve=>{resolvePreview=resolve;})});
 await assert.rejects(()=>finalizeExactChartEdits(draft,{renderPreview:async()=>png}),/처리 중/);resolvePreview(png);
 assert.ok((await pending).payload);await assert.rejects(()=>finalizeExactChartEdits(draft,{renderPreview:async()=>png}),/만료/);
});

test('preview renderer builds an isolated one-chart PPTX and rejects bad preview or geometry',async()=>{
 const payload=await fixture(),calls=[];
 const geometry={slideWidthCssPx:960,slideHeightCssPx:540,boxCssPx:{x:96,y:96,w:400,h:300},pptxSizeEmu:{width:9144000,height:5143500},backgroundColor:'#ffffff'};
 const render=createExactChartPreviewRenderer(geometry,{renderCharts:async (bytes,requests)=>{
  const parts=unzipSync(bytes);calls.push(requests);assert.deepEqual(requests,[{slideNumber:1,shapeId:2}]);
  assert.equal(Object.keys(parts).filter(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name)).length,1);
  assert.equal(Object.keys(parts).filter(name=>name.endsWith('.xlsx')).length,1);
  assert.equal(Object.keys(parts).filter(name=>/^ppt\/media\//.test(name)&&!name.endsWith('/')).length,0);
  assert.doesNotMatch(strFromU8(parts['ppt/slides/slide1.xml']),/<p:pic>/);
  return [{slideNumber:1,shapeId:2,bytes:png}];
 }});
 assert.deepEqual(Buffer.from(await render({payload,previousPreviewBytes:png})),png);assert.equal(calls.length,1);
 await assert.rejects(()=>render({payload,previousPreviewBytes:Buffer.from('invalid')}));assert.equal(calls.length,1);
 assert.throws(()=>createExactChartPreviewRenderer({...geometry,boxCssPx:{...geometry.boxCssPx,w:0}}));
});

test('PowerPoint renders a synthetic chart after an exact decimal edit',{skip:process.platform!=='win32'||process.env.PPT_AGAIN_OFFICE_TEST!=='1'},async()=>{
 const payload=await fixture(),view=inspectExactChartValues(payload),value='2.9876543210987654321';
 const draft=prepareExactChartEdits(payload,{expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value}]});
 async function asPptx(chartPayload,imageBytes){
  const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.addImage({x:1,y:1,w:4,h:3,data:'data:image/png;base64,'+Buffer.from(imageBytes).toString('base64'),objectName:'chart-preview'});
  return applyPreservedCharts(new Uint8Array(await ppt.write({outputType:'uint8array'})),[{slideNumber:1,objectId:2,payload:chartPayload}]);
 }
 const render=createExactChartPreviewRenderer({slideWidthCssPx:960,slideHeightCssPx:540,boxCssPx:{x:96,y:96,w:400,h:300},pptxSizeEmu:{width:9144000,height:5143500},backgroundColor:'#ffffff'});
 const finalized=await finalizeExactChartEdits(draft,{renderPreview:candidate=>render({payload:candidate,previousPreviewBytes:png})});
 assert.ok(finalized.previewBytes.length>1000);const output=unzipSync(await asPptx(finalized.payload,finalized.previewBytes));
 const chartPath=Object.keys(output).find(key=>/^ppt\/charts\/chart\d+\.xml$/.test(key)),workbookPath=Object.keys(output).find(key=>key.endsWith('.xlsx'));
 assert.ok(strFromU8(output[chartPath]).includes(`<c:v>${value}</c:v>`));
 assert.ok(strFromU8(unzipSync(output[workbookPath])['xl/worksheets/sheet1.xml']).includes(`<v>${value}</v>`));
 const checked=inspectExactChartValues(finalized.payload);assert.equal(checked.rows.find(row=>row.cell==='B2').workbookValue,value);
});
