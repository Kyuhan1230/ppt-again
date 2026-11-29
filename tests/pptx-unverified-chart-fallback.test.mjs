import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
let originalPromise;
async function fixture(){
 originalPromise??=(async()=>{
  const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  for(const [id,x] of [['fallback-chart',96],['direct-chart',550]])addNativeChart(slide,{id,kind:'chart',boxCssPx:{x,y:100,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:id,legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  return unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
 })();
 const parts={...await originalPromise};
 change(parts,'ppt/charts/chart1.xml',x=>x.replace('<c:chart>','<c:style val="9"/><c:chart>'));
 const chart='ppt/charts/chart2.xml',rels='ppt/charts/_rels/chart2.xml.rels',target=/Target="([^"]+\.xlsx)"/.exec(strFromU8(parts[rels]))?.[1];assert.ok(target);
 delete parts[path.posix.normalize(path.posix.join(path.posix.dirname(chart),target))];delete parts[rels];
 change(parts,chart,x=>x
  .replace(/<c:tx>\s*<c:strRef>[\s\S]*?<\/c:strRef>\s*<\/c:tx>/,'<c:tx><c:v>Series</c:v></c:tx>')
  .replace(/<c:multiLvlStrRef>[\s\S]*?<\/c:multiLvlStrRef>/,'<c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit>')
  .replace(/<c:numRef>[\s\S]*?<\/c:numRef>/,'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numLit>')
  .replace(/<c:externalData\b[\s\S]*?<\/c:externalData>/,''));
 return parts;
}
function change(parts,key,fn){const before=strFromU8(parts[key]),after=fn(before);assert.notEqual(after,before,key);parts[key]=strToU8(after);}
function hideDirectChart(parts,wrap){
 change(parts,'ppt/slides/slide1.xml',x=>x.replace(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/g,frame=>frame.includes('name="direct-chart"')?wrap(frame):frame));
}
function addExternalFormula(parts){
 change(parts,'ppt/charts/chart2.xml',x=>x.replace('<c:chartSpace ','<c:chartSpace xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ').replace('</c:chartSpace>','<c:extLst><c:ext uri="{02D57815-91ED-43CB-92C2-25804820EDAC}"><c15:datalabelsRange><c15:f>[external.xlsx]Sheet1!$A$1</c15:f></c15:datalabelsRange></c:ext></c:extLst></c:chartSpace>'));
}
async function readWithRenderer(parts){
 let calls=0;const result=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:async (_bytes,charts)=>{calls++;return charts.map(chart=>({...chart,bytes:png}));}});
 return {result,calls};
}

test('a direct-data chart hidden in AlternateContent cannot reach PowerPoint unverified',async()=>{
 const parts=await fixture();addExternalFormula(parts);
 hideDirectChart(parts,frame=>`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">${frame}</mc:Choice><mc:Fallback/></mc:AlternateContent>`);
 const {result,calls}=await readWithRenderer(parts);
 assert.equal(calls,0);assert.equal(result.status,'failed');
 const diagnostic=result.diagnostics.find(item=>item.reasonKey==='PPTX_UNVERIFIED_CHART_PART');assert.ok(diagnostic,JSON.stringify(result.diagnostics));assert.match(publicDiagnostic(diagnostic).reason,/차트.*검증/);
});

test('a chart part missed by slide traversal cannot reach PowerPoint',async()=>{
 const parts=await fixture();hideDirectChart(parts,()=> '');
 const {result,calls}=await readWithRenderer(parts);
 assert.equal(calls,0);assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(item=>item.reasonKey==='PPTX_UNVERIFIED_CHART_PART'),JSON.stringify(result.diagnostics));
});

test('an unreferenced chart with a nonstandard path is detected by its content type',async()=>{
 const parts=await fixture();addExternalFormula(parts);hideDirectChart(parts,()=> '');
 parts['ppt/other/hidden.xml']=parts['ppt/charts/chart2.xml'];delete parts['ppt/charts/chart2.xml'];
 change(parts,'[Content_Types].xml',x=>x.replace('PartName="/ppt/charts/chart2.xml"','PartName="/ppt/other/hidden.xml"'));
 change(parts,'ppt/slides/_rels/slide1.xml.rels',x=>x.replace(/<Relationship\b[^>]*\bTarget="[^"]*chart2\.xml"[^>]*\/>/,''));
 const {result,calls}=await readWithRenderer(parts);
 assert.equal(calls,0);assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(item=>item.reasonKey==='PPTX_UNVERIFIED_CHART_PART'),JSON.stringify(result.diagnostics));
});

test('a chart relationship reveals an unvisited part even with a misleading content type',async()=>{
 const parts=await fixture();addExternalFormula(parts);hideDirectChart(parts,()=> '');
 parts['ppt/other/hidden.xml']=parts['ppt/charts/chart2.xml'];delete parts['ppt/charts/chart2.xml'];
 change(parts,'ppt/slides/_rels/slide1.xml.rels',x=>x.replace(/Target="[^"]*chart2\.xml"/,'Target="../other/hidden.xml"'));
 const {result,calls}=await readWithRenderer(parts);
 assert.equal(calls,0);assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(item=>item.reasonKey==='PPTX_UNVERIFIED_CHART_PART'),JSON.stringify(result.diagnostics));
});

test('an unvisited chartEx part cannot reach PowerPoint',async()=>{
 const parts=await fixture();hideDirectChart(parts,()=> '');
 parts['ppt/charts/chartEx2.xml']=parts['ppt/charts/chart2.xml'];delete parts['ppt/charts/chart2.xml'];
 change(parts,'[Content_Types].xml',x=>x.replace('PartName="/ppt/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"','PartName="/ppt/charts/chartEx2.xml" ContentType="application/vnd.ms-office.chartex+xml"'));
 change(parts,'ppt/slides/_rels/slide1.xml.rels',x=>x.replace(/<Relationship\b[^>]*\bTarget="[^"]*chart2\.xml"[^>]*\/>/,relation=>relation.replace('http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart','http://schemas.microsoft.com/office/2014/relationships/chartEx').replace('chart2.xml','chartEx2.xml')));
 const {result,calls}=await readWithRenderer(parts);
 assert.equal(calls,0);assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(item=>item.reasonKey==='PPTX_UNVERIFIED_CHART_PART'),JSON.stringify(result.diagnostics));
});

test('a verified direct-data chart does not block an unrelated chart fallback',async()=>{
 const {result,calls}=await readWithRenderer(await fixture());
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.equal(calls,1);
 assert.equal(result.model.slides[0].nodes.find(item=>item.id==='fallback-chart')?.kind,'image');
 assert.equal(result.model.slides[0].nodes.find(item=>item.id==='direct-chart')?.kind,'chart');
});
