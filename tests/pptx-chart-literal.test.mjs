import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readChartPackage} from '../src/html-to-pptx/read-chart.mjs';
import {validatePreservedChart} from '../src/html-to-pptx/preserved-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {createPackageBudget} from '../src/html-to-pptx/package-budget.mjs';
import {renderPowerPointChartImages} from '../src/html-to-pptx/powerpoint-chart-images.mjs';
import {chromium} from 'playwright-core';

const chart='ppt/charts/chart1.xml',rels='ppt/charts/_rels/chart1.xml.rels';
let originalPromise;
async function fixture(){
 originalPromise??=(async()=>{
  const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  addNativeChart(slide,{id:'literal-chart',kind:'chart',boxCssPx:{x:96,y:96,w:700,h:360},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['Alpha','Beta'],series:[{name:'First',values:[-1.5,20],color:'#1976d2'}],title:'Example',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  return unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
 })();return {...await originalPromise};
}
function change(parts,key,fn){const before=strFromU8(parts[key]),after=fn(before);assert.notEqual(after,before,key);parts[key]=strToU8(after);}
function literal(parts){
 change(parts,chart,x=>x
  .replace(/<c:tx>\s*<c:strRef>[\s\S]*?<\/c:strRef>\s*<\/c:tx>/,'<c:tx><c:v>First</c:v></c:tx>')
  .replace(/<c:multiLvlStrRef>[\s\S]*?<\/c:multiLvlStrRef>/,'<c:strLit><c:ptCount val="2"/><c:pt idx="1"><c:v>Beta</c:v></c:pt><c:pt idx="0"><c:v>Alpha</c:v></c:pt></c:strLit>')
  .replace(/<c:numRef>[\s\S]*?<\/c:numRef>/,'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>-1.5</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numLit>')
  .replace(/<c:externalData\b[\s\S]*?<\/c:externalData>/,''));
 delete parts[rels];for(const key of Object.keys(parts))if(key.endsWith('.xlsx'))delete parts[key];
 return parts;
}
function direct(parts,allowImageFallback=false,chartPath=chart){return readChartPackage(parts,chartPath,{budget:createPackageBudget(),allowImageFallback,contentTypeFor:p=>p===chartPath?'application/vnd.openxmlformats-officedocument.drawingml.chart+xml':p.endsWith('.xlsx')?'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':null});}
function manyNumericValues(parts,seriesCount,extraDigits=0,rendering='unsupported'){
 change(parts,chart,x=>{
  const source=/<c:ser>[\s\S]*?<\/c:ser>/.exec(x)?.[0];assert.ok(source);
  const series=Array.from({length:seriesCount},(_,i)=>{
   const first='-1.5'+'0'.repeat(99989+(i===0?extraDigits:0)),second='20.'+'0'.repeat(99990);
   return source.replace('<c:idx val="0"/>',`<c:idx val="${i}"/>`).replace('<c:order val="0"/>',`<c:order val="${i}"/>`).replace('<c:v>-1.5</c:v>',`<c:v>${first}</c:v>`).replace('<c:v>20</c:v>',`<c:v>${second}</c:v>`);
  }).join('');
  const result=x.replace(source,series);
  return rendering==='unsupported'?result.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>'):rendering==='style'?result.replace('<c:chart>','<c:style val="9"/><c:chart>'):result;
 });
 return [...strFromU8(parts[chart]).matchAll(/<c:v>([^<]*)<\/c:v>/g)].reduce((sum,match)=>sum+match[1].length,0);
}

test('literal values without a workbook stay editable and retain indexed data',async()=>{
 const parts=literal(await fixture()),result=direct(parts);
 assert.ok(result.content,JSON.stringify(result.diagnostics));assert.equal(result.workbookPath,null);
 assert.deepEqual(result.content.categories,['Alpha','Beta']);assert.deepEqual(result.content.series,[{name:'First',values:[-1.5,20],color:'#1976d2'}]);
 const presentation=await readPptx(zipSync(parts),{fontPolicy:'pretendard'});assert.equal(presentation.status,'parsed',JSON.stringify(presentation.diagnostics));
 const node=presentation.model.slides[0].nodes.find(n=>n.id==='literal-chart');assert.equal(node?.kind,'chart');assert.deepEqual(node.content.series[0].values,[-1.5,20]);
 const output=new PptxGenJS();output.layout='LAYOUT_WIDE';addNativeChart(output.addSlide(),node,{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const outputParts=unzipSync(new Uint8Array(await output.write({outputType:'uint8array'}))),outputChart=Object.keys(outputParts).find(p=>/^ppt\/charts\/chart\d+\.xml$/.test(p));assert.ok(outputChart);
 const again=direct(outputParts,false,outputChart);assert.ok(again.verifiedWorkbookPath,JSON.stringify(again.diagnostics));assert.deepEqual(again.content.categories,['Alpha','Beta']);assert.deepEqual(again.content.series[0].values,[-1.5,20]);
});
test('literal data can omit optional point counts',async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>x.replaceAll('<c:ptCount val="2"/>',''));
 const result=direct(parts);assert.ok(result.content,JSON.stringify(result.diagnostics));assert.deepEqual(result.content.categories,['Alpha','Beta']);
});
test('equivalent decimal spellings keep their values',async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>x.replace('<c:v>-1.5</c:v>','<c:v>-150e-2</c:v>'));
 const result=direct(parts);assert.ok(result.content,JSON.stringify(result.diagnostics));assert.deepEqual(result.content.series[0].values,[-1.5,20]);
});
for(const value of ['-1.5000000000000001','1e-400'])test(`literal value ${value} cannot be silently rounded`,async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>x.replace('<c:v>-1.5</c:v>',`<c:v>${value}</c:v>`));
 const result=direct(parts,true);assert.equal(result.content,null);assert.equal(result.imageFallbackEligible,true);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
});
test('a 1904 flag on a chart with numeric general-format values stays editable',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:date1904 val="0"/>','<c:date1904 val="1"/>'));
 const result=direct(parts);assert.ok(result.content,JSON.stringify(result.diagnostics));assert.deepEqual(result.content.series[0].values,[-1.5,20]);
});
test('rounded corners on an explicitly transparent borderless chart stay editable',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:roundedCorners val="0"/>','<c:roundedCorners val="1"/>'));
 const result=direct(parts);assert.ok(result.content,JSON.stringify(result.diagnostics));assert.deepEqual(result.content.series[0].values,[-1.5,20]);
});
test('a 1904 chart whose value axis inherits formatting is not silently converted',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:date1904 val="0"/>','<c:date1904 val="1"/>').replace('<c:numFmt formatCode="General" sourceLinked="0"/>','<c:numFmt formatCode="General" sourceLinked="1"/>'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
});
test('a present date1904 element without val means true',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:date1904 val="0"/>','<c:date1904/>').replace('<c:numFmt formatCode="General" sourceLinked="0"/>','<c:numFmt formatCode="General" sourceLinked="1"/>'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
});
test('rounded corners with a visible background are not silently converted',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:roundedCorners val="0"/>','<c:roundedCorners val="1"/>').replace(/(<c:spPr><a:solidFill><a:srgbClr val="FFFFFF">)<a:alpha val="0"\/>/g,'$1'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
});
test('a present roundedCorners element without val requires an explicitly invisible area',async()=>{
 const parts=await fixture();change(parts,chart,x=>{x=x.replace('<c:roundedCorners val="0"/>','<c:roundedCorners/>');const start=x.lastIndexOf('<c:spPr>'),end=x.indexOf('</c:spPr>',start)+'</c:spPr>'.length;assert.ok(start>0&&end>start);return x.slice(0,start)+x.slice(end);});
 const result=direct(parts,true);assert.equal(result.content,null);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
});
test('rounded chart area with conflicting fill declarations cannot stay editable',async()=>{
 const parts=await fixture();change(parts,chart,x=>{x=x.replace('<c:roundedCorners val="0"/>','<c:roundedCorners val="1"/>');const start=x.lastIndexOf('<c:spPr>');assert.ok(start>0);return x.slice(0,start)+x.slice(start).replace('<c:spPr>','<c:spPr><a:noFill/>');});
 const result=direct(parts,true);assert.equal(result.content,null);assert.notEqual(result.imageFallbackEligible,true);assert.ok(result.diagnostics.some(d=>d.code==='INPUT_INVALID'));
});
for(const [name,modify] of [
 ['declared count mismatch',x=>x.replace('<c:ptCount val="2"/>','<c:ptCount val="3"/>')],
 ['duplicate index',x=>x.replace('<c:pt idx="1"><c:v>Beta</c:v></c:pt>','<c:pt idx="0"><c:v>Beta</c:v></c:pt>')],
 ['missing index',x=>x.replace('<c:pt idx="1"><c:v>Beta</c:v></c:pt>','<c:pt idx="2"><c:v>Beta</c:v></c:pt>')],
 ['non-finite value',x=>x.replace('<c:v>-1.5</c:v>','<c:v>NaN</c:v>')],
 ['nested point value',x=>x.replace('<c:v>Beta</c:v>','<c:v>Beta<c:v>hidden</c:v></c:v>')],
 ['nested point count',x=>x.replace('<c:ptCount val="2"/>','<c:ptCount val="2"><c:pt idx="0"/></c:ptCount>')],
 ['oversized point label',x=>x.replace('<c:v>Beta</c:v>',`<c:v>${'x'.repeat(100001)}</c:v>`)],
])test(`malformed literal ${name} cannot reach image fallback`,async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>modify(x).replace('<c:chart>','<c:unsupportedFeature/><c:chart>'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.notEqual(result.imageFallbackEligible,true);assert.ok(result.diagnostics.some(d=>['CHART_DATA_MISMATCH','INPUT_INVALID','LIMIT_EXCEEDED'].includes(d.code)),JSON.stringify(result.diagnostics));
});
test('validated unsupported literal chart can use image fallback without a workbook',async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>x.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
 const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
 const presentation=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>charts.map(item=>({...item,bytes:png}))});
 assert.equal(presentation.status,'parsed',JSON.stringify(presentation.diagnostics));assert.equal(presentation.model.slides[0].nodes.find(n=>n.id==='literal-chart')?.kind,'image');
});
test('image fallback can render original literal decimals that cannot be stored losslessly',async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>x.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>').replace('<c:v>-1.5</c:v>','<c:v>-1.5000000000000001</c:v>'));
 const bytes=zipSync(parts);let received;
 const result=await readPptx(bytes,{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(source,charts)=>{received=source;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.equal(result.model.slides[0].nodes.find(n=>n.id==='literal-chart')?.kind,'image');assert.ok(Buffer.from(received).equals(Buffer.from(bytes)));
});
for(const mode of ['literal','referenced']){
 test(`${mode} chart fallback accepts two million chart value characters across series`,async()=>{
  const parts=await fixture();if(mode==='literal')literal(parts);assert.equal(manyNumericValues(parts,10),2000000);
  const result=direct(parts,true);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
 });
 test(`${mode} chart fallback blocks more than two million chart value characters`,async()=>{
  const parts=await fixture();if(mode==='literal')literal(parts);assert.equal(manyNumericValues(parts,10,1),2000001);
  const result=direct(parts,true);assert.notEqual(result.imageFallbackEligible,true);assert.ok(result.diagnostics.some(d=>d.code==='LIMIT_EXCEEDED'),JSON.stringify(result.diagnostics));
 });
}
for(const mode of ['literal','referenced'])for(const rendering of ['style','editable']){
 test(`${mode} ${rendering} chart accepts exactly two million chart value characters`,async()=>{
  const parts=await fixture();if(mode==='literal')literal(parts);assert.equal(manyNumericValues(parts,10,0,rendering),2000000);
  const result=direct(parts,true);if(rendering==='style')assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));else assert.ok(result.content,JSON.stringify(result.diagnostics));
 });
 test(`${mode} ${rendering} chart blocks excess chart values before Office`,async()=>{
  const parts=await fixture();if(mode==='literal')literal(parts);assert.equal(manyNumericValues(parts,10,1,rendering),2000001);let calls=0;
  const result=await readPptx(zipSync(parts,{level:0}),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>{calls++;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
  assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>d.code==='LIMIT_EXCEEDED'),JSON.stringify(result.diagnostics));
 });
}
for(const [kind,before,after] of [
 ['numeric','<c:v>20</c:v>','<c:v>2<c:v>0</c:v></c:v>'],
 ['string','<c:v>First</c:v>','<c:v>Fir<c:v>st</c:v></c:v>'],
])for(const rendering of ['unsupported','style','editable']){
 test(`nested ${kind} reference cache cannot reach ${rendering} output or Office`,async()=>{
  const parts=await fixture();change(parts,chart,x=>{
   const data=x.replace(before,after);assert.notEqual(data,x);
   return rendering==='unsupported'?data.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>'):rendering==='style'?data.replace('<c:chart>','<c:style val="9"/><c:chart>'):data;
  });let calls=0;
  const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>{calls++;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
  assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>d.code==='CHART_DATA_MISMATCH'),JSON.stringify(result.diagnostics));
 });
}
for(const [kind,before,after] of [
 ['formula','<c:f>Sheet1!$B$2:$B$3</c:f>','<c:f>Sheet1!$B$2<c:evil/>:$B$3</c:f>'],
 ['point count','<c:ptCount val="2"/>','<c:ptCount val="2"><c:evil/></c:ptCount>'],
 ['numeric format','<c:formatCode>General</c:formatCode>','<c:formatCode>Gen<c:evil/>eral</c:formatCode>'],
 ['series index','<c:idx val="0"/>','<c:idx val="0"><c:evil/></c:idx>'],
 ['gap width','<c:gapWidth val="33"/>','<c:gapWidth val="33"><c:evil/></c:gapWidth>'],
 ['date flag','<c:date1904 val="0"/>','<c:date1904 val="0"><c:evil/></c:date1904>'],
 ['workbook update flag','<c:autoUpdate val="0"/>','<c:autoUpdate val="0"><c:evil/></c:autoUpdate>'],
])for(const rendering of ['unsupported','style','editable']){
 test(`nested ${kind} cannot reach ${rendering} output or Office`,async()=>{
  const parts=await fixture();change(parts,chart,x=>{
   const data=x.replace(before,after);assert.notEqual(data,x,kind);
   return rendering==='unsupported'?data.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>'):rendering==='style'?data.replace('<c:chart>','<c:style val="9"/><c:chart>'):data;
  });let calls=0;
  const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>{calls++;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
  assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>['INPUT_INVALID','CHART_DATA_MISMATCH'].includes(d.code)),JSON.stringify(result.diagnostics));
 });
}
for(const [kind,extension] of [
 ['external formula','<c:extLst><c:ext uri="{02D57815-91ED-43CB-92C2-25804820EDAC}"><c15:datalabelsRange><c15:f>[external.xlsx]Sheet1!$A$1</c15:f></c15:datalabelsRange></c:ext></c:extLst>'],
 ['external square reference','<c:extLst><c:ext uri="{02D57815-91ED-43CB-92C2-25804820EDAC}"><c15:datalabelsRange><c15:sqref>[external.xlsx]Sheet1!$A$1</c15:sqref></c15:datalabelsRange></c:ext></c:extLst>'],
 ['unverified extension','<c:extLst><c:ext uri="{00000000-0000-0000-0000-000000000000}"><c15:opaqueData/></c:ext></c:extLst>'],
 ['unwrapped extension formula','<c15:f>[external.xlsx]Sheet1!$A$1</c15:f>'],
])for(const rendering of ['unsupported','style','editable']){
 test(`${kind} cannot reach ${rendering} output or Office`,async()=>{
  const parts=await fixture();change(parts,chart,x=>{
   let data=x.replace('<c:chartSpace ','<c:chartSpace xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ').replace('</c:chartSpace>',extension+'</c:chartSpace>');
   return rendering==='unsupported'?data.replace('<c:barDir val="col"/>','<c:barDir val="bar"/>'):rendering==='style'?data.replace('<c:chart>','<c:style val="9"/><c:chart>'):data;
  });let calls=0;
  const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>{calls++;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
  assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'),JSON.stringify(result.diagnostics));
 });
}
test('validated uniqueId extension remains eligible for image fallback',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:chartSpace ','<c:chartSpace xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" ').replace('<c:barDir val="col"/>','<c:barDir val="bar"/>').replace('</c:chartSpace>','<c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}"><c16:uniqueId val="{00000000-0000-0000-0000-000000000000}"/></c:ext></c:extLst></c:chartSpace>'));
 const result=direct(parts,true);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
});
test('validated showLeaderLines extension remains eligible for image fallback',async()=>{
 const parts=await fixture();change(parts,chart,x=>x.replace('<c:chartSpace ','<c:chartSpace xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ').replace('<c:barDir val="col"/>','<c:barDir val="bar"/>').replace('</c:chartSpace>','<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:showLeaderLines val="0"/></c:ext></c:extLst></c:chartSpace>'));
 const result=direct(parts,true);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
});
const inverseFill='<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}"><c14:invertSolidFillFmt><c14:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>';
function addInverseFill(parts,{removeFlag=true,payload=inverseFill}={}){
 change(parts,chart,x=>{
  let data=x.replace('<c:chartSpace ','<c:chartSpace xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ');
  if(removeFlag)data=data.replace('<c:invertIfNegative val="0"/>','');
  return data.replace('</c:ser>',payload+'</c:ser>');
 });
}
test('validated inverse solid color is preserved as an image rather than lost in editable output',async()=>{
 const parts=await fixture();addInverseFill(parts);const result=direct(parts,true);
 assert.equal(result.content,null);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
 let calls=0;const presentation=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>{calls++;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
 assert.equal(presentation.status,'parsed',JSON.stringify(presentation.diagnostics));assert.equal(calls,1);assert.equal(presentation.model.slides[0].nodes.find(n=>n.id==='literal-chart')?.kind,'image');
});
test('PowerPoint renders a validated inverse solid color extension',{skip:process.platform!=='win32'||process.env.PPT_AGAIN_OFFICE_TEST!=='1'},async()=>{
 const parts=await fixture();addInverseFill(parts);const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:renderPowerPointChartImages});
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));const node=result.model.slides[0].nodes.find(n=>n.id==='literal-chart');assert.equal(node?.kind,'image');assert.ok(result.model.assets.find(a=>a.id===node.content.assetId)?.bytes.length>1000);
});
test('PowerPoint renders inverse color alongside a true negative flag',{skip:process.platform!=='win32'||process.env.PPT_AGAIN_OFFICE_TEST!=='1'},async()=>{
 const parts=literal(await fixture());addInverseFill(parts,{removeFlag:false});change(parts,chart,x=>x.replace('<c:invertIfNegative val="0"/>','<c:invertIfNegative val="1"/>'));
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:renderPowerPointChartImages});
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));const node=result.model.slides[0].nodes.find(n=>n.id==='literal-chart');assert.equal(node?.kind,'image');
 assert.ok(result.model.assets.find(a=>a.id===node.content.assetId)?.bytes.length>1000);assert.equal(node.content.preservedNative?.kind,'chart');assert.doesNotThrow(()=>validatePreservedChart(node.content.preservedNative.payload));assert.ok(result.diagnostics.some(d=>d.reasonKey==='PPTX_CHART_NATIVE_PRESERVED'&&d.severity==='warning'));
});
for(const flag of ['<c:invertIfNegative val="0"/>','<c:invertIfNegative val="1"/>','<c:invertIfNegative val="false"/>','<c:invertIfNegative val="true"/>','<c:invertIfNegative/>']){
 test(`inverse solid color with ${flag} preserves the editable chart`,async()=>{
  const parts=await fixture();addInverseFill(parts,{removeFlag:false});if(flag!=='<c:invertIfNegative val="0"/>')change(parts,chart,x=>x.replace('<c:invertIfNegative val="0"/>',flag));
  const result=direct(parts,true);assert.equal(result.content,null);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
  let calls=0;const presentation=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,charts)=>{calls++;return charts.map(item=>({...item,bytes:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64')}));}});
  assert.equal(presentation.status,'parsed',JSON.stringify(presentation.diagnostics));assert.equal(calls,1);const node=presentation.model.slides[0].nodes.find(n=>n.id==='literal-chart');assert.equal(node?.kind,'image');
  assert.equal(node.content.preservedNative?.kind,'chart');assert.doesNotThrow(()=>validatePreservedChart(node.content.preservedNative.payload));
  assert.ok(presentation.diagnostics.some(d=>d.reasonKey==='PPTX_CHART_NATIVE_PRESERVED'&&d.severity==='warning'),JSON.stringify(presentation.diagnostics));
 });
}
for(const [name,flag] of [
 ['invalid flag value','<c:invertIfNegative val="maybe"/>'],
 ['extra flag attribute','<c:invertIfNegative val="1" target="https://example.invalid"/>'],
 ['duplicate flag','<c:invertIfNegative val="1"/><c:invertIfNegative val="0"/>'],
 ['nested flag element','<c:invertIfNegative val="1"><c15:f>[external.xlsx]Sheet1!$A$1</c15:f></c:invertIfNegative>'],
 ['flag text','<c:invertIfNegative val="1">unexpected</c:invertIfNegative>'],
])test(`inverse solid color with ${name} cannot reach Office`,async()=>{
 const parts=await fixture();addInverseFill(parts,{removeFlag:false});change(parts,chart,x=>x.replace('<c:invertIfNegative val="0"/>',flag));let calls=0;
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed');assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>['UNSUPPORTED_OBJECT','INPUT_INVALID'].includes(d.code)),JSON.stringify(result.diagnostics));
});
test('inverse color with an unvalidated extension-list attribute cannot reach Office',async()=>{
 const parts=await fixture();addInverseFill(parts,{removeFlag:false});change(parts,chart,x=>x.replace(inverseFill,inverseFill.replace('<c:extLst>','<c:extLst target="https://example.invalid">')));let calls=0;
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('inverse color cannot mask a later unknown extension',async()=>{
 const parts=await fixture();addInverseFill(parts,{removeFlag:false});change(parts,chart,x=>x.replace('</c:chartSpace>','<c:extLst><c:ext uri="{00000000-0000-0000-0000-000000000000}"><c15:opaqueData/></c:ext></c:extLst></c:chartSpace>'));let calls=0;
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('inverse color with literal data and a true flag uses warned image fallback',async()=>{
 const parts=literal(await fixture());addInverseFill(parts,{removeFlag:false});change(parts,chart,x=>x.replace('<c:invertIfNegative val="0"/>','<c:invertIfNegative val="1"/>'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
});
for(const [name,alter] of [
 ['duplicate inverse extension',x=>x.replace(inverseFill,inverseFill.replace('</c:extLst>',inverseFill.slice('<c:extLst>'.length,-'</c:extLst>'.length)+'</c:extLst>'))],
 ['invalid parent structure',x=>x.replace('<c:barChart>','<c:unknown><c:barChart>').replace('</c:barChart>','</c:barChart></c:unknown>')],
 ['unvalidated primary fill attribute',x=>x.replace('<a:srgbClr val="1976D2"/>','<a:srgbClr val="1976D2" target="https://example.invalid"/>')],
 ['unvalidated primary fill child',x=>x.replace('<a:srgbClr val="1976D2"/>','<a:srgbClr val="1976D2"><a:hlinkClick r:id="rId9"/></a:srgbClr>')],
 ['unvalidated primary shape child',x=>x.replace('<c:spPr><a:solidFill>','<c:spPr><a:extra/><a:solidFill>')],
 ['external formula',x=>x.replace('Sheet1!$B$2:$B$3','[external.xlsx]Sheet1!$B$2:$B$3')],
 ['mismatched cached value',x=>x.replace('<c:v>-1.5</c:v>','<c:v>-2</c:v>')],
])test(`inverse color with ${name} cannot reach Office`,async()=>{
 const parts=await fixture();addInverseFill(parts,{removeFlag:false});change(parts,chart,alter);let calls=0;
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));assert.equal(calls,0);
});
test('inverse color with an external workbook relationship cannot reach Office',async()=>{
 const parts=await fixture();addInverseFill(parts,{removeFlag:false});change(parts,rels,x=>x.replace('Target="','TargetMode="External" Target="'));let calls=0;
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));assert.equal(calls,0);
});
for(const [name,options] of [
 ['wrong color type',{payload:inverseFill.replace('<a:srgbClr val="112233"/>','<a:schemeClr val="accent1"/>')}],
 ['extra external formula',{payload:inverseFill.replace('</c14:invertSolidFillFmt>','<c15:f>[external.xlsx]Sheet1!$A$1</c15:f></c14:invertSolidFillFmt>')}],
 ['invalid RGB',{payload:inverseFill.replace('val="112233"','val="bad"')}],
 ['unvalidated color attribute',{payload:inverseFill.replace('val="112233"','val="112233" target="https://example.invalid"')}],
])test(`inverse solid color rejects ${name} before Office`,async()=>{
 const parts=await fixture();addInverseFill(parts,options);let calls=0;
 const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed');assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'),JSON.stringify(result.diagnostics));
});
for(const payload of ['<c15:showLeaderLines val="0" target="https://example.invalid"/>','<c15:showLeaderLines val="0"><c15:f>[external.xlsx]Sheet1!$A$1</c15:f></c15:showLeaderLines>']){
 test('showLeaderLines extension with unvalidated payload cannot reach Office',async()=>{
  const parts=await fixture();change(parts,chart,x=>x.replace('<c:chartSpace ','<c:chartSpace xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ').replace('<c:barDir val="col"/>','<c:barDir val="bar"/>').replace('</c:chartSpace>',`<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}">${payload}</c:ext></c:extLst></c:chartSpace>`));
  const result=direct(parts,true);assert.notEqual(result.imageFallbackEligible,true);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
 });
}
test('literal chart fallback blocks 2.2 million numeric and string characters before Office',async()=>{
 const parts=literal(await fixture());assert.equal(manyNumericValues(parts,11),2200000);let calls=0;
 const result=await readPptx(zipSync(parts,{level:0}),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async()=>{calls++;return [];}});
 assert.equal(result.status,'failed');assert.equal(calls,0);assert.ok(result.diagnostics.some(d=>d.code==='LIMIT_EXCEEDED'),JSON.stringify(result.diagnostics));
});
test('a relationship without externalData cannot attach an unverified workbook',async()=>{
 const parts=literal(await fixture());parts[rels]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/other.xlsx"/></Relationships>');
 const result=direct(parts,true);assert.equal(result.content,null);assert.notEqual(result.imageFallbackEligible,true);
});
test('a formula without external data cannot become an editable or fallback chart',async()=>{
 const parts=literal(await fixture());change(parts,chart,x=>x.replace(/<c:numLit>[\s\S]*?<\/c:numLit>/,'<c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>-1.5</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numCache></c:numRef>'));
 const result=direct(parts,true);assert.equal(result.content,null);assert.notEqual(result.imageFallbackEligible,true);
});
test('PowerPoint renders supported 1904 and transparent rounded charts unchanged',{skip:process.platform!=='win32'||process.env.PPT_AGAIN_OFFICE_TEST!=='1'},async()=>{
 const parts=await fixture(),slide=strFromU8(parts['ppt/slides/slide1.xml']),shapeId=Number(/<p:cNvPr id="(\d+)" name="literal-chart"/.exec(slide)?.[1]);assert.ok(shapeId);
 const variants=[parts,{...parts},{...parts}];change(variants[1],chart,x=>x.replace('<c:date1904 val="0"/>','<c:date1904 val="1"/>'));change(variants[2],chart,x=>x.replace('<c:roundedCorners val="0"/>','<c:roundedCorners val="1"/>'));
 const images=[];for(const item of variants){const [image]=await renderPowerPointChartImages(zipSync(item),[{slideNumber:1,shapeId}]);assert.ok(image.bytes?.length>1000,JSON.stringify(image));images.push(`data:image/png;base64,${Buffer.from(image.bytes).toString('base64')}`);}
 const browser=await chromium.launch({channel:'msedge',headless:true});try{
  const page=await browser.newPage();const differences=await page.evaluate(async sources=>{
   const pixels=await Promise.all(sources.map(async source=>{const image=new Image();image.src=source;await image.decode();const canvas=document.createElement('canvas');canvas.width=image.width;canvas.height=image.height;const ctx=canvas.getContext('2d');ctx.drawImage(image,0,0);return {width:image.width,height:image.height,data:ctx.getImageData(0,0,image.width,image.height).data};}));
   return pixels.slice(1).map(item=>{if(item.width!==pixels[0].width||item.height!==pixels[0].height)return -1;let changed=0;for(let i=0;i<item.data.length;i+=4)if(item.data[i]!==pixels[0].data[i]||item.data[i+1]!==pixels[0].data[i+1]||item.data[i+2]!==pixels[0].data[i+2]||item.data[i+3]!==pixels[0].data[i+3])changed++;return changed;});
  },images);assert.deepEqual(differences,[0,0]);
 }finally{await browser.close();}
});
