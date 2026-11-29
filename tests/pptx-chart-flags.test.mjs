import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readChartPackage} from '../src/html-to-pptx/read-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {validatePreservedChart} from '../src/html-to-pptx/preserved-chart.mjs';
import {createPackageBudget} from '../src/html-to-pptx/package-budget.mjs';

const chartPart=parts=>Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));
const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
const inverse='<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}"><c14:invertSolidFillFmt><c14:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>';
const leader=flag=>`<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:showLeaderLines${flag}/></c:ext></c:extLst>`;
let pies,bars;
async function fixture(type){
 const make=async()=>{
  const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();
  const series=[{name:'First',values:[10,20],color:'#1976d2'}];if(type==='bar')series.push({name:'Second',values:[30,40],color:'#388e3c'});
  addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:700,h:360},style:{fontFamily:'Arial',fontSize:16},content:{type,categories:['A','B'],series,title:'Example',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  return unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
 };
 if(type==='pie')pies??=make();else bars??=make();return {...await (type==='pie'?pies:bars)};
}
function change(parts,fn){const chart=chartPart(parts);assert.ok(chart);const before=strFromU8(parts[chart]),after=fn(before);assert.notEqual(after,before);parts[chart]=strToU8(after);}
function direct(parts,allowImageFallback=true){const chart=chartPart(parts);return readChartPackage(parts,chart,{budget:createPackageBudget(),allowImageFallback,contentTypeFor:p=>p===chart?'application/vnd.openxmlformats-officedocument.drawingml.chart+xml':p.endsWith('.xlsx')?'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':null});}
function addLeader(parts,flag){change(parts,x=>x.replace('<c:chartSpace ','<c:chartSpace xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ').replace('</c:dLbls>',leader(flag)+'</c:dLbls>'));}
function addSecondFlag(parts,flag){
 change(parts,x=>{let count=0;const result=x.replace('<c:chartSpace ','<c:chartSpace xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" ')
  .replace(/<c:ser>[\s\S]*?<\/c:ser>/g,series=>{count++;return count===1?series.replace('</c:ser>',inverse+'</c:ser>'):series.replace('<c:invertIfNegative val="0"/>',flag);});assert.equal(count,2);return result;});
}
function literalizeBars(parts){
 change(parts,x=>{let seriesIndex=0;return x.replace(/<c:ser>[\s\S]*?<\/c:ser>/g,series=>{
  const i=seriesIndex++;return series
   .replace(/<c:tx>\s*<c:strRef>[\s\S]*?<\/c:strRef>\s*<\/c:tx>/,`<c:tx><c:v>Series ${i}</c:v></c:tx>`)
   .replace(/<c:multiLvlStrRef>[\s\S]*?<\/c:multiLvlStrRef>/,'<c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit>')
   .replace(/<c:numRef>[\s\S]*?<\/c:numRef>/,`<c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>${10+i}</c:v></c:pt><c:pt idx="1"><c:v>${20+i}</c:v></c:pt></c:numLit>`);
 }).replace(/<c:externalData\b[\s\S]*?<\/c:externalData>/,'');});
 delete parts[chartPart(parts).replace('ppt/charts/','ppt/charts/_rels/')+'.rels'];for(const key of Object.keys(parts))if(key.endsWith('.xlsx'))delete parts[key];
}
async function readWithRenderer(parts){let calls=0;const result=await readPptx(zipSync(parts),{allowPartial:true,fontPolicy:'pretendard'},{renderChartImages:async(_bytes,items)=>{calls++;return items.map(item=>({...item,bytes:png}));}});return {result,calls};}

for(const flag of [' val="1"',' val="true"',''])test(`visible leader-line extension ${flag||'(default true)'} preserves the editable chart`,async()=>{
 const parts=await fixture('pie');addLeader(parts,flag);const value=direct(parts);
 assert.equal(value.content,null);assert.equal(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));
 const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.equal(calls,1);
 const node=result.model.slides[0].nodes.find(node=>node.id==='chart');assert.equal(node?.kind,'image');assert.equal(node.content.preservedNative?.kind,'chart');assert.doesNotThrow(()=>validatePreservedChart(node.content.preservedNative.payload));
 assert.ok(result.diagnostics.some(item=>item.reasonKey==='PPTX_CHART_NATIVE_PRESERVED'&&item.severity==='warning'));
});
for(const flag of [' val="0"',' val="false"'])test(`disabled leader-line extension ${flag} stays editable`,async()=>{
 const parts=await fixture('pie');addLeader(parts,flag);const value=direct(parts);
 assert.ok(value.content,JSON.stringify(value.diagnostics));assert.equal(value.content.type,'pie');assert.equal(value.diagnostics.length,0);
});
for(const [name,flag] of [
 ['invalid value','<c:invertIfNegative val="maybe"/>'],
 ['unvalidated attribute','<c:invertIfNegative val="0" target="https://example.invalid"/>'],
 ['duplicate flag','<c:invertIfNegative val="0"/><c:invertIfNegative val="1"/>'],
 ['nested element','<c:invertIfNegative val="0"><c:f>[external.xlsx]Sheet1!$A$1</c:f></c:invertIfNegative>'],
 ['unexpected text','<c:invertIfNegative val="0">unexpected</c:invertIfNegative>'],
])test(`first-series inverse fill cannot hide a second-series ${name}`,async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,flag);const value=direct(parts);
 assert.notEqual(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));
 const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('first-series inverse fill permits a valid second-series flag with a warning',async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="1"/>');const value=direct(parts);
 assert.equal(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.equal(calls,1);const node=result.model.slides[0].nodes.find(item=>item.id==='chart');
 assert.equal(node?.content.preservedNative?.kind,'chart');assert.doesNotThrow(()=>validatePreservedChart(node.content.preservedNative.payload));assert.ok(result.diagnostics.some(d=>d.reasonKey==='PPTX_CHART_NATIVE_PRESERVED'));
});
for(const length of [100000,100001])test(`inverse fallback enforces the ${length}-character title boundary`,async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>x.replace('<a:t>Example</a:t>',`<a:t>${'x'.repeat(length)}</a:t>`));
 const value=direct(parts);if(length===100000)assert.equal(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));else{assert.notEqual(value.imageFallbackEligible,true);assert.ok(value.diagnostics.some(d=>d.code==='LIMIT_EXCEEDED'),JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);}
});
test('splitting an oversized chart title across runs cannot bypass the limit',async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>x.replace('<a:t>Example</a:t>',`<a:t>${'x'.repeat(50000)}</a:t></a:r><a:r><a:t>${'x'.repeat(50001)}</a:t>`));
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true);assert.ok(value.diagnostics.some(d=>d.code==='LIMIT_EXCEEDED'),JSON.stringify(value.diagnostics));
});
for(const extra of [0,1])test(`inverse fallback enforces the drawing text budget ${extra?'above':'at'} two million`,async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>{
  const existing=[...x.matchAll(/<a:t>([^<]*)<\/a:t>/g)].reduce((sum,m)=>sum+m[1].length,0);let remaining=2000000-existing+extra,index=0,labels='';
  while(remaining){const size=Math.min(100000,remaining);labels+=`<c:dLbl><c:idx val="${index++}"/><c:tx><c:rich><a:p><a:r><a:t>${'x'.repeat(size)}</a:t></a:r></a:p></c:rich></c:tx></c:dLbl>`;remaining-=size;}
  return x.replace('<c:dLbls>','<c:dLbls>'+labels);
 });
 const value=direct(parts);if(extra===0)assert.equal(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));else{assert.notEqual(value.imageFallbackEligible,true);assert.ok(value.diagnostics.some(d=>d.code==='LIMIT_EXCEEDED'),JSON.stringify(value.diagnostics));}
});
test('drawing text with a nested element cannot reach Office',async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>x.replace('<a:t>Example</a:t>','<a:t>Example<a:hlinkClick r:id="rId9"/></a:t>'));
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true);const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('inverse fallback cannot hide mismatched category and value counts',async()=>{
 const parts=await fixture('bar');literalizeBars(parts);addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>x.replace('<c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt>','<c:ptCount val="1"/><c:pt idx="0"><c:v>10</c:v></c:pt>'));
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true);assert.ok(value.diagnostics.some(d=>d.code==='CHART_DATA_MISMATCH'),JSON.stringify(value.diagnostics));
 const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('inverse fallback cannot hide duplicated literal data sources',async()=>{
 const parts=await fixture('bar');literalizeBars(parts);addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>x.replace('</c:numLit>','</c:numLit><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>10</c:v></c:pt></c:numLit>'));
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true);const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
for(const [name,alter] of [
 ['invalid series index',x=>x.replace('<c:idx val="0"/>','<c:idx val="invalid"/>')],
 ['duplicate series order',x=>x.replace('<c:order val="1"/>','<c:order val="0"/>')],
 ['missing series values',x=>x.replace(/<c:val>[\s\S]*?<\/c:val>/,'')],
 ['nonfinite axis minimum',x=>x.replace(/<c:min val="[^"]+"\/>/,'<c:min val="NaN"/>')],
 ['unknown crossing axis',x=>x.replace(/<c:crossAx val="[^"]+"\/>/,'<c:crossAx val="4294967295"/>')],
])test(`inverse fallback cannot hide ${name}`,async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,alter);
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('valid signed Office axis IDs are accepted for image fallback',async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>{
  const ids=[...new Set([...x.matchAll(/<c:axId val="(\d+)"\/>/g)].map(m=>m[1]))];assert.ok(ids.length>=2);
  return x.replace(/<c:(axId|crossAx) val="(\d+)"\/>/g,(match,name,value)=>value===ids[0]?`<c:${name} val="-123456789"/>`:value===ids[1]?`<c:${name} val="-987654321"/>`:match);
 });
 const value=direct(parts);assert.equal(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.equal(calls,1);
});
test('signed axis ID outside the 32-bit range cannot reach Office',async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>x.replace(/<c:crossAx val="[^"]+"\/>/,'<c:crossAx val="-2147483649"/>'));
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true);const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
for(const [name,alter] of [
 ['missing axis declarations',x=>x.replace(/<c:(catAx|valAx)>[\s\S]*?<\/c:\1>/g,'').replace(/(<c:barChart>[\s\S]*?)(<\/c:barChart>)/,(_m,body,end)=>body.replace(/<c:axId val="[^"]+"\/>/g,'')+'<c:axId val="123"/>'+end)],
 ['missing chart axis references',x=>x.replace(/(<c:barChart>[\s\S]*?)(<\/c:barChart>)/,(_m,body,end)=>body.replace(/<c:axId val="[^"]+"\/>/g,'')+end)],
 ['axes that cross themselves',x=>x.replace(/<c:(catAx|valAx)>[\s\S]*?<\/c:\1>/g,axis=>{const id=/<c:axId val="([^"]+)"\/>/.exec(axis)?.[1];assert.ok(id);return axis.replace(/<c:crossAx val="[^"]+"\/>/,`<c:crossAx val="${id}"/>`);})],
])test(`inverse fallback cannot hide ${name}`,async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,alter);
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
test('inverse fallback cannot hide a crossing cycle through an unreferenced axis',async()=>{
 const parts=await fixture('bar');addSecondFlag(parts,'<c:invertIfNegative val="0"/>');change(parts,x=>{
  const cat=/<c:catAx>[\s\S]*?<\/c:catAx>/.exec(x)?.[0],id=/<c:axId val="([^"]+)"\/>/.exec(cat??'')?.[1];assert.ok(id);
  const otherId='7777777',other=cat.replace(/<c:axId val="[^"]+"\/>/,`<c:axId val="${otherId}"/>`).replace(/<c:crossAx val="[^"]+"\/>/,`<c:crossAx val="${id}"/>`);
  return x.replace(/<c:valAx>[\s\S]*?<\/c:valAx>/,axis=>axis.replace(/<c:crossAx val="[^"]+"\/>/,`<c:crossAx val="${otherId}"/>`)).replace('</c:plotArea>',other+'</c:plotArea>');
 });
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
for(const [name,alter] of [
 ['an unknown chart type',x=>x.replaceAll('c:barChart','c:unknownChart')],
 ['duplicate plot areas',x=>x.replace(/(<c:plotArea>[\s\S]*?<\/c:plotArea>)/,'$1$1')],
 ['an unexpected series container',x=>x.replace('</c:plotArea>','<c:evil><c:ser><c:idx val="2"/><c:order val="2"/></c:ser></c:evil></c:plotArea>')],
])test(`leader-line fallback cannot hide ${name}`,async()=>{
 const parts=await fixture('bar');addLeader(parts,' val="1"');change(parts,alter);
 const value=direct(parts);assert.notEqual(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});

async function scatterFixture(){
 const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();
 slide.addChart('scatter',[{name:'X',values:[1,2]},{name:'Y',values:[10,20]}],{x:1,y:1,w:8,h:4,objectName:'scatter'});
 return unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
}
test('a valid scatter chart can use image fallback',async()=>{
 const value=direct(await scatterFixture());assert.equal(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));
});
for(const [name,alter] of [
 ['unknown crossing axis',x=>x.replace(/<c:crossAx val="[^"]+"\/>/,'<c:crossAx val="4294967295"/>')],
 ['unknown chart axis',x=>x.replace(/<c:axId val="[^"]+"\/>/,'<c:axId val="4294967295"/>')],
 ['nonfinite axis minimum',x=>x.replace(/<c:scaling>/,'<c:scaling><c:min val="NaN"/>')],
 ['invalid series index',x=>x.replace('<c:idx val="0"/>','<c:idx val="invalid"/>')],
])test(`scatter fallback cannot hide ${name}`,async()=>{
 const parts=await scatterFixture();change(parts,alter);const value=direct(parts);
 assert.notEqual(value.imageFallbackEligible,true,JSON.stringify(value.diagnostics));const {result,calls}=await readWithRenderer(parts);assert.equal(result.status,'failed');assert.equal(calls,0);
});
