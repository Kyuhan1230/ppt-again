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
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';
import {normalizeSlideSizes} from '../src/html-to-pptx/slide-size-policy.mjs';

const chartPng=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
const mathPng=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg==','base64');

let cachedChartFixture;
async function chartFixture(){
 if(cachedChartFixture)return cachedChartFixture;
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 addNativeChart(slide,{id:'fixture-chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/charts/chart1.xml',before=strFromU8(parts[key]);
 const changed=before.replace(/<c:roundedCorners(?:\s+val="[^"]*")?\s*\/>/,'<c:roundedCorners val="1"/><c:style val="9"/>');assert.notEqual(changed,before);parts[key]=strToU8(changed);
 return cachedChartFixture=zipSync(parts);
}

async function equationFixture(){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 slide.addImage({data:'data:image/png;base64,'+mathPng.toString('base64'),x:1,y:2,w:3,h:1});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml',xml=strFromU8(parts[key]);
 const pic=xml.match(/<p:pic>[\s\S]*?<\/p:pic>/)?.[0],xfrm=pic?.match(/<a:xfrm>[\s\S]*?<\/a:xfrm>/)?.[0],rid=pic?.match(/r:embed="([^"]+)"/)?.[1];assert.ok(pic&&xfrm&&rid);
 const props=`<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>`;
 const nv='<p:nvSpPr><p:cNvPr id="2" name="Equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>';
 const alt=`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><mc:Choice Requires="a14"><p:sp>${nv}${props}<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></a14:m></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp>${nv}<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>`;
 parts[key]=strToU8(xml.replace(pic,alt));return zipSync(parts);
}

async function roundtrip(parsed){
 const output=exportHtml(parsed.model);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(await readInput({html:output.html}),runtime),ppt=await exportPptx(measured);
  assert.equal(ppt.status,'generated',JSON.stringify(ppt.diagnostics));return {html:output.html,parts:unzipSync(ppt.pptxBytes)};
 }finally{await runtime.close();}
}

test('a validated chart survives HTML and returns as an editable chart with its data',async()=>{
 const result=await readPptx(await chartFixture(),{allowPartial:true},{renderChartImages:async(_bytes,items)=>items.map(item=>({...item,bytes:chartPng}))});
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 assert.equal(result.model.slides[0].nodes.find(n=>n.id==='fixture-chart')?.content.preservedNative?.kind,'chart');
 const {html,parts}=await roundtrip(result);assert.match(html,/data-pptx-preserved=/);
 assert.match(strFromU8(parts['ppt/slides/slide1.xml']),/<c:chart\b/);
 const chart=Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));assert.ok(chart);assert.match(strFromU8(parts[chart]),/<c:v>10<\/c:v>/);
 assert.ok(Object.keys(parts).some(name=>/^ppt\/embeddings\/.*\.xlsx$/.test(name)));
});

test('a valid workbook larger than 2 MiB of encoded metadata survives HTML re-entry',async()=>{
 const parts=unzipSync(await chartFixture());
 const workbookPath=Object.keys(parts).find(name=>/^ppt\/embeddings\/.*\.xlsx$/.test(name));assert.ok(workbookPath);
 const workbook=unzipSync(parts[workbookPath]);
 const sheet=Object.keys(workbook).find(name=>/^xl\/worksheets\/sheet\d+\.xml$/.test(name));assert.ok(sheet);
 workbook[sheet]=Buffer.concat([Buffer.from(workbook[sheet]),Buffer.alloc(1_600_000,0x20)]);
 parts[workbookPath]=zipSync(workbook,{level:0});
 const parsed=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:async(_bytes,items)=>items.map(item=>({...item,bytes:chartPng}))});
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const saved=exportHtml(parsed.model);assert.equal(saved.status,'generated',JSON.stringify(saved.diagnostics));
 assert.ok(Buffer.byteLength(saved.html)>2*1024*1024);
 const reloaded=await readInput({html:saved.html});
 assert.deepEqual(reloaded.diagnostics.filter(item=>item.severity==='error'),[]);
 assert.equal(reloaded.preservedNative?.filter(item=>item.kind==='chart').length,1);
});

test('a structured equation survives HTML and returns as an editable fraction',async()=>{
 const result=await readPptx(await equationFixture());assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 assert.equal(result.model.slides[0].nodes.find(n=>n.kind==='image')?.content.preservedNative?.kind,'equation');
 const {html,parts}=await roundtrip(result);assert.match(html,/data-pptx-preserved=/);
 const slide=strFromU8(parts['ppt/slides/slide1.xml']);assert.match(slide,/<m:f>/);assert.match(slide,/<m:t>x<\/m:t>/);assert.match(slide,/<m:t>2<\/m:t>/);
});

test('output slide resizing preserves a verified native equation',async()=>{
 const parts=unzipSync(await equationFixture()),slidePath='ppt/slides/slide1.xml',before=strFromU8(parts[slidePath]);
 const withSize=before.replace('<m:r><m:t>x</m:t></m:r>','<m:r><a:rPr sz="2000"/><m:t>x</m:t></m:r>');assert.notEqual(withSize,before);parts[slidePath]=strToU8(withSize);
 const parsed=await readPptx(zipSync(parts)),html=exportHtml(parsed.model).html;
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(await readInput({html}),runtime);
  const normalized=normalizeSlideSizes(measured.model,measured.measurements,{mode:'contain',targetWidthEmu:5*914400,targetHeightEmu:3*914400});
  const output=await exportPptx({...measured,...normalized});
  assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
  const outputXml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
  assert.match(outputXml,/<m:f>/);assert.match(outputXml,/<a:rPr\b[^>]*\bsz="1000"/);
  const withPolicy=await readInput({html,sizePolicy:{mode:'contain',targetWidthEmu:5*914400,targetHeightEmu:3*914400}});
  const measuredWithPolicy=await measureInput(withPolicy,runtime),warning=measuredWithPolicy.diagnostics.find(d=>d.code==='PPTX_EQUATION_SIZE_APPROXIMATED');
  assert.equal(warning?.severity,'warning');assert.match(publicDiagnostic(warning,measuredWithPolicy.model.slides).message,/상속/);
  const changed=structuredClone(measured.model);
  changed.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='equation').boxCssPx.w+=20;
  assert.throws(()=>normalizeSlideSizes(changed,measured.measurements,{mode:'contain',targetWidthEmu:5*914400,targetHeightEmu:3*914400}));
 }finally{await runtime.close();}
});

test('strict conversion does not hide unknown fallback effects or mismatched equation geometry',async()=>{
 for(const alter of [
  xml=>xml.replace('</p:sp></mc:Fallback>','<p:style><a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef></p:style></p:sp></mc:Fallback>'),
  xml=>xml.replace(/(<mc:Fallback>[\s\S]*?<a:off x=")\d+/, '$199999')
 ]){
  const parts=unzipSync(await equationFixture()),key='ppt/slides/slide1.xml',before=strFromU8(parts[key]),after=alter(before);assert.notEqual(after,before);parts[key]=strToU8(after);
  const result=await readPptx(zipSync(parts));assert.equal(result.status,'failed');
 }
});

test('an equation without a usable fallback uses an isolated preview and remains editable',async()=>{
 const parts=unzipSync(await equationFixture()),key='ppt/slides/slide1.xml',before=strFromU8(parts[key]);
 const altered=before.replace(/<mc:Fallback>([\s\S]*?)<a:blipFill>[\s\S]*?<\/a:blipFill>/,'<mc:Fallback>$1<a:noFill/>');assert.notEqual(altered,before);parts[key]=strToU8(altered);
 let count=0;
 const parsed=await readPptx(zipSync(parts),{},{renderEquationImages:async items=>{count=items.length;return items.map(()=>({bytes:mathPng}));}});
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));assert.equal(count,1);assert.ok(!parsed.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'));
 const {parts:output}=await roundtrip(parsed);assert.match(strFromU8(output['ppt/slides/slide1.xml']),/<m:f>/);
});

test('a busy PowerPoint explains why an equation remains a placeholder',async()=>{
 const parts=unzipSync(await equationFixture()),key='ppt/slides/slide1.xml',before=strFromU8(parts[key]);
 const altered=before.replace(/<mc:Fallback>([\s\S]*?)<a:blipFill>[\s\S]*?<\/a:blipFill>/,'<mc:Fallback>$1<a:noFill/>');assert.notEqual(altered,before);parts[key]=strToU8(altered);
 const parsed=await readPptx(zipSync(parts),{allowPartial:true},{renderEquationImages:async()=>{throw Object.assign(new Error('private detail'),{code:'POWERPOINT_BUSY'});}});
 assert.equal(parsed.status,'parsed');const issue=parsed.diagnostics.find(d=>d.code==='PPTX_OBJECT_PLACEHOLDER');assert.equal(issue?.reasonKey,'PPTX_EQUATION_PREVIEW_BUSY');
 const shown=publicDiagnostic(issue);assert.match(shown.reason,/PowerPoint/);assert.doesNotMatch(JSON.stringify(shown),/private detail/);
});

test('changing a preserved preview is detected before export',async()=>{
 const result=await readPptx(await chartFixture(),{allowPartial:true},{renderChartImages:async(_bytes,items)=>items.map(item=>({...item,bytes:chartPng}))});
 const html=exportHtml(result.model).html,edited=html.replace(chartPng.toString('base64'),mathPng.toString('base64'));assert.notEqual(edited,html);
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html:edited}),runtime);
  assert.ok(measured.diagnostics.some(d=>d.code==='PRESERVED_PREVIEW_CHANGED'&&d.severity==='error'));
  assert.equal((await exportPptx(measured)).status,'failed');
  for(const css of ['object-fit:contain','mix-blend-mode:multiply','padding:4px','image-rendering:pixelated']){
   const styled=html.replace('</style>',`img[data-pptx-preserved]{${css}!important}</style>`);
   const altered=await measureInput(await readInput({html:styled}),runtime);
   assert.ok(altered.diagnostics.some(d=>d.code==='PRESERVED_PREVIEW_CHANGED'),css);
  }
 }finally{await runtime.close();}
});
