import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

async function fixture(edit=s=>s){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 slide.addShape(ppt.ShapeType.line,{x:1,y:1,w:3,h:2,flipV:true,line:{color:'13579B',width:1.5,dashType:'dash'},objectName:'dashed'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
 const original=strFromU8(parts[key]);parts[key]=strToU8(edit(original));return zipSync(parts);
}
async function result(html,runtime){return exportPptx(await measureInput(await readInput({html}),runtime));}
const shapeXml=bytes=>strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']);

test('a dashed connector stays an editable line with its color, width and endpoints through HTML and PPTX',async()=>{
 const parsed=await readPptx(await fixture());assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const node=parsed.model.slides[0].nodes.find(n=>n.id==='dashed');assert.equal(node.kind,'line');assert.equal(node.style.dash,true);
 assert.equal(node.style.stroke.toLowerCase(),'#13579b');assert.equal(node.style.strokeWidth,2);
 assert.deepEqual(node.style.endpoints,{start:{x:96,y:288},end:{x:384,y:96}});
 assert.ok(!parsed.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'));
 const html=exportHtml(parsed.model).html;assert.match(html,/stroke-dasharray/);
 const runtime=await createBrowserRuntime({capture:false});try{
  const output=await result(html,runtime);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
  const xml=shapeXml(output.pptxBytes);assert.match(xml,/<a:prstDash val="dash"\/>/);assert.match(xml,/<a:srgbClr val="13579B"/i);
  assert.match(xml,/<a:ln w="19050"/);assert.match(xml,/<a:xfrm flipV="1"/);
  const reread=await readPptx(output.pptxBytes);assert.equal(reread.status,'parsed',JSON.stringify(reread.diagnostics));
  const line=reread.model.slides[0].nodes.find(n=>n.kind==='line');assert.equal(line.style.dash,true);assert.deepEqual(line.style.endpoints,node.style.endpoints);
 }finally{await runtime.close();}
});

test('current HTML color, width, endpoints and solid-versus-dash edits are respected',async()=>{
 const parsed=await readPptx(await fixture()),html=exportHtml(parsed.model).html;
 const changed=html.replace('#13579b','#aabbcc').replace('--pptx-line-width:2px','--pptx-line-width:4px').replace('x2="288"','x2="240"');
 assert.notEqual(changed,html);assert.match(changed,/--pptx-line-width:4px/);assert.match(changed,/x2="240"/);
 const runtime=await createBrowserRuntime({capture:false});try{
  const out=await result(changed,runtime);assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));
  const xml=shapeXml(out.pptxBytes);assert.match(xml,/<a:prstDash val="dash"\/>/);assert.match(xml,/<a:srgbClr val="AABBCC"/i);assert.match(xml,/<a:ln w="38100"/);
  const reread=await readPptx(out.pptxBytes);const line=reread.model.slides[0].nodes.find(n=>n.kind==='line');
  assert.deepEqual(line.style.endpoints,{start:{x:96,y:288},end:{x:336,y:96}});
  const solid=changed.replace(/stroke-dasharray:[^;]+;/,'stroke-dasharray:none;');assert.notEqual(solid,changed);
  const solidOut=await result(solid,runtime);assert.equal(solidOut.status,'generated',JSON.stringify(solidOut.diagnostics));assert.match(shapeXml(solidOut.pptxBytes),/<a:prstDash val="solid"\/>/);
  const unknown=changed.replace(/stroke-dasharray:[^;]+;/,'stroke-dasharray:3px 7px;');
  const bad=await result(unknown,runtime);assert.equal(bad.status,'failed');assert.ok(bad.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
 }finally{await runtime.close();}
});

test('unsupported source dash patterns and non-flat or compound strokes remain placeholders',async()=>{
 for(const mutate of [
  s=>s.replace('val="dash"','val="dashDot"'),
  s=>s.replace('val="dash"','val="dash"/><a:prstDash val="dash"'),
  s=>s.replace('<a:prstDash val="dash"/>','<a:custDash><a:ds d="100000" sp="100000"/></a:custDash>'),
  s=>s.replace('<a:ln w="19050"','<a:ln cap="rnd" w="19050"'),
  s=>s.replace('<a:ln w="19050"','<a:ln cmpd="dbl" w="19050"'),
  s=>s.replace('<a:srgbClr val="13579B"/>','<a:srgbClr val="13579B"/><a:srgbClr val="FF0000"/>'),
 ]){
  const bytes=await fixture(mutate);assert.equal((await readPptx(bytes)).status,'failed');
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
  assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='dashed'),JSON.stringify(partial.diagnostics));
 }
});
