import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';

async function fixture({rot=0,edit=null}={}){
 const p=new PptxGenJS(),s=p.addSlide();s.background={color:'FFFFFF'};
 s.addShape(p.ShapeType.line,{x:1,y:1,w:0,h:2,line:{color:'FF0000',width:3,beginArrowType:'arrow',endArrowType:'arrow'},objectName:'arrow'});
 const parts=unzipSync(new Uint8Array(await p.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';let xml=strFromU8(parts[key]);
 if(rot){const changed=xml.replace('<p:spPr><a:xfrm>','<p:spPr><a:xfrm rot="'+rot+'">');assert.notEqual(changed,xml);xml=changed;}
 if(edit){const changed=edit(xml);assert.notEqual(changed,xml);xml=changed;}
 parts[key]=strToU8(xml);return zipSync(parts);
}

test('open double-arrow ends and quarter-turn coordinates remain editable line properties',async()=>{
 for(const [rot,expected] of [[0,{start:{x:96,y:96},end:{x:96,y:288}}],[5400000,{start:{x:192,y:192},end:{x:0,y:192}}],[-5400000,{start:{x:0,y:192},end:{x:192,y:192}}]]){
  const parsed=await readPptx(await fixture({rot}));assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const node=parsed.model.slides[0].nodes.find(n=>n.id==='arrow');assert.equal(node.kind,'line');
  assert.equal(node.style.beginArrowType,'arrow');assert.equal(node.style.endArrowType,'arrow');assert.deepEqual(node.style.endpoints,expected);
 }
});

test('unsupported arrow widths, caps and rotations are not silently approximated',async()=>{
 for(const options of [
  {rot:1200000},
  {edit:x=>x.replace('<a:headEnd type="arrow"/>','<a:headEnd type="arrow" w="lg"/>')},
  {edit:x=>x.replace('<a:ln w="38100"','<a:ln cap="rnd" w="38100"')},
  {edit:x=>x.replace('<a:srgbClr val="FF0000"/>','<a:srgbClr val="FF0000"/><a:srgbClr val="00FF00"/>')},
 ]){
  const bytes=await fixture(options);assert.equal((await readPptx(bytes)).status,'failed');
  const result=await readPptx(bytes,{allowPartial:true});assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'),JSON.stringify(result.diagnostics));
 }
});

test('double-ended arrows remain native and current HTML edits are honored',async()=>{
 const parsed=await readPptx(await fixture({rot:5400000})),html=exportHtml(parsed.model).html;assert.match(html,/marker-start/);assert.match(html,/marker-end/);
 const runtime=await createBrowserRuntime({capture:false});try{
  const convert=async source=>exportPptx(await measureInput(await readInput({html:source}),runtime));
  const output=await convert(html);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));assert.equal(output.objectMap.find(o=>o.sourceNodeId==='arrow').support,'native-shape');
  const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);assert.match(xml,/<a:headEnd type="arrow"/);assert.match(xml,/<a:tailEnd type="arrow"/);
  const again=await readPptx(output.pptxBytes);assert.equal(again.status,'parsed',JSON.stringify(again.diagnostics));const line=again.model.slides[0].nodes.find(n=>n.id==='arrow');assert.deepEqual(line.style.endpoints,{start:{x:192,y:192},end:{x:0,y:192}});
  const edited=html.replace('stroke:#ff0000','stroke:#00aa00').replace(/ marker-start="[^"]+"/,'');assert.notEqual(edited,html);
  const editedOutput=await convert(edited);assert.equal(editedOutput.status,'generated',JSON.stringify(editedOutput.diagnostics));
  const editedXml=strFromU8(unzipSync(editedOutput.pptxBytes)['ppt/slides/slide1.xml']);assert.match(editedXml,/<a:srgbClr val="00AA00"/);assert.doesNotMatch(editedXml,/<a:headEnd type="arrow"/);assert.match(editedXml,/<a:tailEnd type="arrow"/);
  const bad=html.replace('L 5 0','L 5.5 0');assert.notEqual(bad,html);const rejected=await convert(bad);assert.equal(rejected.status,'failed');assert.ok(rejected.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'));
 }finally{await runtime.close();}
});
