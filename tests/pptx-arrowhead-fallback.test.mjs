import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {zipSync,unzipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';import {measureInput} from '../src/html-to-pptx/measure.mjs';import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';import {exportPptx} from '../src/html-to-pptx/export.mjs';

async function fixture({dash=false,shape='straightConnector1',width=9525}={}){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),file='ppt/slides/slide1.xml',xml=strFromU8(parts[file]);
 const object=`<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="42" name="arrow"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="0"/></a:xfrm><a:prstGeom prst="${shape}"><a:avLst/></a:prstGeom><a:ln w="${width}"><a:solidFill><a:srgbClr val="112233"/></a:solidFill>${dash?'<a:prstDash val="dash"/>':''}<a:tailEnd type="triangle" w="sm" len="sm"/></a:ln></p:spPr></p:cxnSp>`;
 parts[file]=strToU8(xml.replace('</p:spTree>',object+'</p:spTree>'));return zipSync(parts);
}
test('native triangle line ends and the thin line remain editable through HTML and PPT export',async()=>{
 const bytes=await fixture({width:3175}),result=await readPptx(bytes);assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 const line=result.model.slides[0].nodes.find(n=>n.id==='arrow');assert.equal(line?.kind,'line');
 assert.deepEqual(line.style.endpoints,{start:{x:96,y:96},end:{x:288,y:96}});
 assert.equal(line.style.stroke.toLowerCase(),'#112233');assert.ok(Math.abs(line.style.strokeWidth-1/3)<1e-9);
 assert.equal(line.style.endArrowType,'triangle');assert.deepEqual(line.style.triangleEnds,{end:{width:'sm',length:'sm'}});
 assert.ok(!result.model.slides[0].nodes.some(n=>n.id==='arrow::arrow-tail'));
 const html=exportHtml(result.model).html;assert.match(html,/<line\b/);assert.match(html,/marker-end="url\(#ppt-triangle-/);assert.match(html,/orient="auto-start-reverse"/);assert.ok(!result.diagnostics.some(d=>d.reasonKey==='PPTX_ARROWHEAD_OMITTED'));
 assert.ok(result.diagnostics.some(d=>d.code==='PPTX_PREVIEW_LAYOUT_APPROXIMATED'));
 assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'));
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html}),runtime),measuredLine=measured.model.slides[0].nodes.find(n=>n.id==='arrow');
  assert.deepEqual(measuredLine.style.endpoints,line.style.endpoints);assert.deepEqual(measuredLine.style.triangleEnds,line.style.triangleEnds);assert.ok(Math.abs(measuredLine.style.strokeWidth-1/3)<1e-9);
  const out=await exportPptx(measured);assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));
  const xml=strFromU8(unzipSync(out.pptxBytes)['ppt/slides/slide1.xml']);assert.match(xml,/<a:ln w="3175"/);
  assert.match(xml,/<a:tailEnd type="triangle" w="sm" len="sm"\/>/);assert.doesNotMatch(xml,/<p:pic>/);
  const edited=html.replace('stroke-width:1px;shape-rendering:crispEdges','stroke-width:2px;shape-rendering:crispEdges');assert.notEqual(edited,html);
  const editedOut=await exportPptx(await measureInput(await readInput({html:edited}),runtime));assert.equal(editedOut.status,'generated',JSON.stringify(editedOut.diagnostics));
  const editedXml=strFromU8(unzipSync(editedOut.pptxBytes)['ppt/slides/slide1.xml']);assert.match(editedXml,/<a:ln w="19050"/);assert.match(editedXml,/<a:tailEnd type="triangle" w="sm" len="sm"\/>/);
 }finally{await runtime.close();}
});
test('both triangle ends follow a reflected diagonal connector',async()=>{
 const parts=unzipSync(await fixture()),key='ppt/slides/slide1.xml';let xml=strFromU8(parts[key]);
 xml=xml.replace('<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="0"/>','<a:xfrm flipH="1" flipV="1"><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/>').replace('<a:tailEnd','<a:headEnd type="triangle" w="lg" len="lg"/><a:tailEnd');
 parts[key]=strToU8(xml);const parsed=await readPptx(zipSync(parts));assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const nodes=parsed.model.slides[0].nodes,line=nodes.find(n=>n.id==='arrow');
 assert.deepEqual(line.style.endpoints,{start:{x:288,y:192},end:{x:96,y:96}});
 assert.equal(line.style.beginArrowType,'triangle');assert.equal(line.style.endArrowType,'triangle');
 assert.deepEqual(line.style.triangleEnds,{begin:{width:'lg',length:'lg'},end:{width:'sm',length:'sm'}});
 assert.ok(!nodes.some(n=>n.id.startsWith('arrow::arrow-')));
 const html=exportHtml(parsed.model).html;
 assert.match(html,/<marker id="ppt-triangle-[^"]+-begin" markerWidth="6" markerHeight="6" refX="6" refY="0" viewBox="0 -3 6 6" orient="auto-start-reverse"/);
 assert.match(html,/<marker id="ppt-triangle-[^"]+-end" markerWidth="3" markerHeight="3" refX="3" refY="0" viewBox="0 -1\.5 3 3" orient="auto-start-reverse"/);
 assert.match(html,/marker-start="url\(#ppt-triangle-[^"]+-begin\)"/);assert.match(html,/marker-end="url\(#ppt-triangle-[^"]+-end\)"/);
 assert.match(html,/x1="192" y1="96" x2="0" y2="0"/);
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html}),runtime),measuredLine=measured.model.slides[0].nodes.find(n=>n.id==='arrow');
  assert.deepEqual(measuredLine.style.endpoints,line.style.endpoints);assert.deepEqual(measuredLine.style.triangleEnds,line.style.triangleEnds);
  const out=await exportPptx(measured);assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));
  const outputXml=strFromU8(unzipSync(out.pptxBytes)['ppt/slides/slide1.xml']);
  assert.match(outputXml,/<a:headEnd type="triangle" w="lg" len="lg"\/>/);assert.match(outputXml,/<a:tailEnd type="triangle" w="sm" len="sm"\/>/);
  const reread=await readPptx(out.pptxBytes);assert.equal(reread.status,'parsed',JSON.stringify(reread.diagnostics));
  const finalLine=reread.model.slides[0].nodes.find(n=>n.id==='arrow');assert.deepEqual(finalLine.style.endpoints,line.style.endpoints);assert.deepEqual(finalLine.style.triangleEnds,line.style.triangleEnds);
 }finally{await runtime.close();}
});
test('unsupported line patterns and connector geometry are still placeholders',async()=>{
 for(const options of [{dash:true},{shape:'bentConnector4'}]){
  const bytes=await fixture(options);assert.equal((await readPptx(bytes)).status,'failed');
  const result=await readPptx(bytes,{allowPartial:true});assert.equal(result.status,'parsed');
  assert.ok(!result.model.slides[0].nodes.some(n=>n.id==='arrow'));
  assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'));
 }
});
