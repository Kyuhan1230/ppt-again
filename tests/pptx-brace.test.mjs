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

async function fixture(edit=null){
 const p=new PptxGenJS(),slide=p.addSlide();slide.background={color:'FFFFFF'};
 for(const [kind,x] of [['leftBrace',1],['leftBracket',3]])slide.addShape(p.ShapeType[kind],{x,y:1,w:.5,h:3,fill:{color:'FFFFFF',transparency:100},line:{color:'13579B',width:1.5},objectName:kind});
 const parts=unzipSync(new Uint8Array(await p.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml',original=strFromU8(parts[key]),edited=edit?edit(original):original;if(edit)assert.notEqual(edited,original);parts[key]=strToU8(edited);return zipSync(parts);
}

test('default brace and bracket become editable native PowerPoint shapes after HTML roundtrip',async()=>{
 const parsed=await readPptx(await fixture());assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 for(const name of ['leftBrace','leftBracket']){
  const node=parsed.model.slides[0].nodes.find(n=>n.id===name);assert.equal(node.content.editableVector?.shape,name);assert.equal(node.content.editableVector.stroke.toLowerCase(),'#13579b');
 }
 const html=exportHtml(parsed.model).html;assert.match(html,/data-preset-vector/);
 const input=await readInput({html});assert.ok(!input.diagnostics.some(d=>d.severity==='error'),JSON.stringify(input.diagnostics));
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(input,runtime);assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
  const output=await exportPptx(measured);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
  const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
  assert.match(xml,/<a:prstGeom prst="leftBrace"/);assert.match(xml,/<a:prstGeom prst="leftBracket"/);
  for(const name of ['leftBrace','leftBracket'])assert.equal(output.objectMap.find(x=>x.sourceNodeId===name)?.support,'native-shape');
  const edited=html.replace('stroke="#13579b"','stroke="#abcdef"');assert.notEqual(edited,html);
  const editedOutput=await exportPptx(await measureInput(await readInput({html:edited}),runtime));assert.equal(editedOutput.status,'generated',JSON.stringify(editedOutput.diagnostics));
  assert.match(strFromU8(unzipSync(editedOutput.pptxBytes)['ppt/slides/slide1.xml']),/<a:srgbClr val="ABCDEF"/);
  assert.equal(editedOutput.objectMap.find(x=>x.sourceNodeId==='leftBrace')?.support,'native-shape');
  const changedPath=html.replace(/(<path d="M )([^ ]+)/,(_,prefix,x)=>prefix+(Number(x)+1));assert.notEqual(changedPath,html);
  const changedOutput=await exportPptx(await measureInput(await readInput({html:changedPath}),runtime));assert.equal(changedOutput.status,'generated',JSON.stringify(changedOutput.diagnostics));
  assert.equal(changedOutput.objectMap.find(x=>x.sourceNodeId==='leftBrace')?.support,'picture');
  assert.ok(changedOutput.diagnostics.some(d=>d.code==='PPTX_SHAPE_IMAGE_APPROXIMATED'&&d.nodeId==='leftBrace'));
 }finally{await runtime.close();}
});

test('custom brace adjustments and non-solid brace outlines are not silently lost',async()=>{
 for(const edit of [
  xml=>xml.replace('<a:prstGeom prst="leftBrace"><a:avLst></a:avLst>','<a:prstGeom prst="leftBrace"><a:avLst><a:gd name="adj1" fmla="val 25000"/></a:avLst>'),
  xml=>xml.replace('<a:prstDash val="solid"/>','<a:prstDash val="dashDot"/>'),
  xml=>xml.replace('<a:solidFill><a:srgbClr val="13579B"/></a:solidFill>','<a:solidFill><a:srgbClr val="13579B"/></a:solidFill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'),
  xml=>xml.replace('<a:srgbClr val="13579B"/>','<a:srgbClr val="13579B"/><a:srgbClr val="FF0000"/>'),
 ]){
  const bytes=await fixture(edit);assert.equal((await readPptx(bytes)).status,'failed');
  const partial=await readPptx(bytes,{allowPartial:true});assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='leftBrace'),JSON.stringify(partial.diagnostics));
 }
});
