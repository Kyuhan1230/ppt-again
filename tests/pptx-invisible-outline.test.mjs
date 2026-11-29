import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {zipSync,unzipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

async function document(line){
 const p=new PptxGenJS(),s=p.addSlide();s.background={color:'FFFFFF'};
 s.addText('Visible title',{x:1,y:1,w:6,h:1,fontFace:'Arial',fontSize:20,objectName:'title'});
 const parts=unzipSync(new Uint8Array(await p.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml',xml=strFromU8(parts[key]);
 const updated=xml.replace('</a:rPr>',`${line}</a:rPr>`);assert.notEqual(updated,xml);parts[key]=strToU8(updated);return zipSync(parts);
}
for(const [label,line] of [
 ['zero width fully transparent','<a:ln w="0"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>'],
 ['positive width fully transparent','<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>'],
 ['zero width luminance-adjusted and transparent','<a:ln w="0"><a:solidFill><a:srgbClr val="8496B0"><a:lumMod val="40000"/><a:lumOff val="60000"/><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>'],
 ['positive width luminance-adjusted and transparent','<a:ln w="12700"><a:solidFill><a:srgbClr val="8496B0"><a:lumMod val="40000"/><a:lumOff val="60000"/><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>'],
 ['zero width no fill','<a:ln w="0"><a:noFill/></a:ln>'],
 ['positive width no fill','<a:ln w="12700"><a:noFill/></a:ln>'],
 ['omitted width no fill','<a:ln><a:noFill/></a:ln>'],
 ['omitted width fully transparent','<a:ln><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>']
])test(`${label} text outline is visually absent and preserves the text`,async()=>{
 const result=await readPptx(await document(line),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 const node=result.model.slides[0].nodes.find(n=>n.id==='title');assert.equal(node?.content.text,'Visible title');assert.ok(!node.style.outline);
 assert.ok(node.content.runs.every(run=>!run.style.outline));
 assert.ok(!result.diagnostics.some(d=>d.objectName==='title'&&d.code==='PPTX_OBJECT_PLACEHOLDER'));
});
test('opaque omitted or zero-width text hairlines remain a visible representation limit',async()=>{
 for(const width of ['',' w="0"'])for(const alpha of ['','<a:alpha val="100000"/>']){
  const bytes=await document(`<a:ln${width}><a:solidFill><a:srgbClr val="FF0000">${alpha}</a:srgbClr></a:solidFill></a:ln>`);
  const strict=await readPptx(bytes);assert.equal(strict.status,'failed',JSON.stringify(strict.diagnostics));
  const error=strict.diagnostics.find(d=>d.objectName==='title'&&d.reasonKey==='PPTX_TEXT_STYLE_UNSUPPORTED');assert.ok(error);
  assert.match(publicDiagnostic(error).reason,/0.*글자 외곽선/);
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
  const placeholder=partial.diagnostics.find(d=>d.objectName==='title'&&d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.reasonKey==='PPTX_TEXT_STYLE_UNSUPPORTED');assert.ok(placeholder);
  assert.match(publicDiagnostic(placeholder).reason,/0.*글자 외곽선/);
 }
});
test('a positive-width opaque text outline retains its editable color and width',async()=>{
 const result=await readPptx(await document('<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>'));
 assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 const node=result.model.slides[0].nodes.find(n=>n.id==='title'),outline=node.content.runs[0].style.outline;
 assert.equal(outline.color.toLowerCase(),'#ff0000');assert.ok(Math.abs(outline.width-4/3)<1e-9);
});
test('partly transparent visible outline remains a representation limit',async()=>{
 const result=await readPptx(await document('<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill></a:ln>'),{allowPartial:true});
 assert.ok(result.diagnostics.some(d=>d.objectName==='title'&&d.code==='PPTX_OBJECT_PLACEHOLDER'));
});
test('malformed or later opacity transformations cannot hide a text outline',async()=>{
 for(const effects of [
  '<a:lumMod val="bad"/><a:alpha val="0"/>',
  '<a:lumMod val="100001"/><a:alpha val="0"/>',
  '<a:alpha val="0"/><a:alphaOff val="100000"/>',
  '<a:alpha val="0"><a:unexpected/></a:alpha>',
 ]){
  const result=await readPptx(await document(`<a:ln w="0"><a:solidFill><a:srgbClr val="8496B0">${effects}</a:srgbClr></a:solidFill></a:ln>`),{allowPartial:true});
  assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  assert.ok(result.diagnostics.some(d=>d.objectName==='title'&&d.code==='PPTX_OBJECT_PLACEHOLDER'),effects);
 }
});
