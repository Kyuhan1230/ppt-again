import test from 'node:test';import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';

async function fixture(mode='flipped'){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 if(mode==='text')slide.addText('Text',{x:1,y:1,w:2,h:1,fontFace:'Arial',fontSize:20,fill:{color:'123456'},objectName:'rectangle'});
 else slide.addShape(ppt.ShapeType.rect,{x:1,y:1,w:2,h:1,fill:{color:'123456'},line:{color:'654321',width:1},objectName:'rectangle'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml',xml=strFromU8(parts[key]);
 const original=xml.match(/<p:sp>[\s\S]*?<\/p:sp>/)[0];let shape=original;
 if(mode!=='text')shape=shape.replace(/<a:ln w="\d+"/,`<a:ln w="${mode==='stroke'?12700:0}"`);
 if(!['text','stroke','hairline'].includes(mode))shape=shape.replace('<a:solidFill><a:srgbClr val="654321"/></a:solidFill>','<a:noFill/>');
 if(mode!=='plain')shape=shape.replace('<a:xfrm>','<a:xfrm flipH="1">');
 if(mode==='vertical')shape=shape.replace('flipH="1"','flipH="1" flipV="1"');
 if(mode==='rotation')shape=shape.replace('flipH="1"','flipH="1" rot="1800000"');
 if(mode==='gradient')shape=shape.replace('<a:solidFill><a:srgbClr val="123456"/></a:solidFill>','<a:gradFill/>');
 if(mode==='effect')shape=shape.replace('</p:spPr>','<a:effectLst><a:outerShdw/></a:effectLst></p:spPr>');
 if(mode==='adjustment')shape=shape.replace('<a:avLst></a:avLst>','<a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst>');
 if(mode!=='plain')assert.notEqual(shape,original,mode);
 parts[key]=strToU8(xml.replace(original,shape));return zipSync(parts);
}

test('a horizontal flip of a plain filled rectangle leaves the editable geometry and paint unchanged',async()=>{
 const original=await readPptx(await fixture('plain'));assert.equal(original.status,'parsed',JSON.stringify(original.diagnostics));
 const expected=original.model.slides[0].nodes.find(n=>n.id==='rectangle');
 for(const allowPartial of [false,true]){
  const result=await readPptx(await fixture(),{allowPartial});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const actual=result.model.slides[0].nodes.find(n=>n.id==='rectangle');assert.equal(actual.kind,'shape');assert.deepEqual(actual.boxCssPx,expected.boxCssPx);assert.deepEqual(actual.style,expected.style);
  assert.ok(!result.diagnostics.some(d=>d.severity==='error'||d.code==='PPTX_OBJECT_PLACEHOLDER'));
 }
});

test('a horizontal flip preserves an opaque hairline rectangle as an editable shape with a warning',async()=>{
 for(const allowPartial of [false,true]){
  const result=await readPptx(await fixture('hairline'),{allowPartial});
  assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const actual=result.model.slides[0].nodes.find(n=>n.id==='rectangle');
  assert.equal(actual.kind,'shape');assert.equal(actual.style.fill,'#123456');
  assert.equal(actual.style.stroke,'#654321');assert.equal(actual.style.strokeWidth,1);
  assert.ok(result.diagnostics.some(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'&&d.objectName==='rectangle'));
  assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'));
 }
});

test('flips with text, positive-width strokes, gradients, effects or other transforms remain limited',async()=>{
 for(const mode of ['text','stroke','gradient','effect','vertical','rotation','adjustment']){
  const bytes=await fixture(mode);assert.equal((await readPptx(bytes)).status,'failed',mode);
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',mode+JSON.stringify(partial.diagnostics));
  assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='rectangle'),mode);
 }
});
