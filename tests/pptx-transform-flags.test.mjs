import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';

const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC';
async function fixture(kind,{h='0',v='0'}={}){
  const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  if(kind==='picture')slide.addImage({data:`data:image/png;base64,${png}`,x:1,y:1,w:2,h:1,objectName:'subject'});
  if(kind==='text'||kind==='group')slide.addText('Asymmetric text',{x:1,y:1,w:2,h:1,fontFace:'Arial',fontSize:20,objectName:'subject'});
  if(kind==='bent')slide.addShape(ppt.ShapeType.bentArrow,{x:1,y:1,w:2,h:1,fill:{color:'123456'},line:{color:'654321',width:1},objectName:'subject'});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';let xml=strFromU8(parts[key]);
  const flags=`flipH="${h}" flipV="${v}"`;
  if(['connector','bentConnector'].includes(kind)){
    const shape=kind==='connector'?'straightConnector1':'bentConnector3',guides=kind==='connector'?'':'<a:gd name="adj1" fmla="val 25000"/>';
    const object=`<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="42" name="subject"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm ${flags}><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="${shape}"><a:avLst>${guides}</a:avLst></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:tailEnd type="triangle" w="sm" len="sm"/></a:ln></p:spPr></p:cxnSp>`;
    xml=xml.replace('</p:spTree>',object+'</p:spTree>');
  }else if(kind==='group'){
    const shape=xml.match(/<p:sp>[\s\S]*?<\/p:sp>/)[0];
    const group=`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm ${flags}><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/><a:chOff x="914400" y="914400"/><a:chExt cx="1828800" cy="914400"/></a:xfrm></p:grpSpPr>${shape}</p:grpSp>`;
    xml=xml.replace(shape,group);
  }else{
    const tag=kind==='picture'?'pic':'sp',subject=xml.match(new RegExp(`<p:${tag}>[\\s\\S]*?<\\/p:${tag}>`))[0];
    assert.match(subject,/<a:xfrm>/);xml=xml.replace(subject,subject.replace('<a:xfrm>',`<a:xfrm ${flags}>`));
  }
  parts[key]=strToU8(xml);return zipSync(parts);
}

test('picture and text flip flags use both OOXML true spellings without losing the reflection',async()=>{
  for(const kind of ['picture','text'])for(const axis of ['h','v']){
    for(const value of ['0','false']){
      const result=await readPptx(await fixture(kind,{[axis]:value}));assert.equal(result.status,'parsed',`${kind} ${axis} ${value}: ${JSON.stringify(result.diagnostics)}`);
    }
    for(const value of ['1','true']){
      const bytes=await fixture(kind,{[axis]:value});assert.equal((await readPptx(bytes)).status,'failed',`${kind} ${axis} ${value}`);
      const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed');
      assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='subject'),`${kind} ${axis} ${value}`);
    }
  }
});

test('reflected connectors and triangle ends keep the same direction for 1 and true',async()=>{
  const expectations={
    '0,0':[{x:96,y:96},{x:144,y:96},{x:144,y:192},{x:288,y:192}],
    '1,1':[{x:288,y:192},{x:240,y:192},{x:240,y:96},{x:96,y:96}],
    '1,0':[{x:288,y:96},{x:240,y:96},{x:240,y:192},{x:96,y:192}],
    '0,1':[{x:96,y:192},{x:144,y:192},{x:144,y:96},{x:288,y:96}],
  };
  for(const kind of ['connector','bentConnector'])for(const [h,v] of [['0','0'],['false','false'],['1','1'],['true','true'],['true','false'],['false','true']]){
    const bytes=await fixture(kind,{h,v}),strict=await readPptx(bytes);
    assert.equal(strict.status,kind==='connector'?'parsed':'failed',`${kind} ${h},${v}: ${JSON.stringify(strict.diagnostics)}`);
    const result=kind==='connector'?strict:await readPptx(bytes,{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
    const nodes=result.model.slides[0].nodes,line=nodes.find(n=>n.id==='subject'),key=`${['1','true'].includes(h)?1:0},${['1','true'].includes(v)?1:0}`;
    assert.deepEqual(line.style.endpoints,{start:expectations[key][0],end:expectations[key][3]},`${kind} ${h},${v}`);
    if(kind==='bentConnector'){
      assert.deepEqual(line.style.connectorPoints,expectations[key],`${h},${v}`);
      assert.equal(line.style.endArrowType,undefined);assert.ok(result.diagnostics.some(d=>d.code==='PPTX_ARROWHEAD_OMITTED'));
    }
    else{
      assert.equal(line.style.endArrowType,'triangle');assert.deepEqual(line.style.triangleEnds,{end:{width:'sm',length:'sm'}});
      assert.ok(!nodes.some(n=>n.id==='subject::arrow-tail'));
      const html=exportHtml(result.model).html,{start,end}=line.style.endpoints,{x,y}=line.boxCssPx;
      assert.ok(html.includes(`x1="${start.x-x}" y1="${start.y-y}" x2="${end.x-x}" y2="${end.y-y}"`),`${h},${v}`);
      assert.match(html,/marker-end="url\(#ppt-triangle-[^"]+-end\)"/);assert.match(html,/orient="auto-start-reverse"/);
    }
  }
});

test('a bent arrow preserves vertical reflection for both true spellings',async()=>{
  for(const v of ['1','true']){
    const result=await readPptx(await fixture('bent',{v}),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
    assert.equal(result.model.slides[0].nodes.find(n=>n.id==='subject')?.content.editableVector.flipV,true,v);
  }
  for(const h of ['1','true']){
    const result=await readPptx(await fixture('bent',{h}),{allowPartial:true});assert.equal(result.status,'parsed');
    assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='subject'),h);
  }
});

test('group flags consistently reject reflections and permit false spellings',async()=>{
  for(const h of ['0','false'])assert.equal((await readPptx(await fixture('group',{h}))).status,'parsed',h);
  for(const h of ['1','true']){
    const bytes=await fixture('group',{h});assert.equal((await readPptx(bytes)).status,'failed',h);
    const result=await readPptx(bytes,{allowPartial:true});assert.equal(result.status,'parsed');
    assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='group'),h);
  }
});

test('malformed flip flags block conversion in strict and partial modes',async()=>{
  for(const kind of ['picture','text','connector','bentConnector','group','bent'])for(const axis of ['h','v'])for(const value of ['invalid','-1','']){
    const bytes=await fixture(kind,{[axis]:value});
    for(const allowPartial of [false,true]){
      const result=await readPptx(bytes,{allowPartial});assert.equal(result.status,'failed',`${kind} ${axis} ${JSON.stringify(value)}`);
      assert.ok(result.diagnostics.some(d=>d.code==='INPUT_INVALID'),`${kind} ${axis} ${JSON.stringify(value)}`);
    }
  }
});
