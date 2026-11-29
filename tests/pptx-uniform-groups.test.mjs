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
import {inspectPptxIndependently} from './inspect-pptx.mjs';

const file='ppt/slides/slide1.xml';
const group=(id,extent,childExtent,content)=>`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="group-${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="${extent[0]}" cy="${extent[1]}"/><a:chOff x="914400" y="914400"/><a:chExt cx="${childExtent[0]}" cy="${childExtent[1]}"/></a:xfrm></p:grpSpPr>${content}</p:grpSp>`;
async function fixture(wrap,table=false,strokedText=false,strokedShape=false){
  const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  if(table)slide.addTable([['First','Second']],{x:1,y:1,w:2,h:1,fontFace:'Arial',fontSize:20,margin:12,objectName:'subject'});
  else{
    slide.addText([{text:'Alpha'},{text:' Beta',options:{bold:true}}],{x:1,y:1,w:2,h:1,fontFace:'Arial',fontSize:20,margin:[6,9,12,15],fill:{color:'DDDDDD'},...(strokedText?{line:{color:'000000',width:4}}:{}),objectName:'subject'});
    slide.addShape(strokedShape?ppt.ShapeType.rect:ppt.ShapeType.line,{x:1,y:1,w:2,h:strokedShape?1:0,fill:{transparency:100,color:'FFFFFF'},line:{color:'000000',width:4},objectName:'edge'});
  }
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));let xml=strFromU8(parts[file]);
  const tag=table?'graphicFrame':'sp',shapes=xml.match(new RegExp(`<p:${tag}>[\\s\\S]*?<\\/p:${tag}>`,'g')),shape=table?shapes[0]:shapes.slice(0,2).join('');
  xml=xml.replace(shape,wrap(shape));parts[file]=strToU8(xml);return zipSync(parts);
}
const noGroupWarnings=result=>!result.diagnostics.some(d=>['PPTX_GROUP_TRANSFORM_UNSUPPORTED','PPTX_GROUP_SCALE_APPROXIMATED'].includes(d.reasonKey));

test('uniform group preserves text insets and separate shape stroke while scaling geometry',async()=>{
  const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape));
  const result=await readPptx(bytes);assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.ok(noGroupWarnings(result));
  const node=result.model.slides[0].nodes.find(n=>n.id==='subject');assert.deepEqual(node.boxCssPx,{x:96,y:96,w:384,h:192});
  assert.equal(node.parentId,'group-900');assert.equal(node.style.fontSize,80/3);assert.equal(result.model.slides[0].nodes.find(n=>n.id==='edge').style.strokeWidth,16/3);
  assert.deepEqual(node.style.padding,{left:8,right:12,top:20,bottom:16});
  assert.deepEqual(node.content.runs.map(r=>r.style.fontSize),[80/3,80/3]);assert.equal(node.content.runs[1].style.fontWeight,700);
  const html=exportHtml(result.model);assert.equal(html.status,'generated',JSON.stringify(html.diagnostics));assert.match(html.html,/data-source-id="subject"/);
});

test('nested uniform groups compose geometry without scaling text and stroke twice',async()=>{
  const bytes=await fixture(shape=>group(900,[5486400,2743200],[2743200,1371600],group(901,[2743200,1371600],[1828800,914400],shape)));
  const result=await readPptx(bytes);assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.ok(noGroupWarnings(result));
  const node=result.model.slides[0].nodes.find(n=>n.id==='subject');assert.deepEqual(node.boxCssPx,{x:96,y:96,w:576,h:288});
  assert.equal(node.parentId,'group-901');assert.equal(result.model.slides[0].nodes.find(n=>n.id==='group-901').parentId,'group-900');
  assert.equal(node.style.fontSize,80/3);assert.equal(result.model.slides[0].nodes.find(n=>n.id==='edge').style.strokeWidth,16/3);assert.deepEqual(node.style.padding,{left:8,right:12,top:20,bottom:16});
});

test('a scaled text group keeps its appearance when exported back to PPTX',async()=>{
  const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape));
  const parsed=await readPptx(bytes);assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const runtime=await createBrowserRuntime({capture:false});try{
    const input=await readInput({html:exportHtml(parsed.model).html}),measured=await measureInput(input,runtime),out=await exportPptx(measured);
    assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));
    const objects=(await inspectPptxIndependently(out.pptxBytes)).slides[0].objects,object=objects.find(o=>o.name==='subject'),edge=objects.find(o=>o.name==='edge');
    assert.deepEqual(object.boxEmu,{x:914400,y:914400,w:3657600,h:1828800});
    assert.deepEqual(edge.boxEmu,{x:914400,y:914400,w:3657600,h:0});assert.equal(edge.lineWidthEmu,50800);assert.deepEqual(object.runs.map(r=>r.fontSizePt),[20,20]);
    assert.deepEqual([object.bodyPr.lIns,object.bodyPr.rIns,object.bodyPr.tIns,object.bodyPr.bIns],['76200','114300','190500','152400']);
  }finally{await runtime.close();}
});

test('a scaled text shape with a visible border retains an explicit limitation',async()=>{
  const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape),false,true);
  const strict=await readPptx(bytes);assert.equal(strict.status,'parsed');assert.ok(strict.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'));
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
  assert.ok(partial.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'));
});

test('a scaled rectangle with a visible border retains an explicit limitation',async()=>{
  const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape),false,false,true);
  const strict=await readPptx(bytes);assert.equal(strict.status,'parsed');assert.ok(strict.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'));
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
  assert.ok(partial.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'));
});

test('scaled groups distinguish absent lines from hairlines and inherited visible outlines',async()=>{
  const variants=[
    ['missing','',true],
    ['empty','<a:ln w="0"/>',true],
    ['no-fill','<a:ln w="0"><a:noFill/></a:ln>',true],
    ['hairline','<a:ln w="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',false],
    ['inherited','<a:ln w="0"/>',false],
  ];
  for(const [name,line,safe] of variants){
    const bytes=await fixture(shapes=>{
      const members=shapes.match(/<p:sp>[\s\S]*?<\/p:sp>/g);assert.equal(members.length,2);
      const old=members[1].match(/<a:ln w="50800">[\s\S]*?<\/a:ln>/)?.[0];assert.ok(old);
      let edge=members[1].replace(old,line);
      if(name==='inherited')edge=edge.replace('</p:spPr>','</p:spPr><p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></p:style>');
      return group(900,[3657600,1828800],[1828800,914400],members[0]+edge);
    },false,false,true);
    const strict=await readPptx(bytes);
    assert.equal(strict.status,'parsed',`${name}: ${JSON.stringify(strict.diagnostics)}`);
    if(!safe)assert.ok(strict.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'),name);
    if(!safe){const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed');assert.ok(partial.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'),name);}
  }
});

test('EMU rounding may produce independently rounded scales without making geometry approximate',async()=>{
  const bytes=await fixture(shape=>group(900,[750001,525000],[1000000,700000],shape));
  const result=await readPptx(bytes);assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));assert.ok(noGroupWarnings(result));
  const box=result.model.slides[0].nodes.find(n=>n.id==='subject').boxCssPx;
  assert.deepEqual(box,{x:96,y:96,w:144.000192,h:72});
});

test('unequal scales and scaled tables retain an explicit limitation',async()=>{
  for(const [table,ext] of [[false,[3657600,914400]],[false,[1828802,914400]],[true,[3657600,1828800]]]){
    const bytes=await fixture(shape=>group(900,ext,[1828800,914400],shape),table);
    const strict=await readPptx(bytes);assert.equal(strict.status,'parsed');assert.ok(strict.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'));
    const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
    assert.ok(partial.diagnostics.some(d=>d.reasonKey==='PPTX_GROUP_SCALE_APPROXIMATED'));
  }
});

test('additional group effects remain unsupported instead of disappearing',async()=>{
  const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape).replace('</p:grpSpPr>','<a:effectLst><a:outerShdw/></a:effectLst></p:grpSpPr>'));
  assert.equal((await readPptx(bytes)).status,'failed');
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
  assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.reasonKey==='PPTX_GROUP_TRANSFORM_UNSUPPORTED'));
});

test('duplicate group transforms remain a blocking structural error in partial mode',async()=>{
  const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape).replace('<a:chExt cx="1828800" cy="914400"/>','<a:chExt cx="1828800" cy="914400"/><a:chExt cx="1828800" cy="914400"/>'));
  for(const allowPartial of [false,true])assert.equal((await readPptx(bytes,{allowPartial})).status,'failed');
});

test('invalid integer and out-of-range group coordinates are never accepted as uniform',async()=>{
  for(const [before,after] of [['cx="3657600"','cx="1.5"'],['cx="3657600"','cx="1e6"'],['cx="3657600"','cx="9007199254740993"'],['cx="3657600"','cx="2147483648"'],['x="914400" y="914400"','x="-2147483649" y="914400"']]){
    const bytes=await fixture(shape=>group(900,[3657600,1828800],[1828800,914400],shape).replace(before,after));
    for(const allowPartial of [false,true]){
      const result=await readPptx(bytes,{allowPartial});assert.equal(result.status,'failed',after);
      assert.ok(result.diagnostics.some(d=>d.reasonKey==='PPTX_INVALID_COORDINATES'),after);
    }
  }
});
