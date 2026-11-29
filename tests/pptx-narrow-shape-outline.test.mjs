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

async function fixture(){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 for(const [name,x,y,w,h] of [['thin-horizontal',1,1,4,.01],['thin-vertical',6,1,.019,3]])
  slide.addShape(ppt.ShapeType.rect,{x,y,w,h,fill:{color:'DDEEFF'},line:{color:'FF0000',width:1},objectName:name});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
 let xml=strFromU8(parts[key]);
 for(const name of ['thin-horizontal','thin-vertical']){
  const shape=(xml.match(/<p:sp>[\s\S]*?<\/p:sp>/g)??[]).find(s=>s.includes(`name="${name}"`));assert.ok(shape,name);
  const changed=shape.replace(/<a:ln w="\d+"/, '<a:ln w="0"');assert.notEqual(changed,shape);xml=xml.replace(shape,changed);
 }
 parts[key]=strToU8(xml);return zipSync(parts);
}

test('narrow shapes retain visible outlines and coordinates through HTML and PPTX',async()=>{
 const parsed=await readPptx(await fixture());assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const html=exportHtml(parsed.model);assert.equal(html.status,'generated');
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(await readInput({html:html.html}),runtime);
  assert.deepEqual(measured.diagnostics.filter(d=>d.severity==='error'),[]);
  for(const id of ['thin-horizontal','thin-vertical']){
   const original=parsed.model.slides[0].nodes.find(n=>n.id===id),current=measured.model.slides[0].nodes.find(n=>n.id===id);
   assert.ok(original&&current,id);assert.equal(current.style.strokeWidth,1);assert.match(current.style.stroke,/255\D+0\D+0|#ff0000/i);
   for(const k of ['x','y','w','h'])assert.ok(Math.abs(original.boxCssPx[k]-current.boxCssPx[k])<.01,`${id} ${k}`);
  }
  const result=await exportPptx(measured);assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const xml=strFromU8(unzipSync(result.pptxBytes)['ppt/slides/slide1.xml']);
  for(const id of ['thin-horizontal','thin-vertical']){
   const shape=(xml.match(/<p:sp>[\s\S]*?<\/p:sp>/g)??[]).find(s=>s.includes(`name="${id}"`));
   assert.ok(shape,id);assert.match(shape,/<a:ln w="\d+"><a:solidFill><a:srgbClr val="FF0000"/i);
   assert.ok(Number(shape.match(/<a:ln w="(\d+)"/)?.[1])>0);
  }
 }finally{await runtime.close();}
});

test('editing a narrow shape outline in HTML changes the exported editable line',async()=>{
 const parsed=await readPptx(await fixture()),html=exportHtml(parsed.model).html;
 const edited=html.replace(/(data-source-id="thin-horizontal"[^>]*style=")([^"]+)(")/,(_,prefix,style,end)=>{
  const next=style.replace('outline:1px solid #ff0000;outline-offset:-0.5px;','outline:2px solid #00ff00;outline-offset:-1px;');
  assert.notEqual(next,style);return prefix+next+end;
 });assert.notEqual(edited,html);
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(await readInput({html:edited}),runtime);
  assert.deepEqual(measured.diagnostics.filter(d=>d.severity==='error'),[]);
  const node=measured.model.slides[0].nodes.find(n=>n.id==='thin-horizontal');assert.equal(node.style.strokeWidth,2);assert.match(node.style.stroke,/0\D+255\D+0|#00ff00/i);
  const result=await exportPptx(measured);assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const xml=strFromU8(unzipSync(result.pptxBytes)['ppt/slides/slide1.xml']),shape=(xml.match(/<p:sp>[\s\S]*?<\/p:sp>/g)??[]).find(s=>s.includes('name="thin-horizontal"'));
  assert.match(shape,/<a:ln w="\d+"><a:solidFill><a:srgbClr val="00FF00"/i);
 }finally{await runtime.close();}
});

test('removing or altering a narrow outline never silently restores an old line',async()=>{
 const parsed=await readPptx(await fixture()),html=exportHtml(parsed.model).html;
 const removed=html.replace('outline:1px solid #ff0000;outline-offset:-0.5px;','outline:none;');assert.notEqual(removed,html);
 const misplaced=html.replace('outline-offset:-0.5px;','outline-offset:4px;');assert.notEqual(misplaced,html);
 const unmarked=html.replace(' data-pptx-narrow-outline=""','');assert.notEqual(unmarked,html);
 const overridden=html.replace('</style>','[data-source-id="thin-horizontal"]{outline-offset:0px!important}</style>');assert.notEqual(overridden,html);
 const overriddenWidth=html.replace('</style>','[data-source-id="thin-horizontal"]{outline-width:2px!important;outline-offset:-1px!important}</style>');assert.notEqual(overriddenWidth,html);
 const recolored=html.replace('</style>','[data-source-id="thin-horizontal"]{outline-color:blue!important}</style>');assert.notEqual(recolored,html);
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const withoutLine=await measureInput(await readInput({html:removed}),runtime);
  assert.deepEqual(withoutLine.diagnostics.filter(d=>d.severity==='error'),[]);
  assert.equal(withoutLine.model.slides[0].nodes.find(n=>n.id==='thin-horizontal').style.strokeWidth,0);
  const withNewColor=await measureInput(await readInput({html:recolored}),runtime);
  assert.deepEqual(withNewColor.diagnostics.filter(d=>d.severity==='error'),[]);
  assert.match(withNewColor.model.slides[0].nodes.find(n=>n.id==='thin-horizontal').style.stroke,/0\D+0\D+255|#0000ff/i);
  for(const modified of [misplaced,unmarked,overridden,overriddenWidth]){
   const result=await measureInput(await readInput({html:modified}),runtime);
   assert.ok(result.diagnostics.some(d=>d.severity==='error'&&d.nodeId==='thin-horizontal'&&d.code==='UNSUPPORTED_OBJECT'));
  }
 }finally{await runtime.close();}
});
