import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,strFromU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {triangleMarkerMarkup} from '../src/html-to-pptx/native-triangle-arrows.mjs';

const ends={begin:{width:'lg',length:'sm'},end:{width:'sm',length:'lg'}};
async function sourceModel(){
 const ppt=new PptxGenJS();ppt.addSlide().addShape(ppt.ShapeType.line,{x:1,y:1,w:3,h:1,line:{color:'123456',width:2},objectName:'triangle-line'});
 const parsed=await readPptx(new Uint8Array(await ppt.write({outputType:'uint8array'})));assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const line=parsed.model.slides[0].nodes.find(n=>n.kind==='line');assert.ok(line);line.style.beginArrowType='triangle';line.style.endArrowType='triangle';line.style.triangleEnds=structuredClone(ends);return parsed.model;
}
async function makeHtml(){const result=exportHtml(await sourceModel());assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));return result.html;}

test('different triangle sizes survive HTML measurement and PowerPoint export',async()=>{
 const html=await makeHtml(),ids=[...html.matchAll(/<marker id="(ppt-triangle-[^"]+)"/g)].map(m=>m[1]);assert.equal(ids.length,2);
 assert.match(html,/data-pptx-triangle-ends=/);assert.ok(html.includes(triangleMarkerMarkup(ids[0],ends.begin)));assert.ok(html.includes(triangleMarkerMarkup(ids[1],ends.end)));
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html}),runtime);assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
  const line=measured.model.slides[0].nodes.find(n=>n.id==='triangle-line');assert.equal(line.style.beginArrowType,'triangle');assert.equal(line.style.endArrowType,'triangle');assert.deepEqual(line.style.triangleEnds,ends);
  const result=await exportPptx(measured);assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const xml=strFromU8(unzipSync(result.pptxBytes)['ppt/slides/slide1.xml']);assert.match(xml,/<a:headEnd[^>]*type="triangle"[^>]*w="lg"[^>]*len="sm"/);assert.match(xml,/<a:tailEnd[^>]*type="triangle"[^>]*w="sm"[^>]*len="lg"/);
 }finally{await runtime.close();}
});

test('triangle metadata, visible markers, CSS and unique IDs must agree',async()=>{
 const html=await makeHtml(),ids=[...html.matchAll(/<marker id="(ppt-triangle-[^"]+)"/g)].map(m=>m[1]);assert.equal(ids.length,2);
 const equalModel=await sourceModel(),equalLine=equalModel.slides[0].nodes.find(n=>n.kind==='line');equalLine.style.triangleEnds.end=structuredClone(equalLine.style.triangleEnds.begin);
 const equalHtml=exportHtml(equalModel).html,equalIds=[...equalHtml.matchAll(/<marker id="(ppt-triangle-[^"]+)"/g)].map(m=>m[1]);assert.equal(equalIds.length,2);
 const sharedReference=equalHtml.replace(`marker-end="url(#${equalIds[1]})"`,`marker-end="url(#${equalIds[0]})"`);assert.notEqual(sharedReference,equalHtml);
 const variants=[
  html.replace('&quot;width&quot;:&quot;lg&quot;','&quot;width&quot;:&quot;med&quot;'),
  html.replace(` marker-start="url(#${ids[0]})"`,''),
  html.replace(triangleMarkerMarkup(ids[0],ends.begin),''),
  html.replace(`id="${ids[1]}"`,`id="${ids[0]}"`),
  html.replace('fill="context-stroke"','fill="#ff0000"'),
  html.replace('</head>','<style>marker path{fill:red!important}</style></head>'),
  html.replace('</head>','<style>marker path{fill-opacity:.5!important}</style></head>'),
  html.replace('</head>','<style>marker path{d:path("M 0 0 L 1 1 Z")!important}</style></head>'),
  html.replace('</head>','<style>marker{transform:scale(2)!important}</style></head>'),
  html.replace('</head>','<style>marker{overflow:visible!important}</style></head>'),
  html.replace('</head>','<style>line{marker-start:none!important}</style></head>'),
  html.replace('data-pptx-triangle-ends="','data-pptx-triangle-ends="bad'),
  sharedReference
 ];
 const runtime=await createBrowserRuntime({capture:false});try{
  for(const changed of variants){assert.notEqual(changed,html);const measured=await measureInput(await readInput({html:changed}),runtime);assert.ok(measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));}
 }finally{await runtime.close();}
});

test('single-ended triangles and ordinary line color edits are preserved',async()=>{
 const model=await sourceModel(),line=model.slides[0].nodes.find(n=>n.kind==='line');delete line.style.endArrowType;delete line.style.triangleEnds.end;
 const html=exportHtml(model).html;assert.ok(html);assert.equal((html.match(/<marker id="ppt-triangle-/g)??[]).length,1);
 const changed=html.replace('stroke:#123456;','stroke:#223344;');assert.notEqual(changed,html);
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html:changed}),runtime);assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
  const node=measured.model.slides[0].nodes.find(n=>n.id==='triangle-line');assert.equal(node.style.beginArrowType,'triangle');assert.equal(node.style.endArrowType,undefined);assert.deepEqual(node.style.triangleEnds,{begin:ends.begin});assert.equal(node.style.stroke,'rgb(34, 51, 68)');
 }finally{await runtime.close();}
});
