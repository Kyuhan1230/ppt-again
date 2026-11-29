import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {DOMParser} from '@xmldom/xmldom';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';

async function fixture(){
 const p=new PptxGenJS(),s=p.addSlide();s.background={color:'FFFFFF'};
 for(const [name,rotate] of [['horizontal',0],['vertical',90]])s.addShape(p.ShapeType.rightArrow,{x:1,y:rotate?3:1,w:4,h:.5,rotate,fill:{color:'0070C0'},line:{transparency:100},objectName:name});
 const parts=unzipSync(new Uint8Array(await p.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
 let xml=strFromU8(parts[key]);const old='<a:solidFill><a:srgbClr val="0070C0"/></a:solidFill>';
 assert.equal(xml.split(old).length-1,2);
 xml=xml.replaceAll(old,'<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="0070C0"/></a:gs><a:gs pos="100000"><a:srgbClr val="FF0000"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/><a:tileRect/></a:gradFill>');
 assert.equal(xml.split('<a:solidFill><a:srgbClr val="333333"><a:alpha val="0"/></a:srgbClr></a:solidFill>').length-1,2);
 xml=xml.replaceAll('<a:solidFill><a:srgbClr val="333333"><a:alpha val="0"/></a:srgbClr></a:solidFill>','<a:noFill/>');
 parts[key]=strToU8(xml);return parts;
}
test('gradient arrows retain two editable vector endpoints and survive HTML reinput',async()=>{
 const parsed=await readPptx(zipSync(await fixture()));assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 for(const name of ['horizontal','vertical']){
  const node=parsed.model.slides[0].nodes.find(n=>n.id===name);assert.equal(node?.kind,'image',name);
  assert.equal(node.content.editableVector.shape,'rightArrow');assert.deepEqual([node.content.editableVector.gradient.from,node.content.editableVector.gradient.to],['#0070c0','#ff0000']);
  assert.ok(!parsed.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName===name));
 }
 const out=exportHtml(parsed.model);assert.equal(out.status,'generated');assert.equal((out.html.match(/<linearGradient\b/g)??[]).length,2);
 const input=await readInput({html:out.html});assert.ok(!input.diagnostics.some(d=>d.severity==='error'),JSON.stringify(input.diagnostics));
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(input,runtime);assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
  assert.equal(measured.diagnostics.filter(d=>d.code==='PPTX_SHAPE_IMAGE_APPROXIMATED').length,0);
  assert.equal(measured.model.slides[0].nodes.filter(n=>n.content.editableVector).length,2);
 }finally{await runtime.close();}
});

test('edited gradient colors survive into editable PowerPoint shapes',async()=>{
 const parsed=await readPptx(zipSync(await fixture()),{allowPartial:true});
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const original=exportHtml(parsed.model).html;
 const edited=original.replace('stop-color="#ff0000"','stop-color="#00ff00"');
 assert.notEqual(edited,original);
 const input=await readInput({html:edited});
 assert.ok(!input.diagnostics.some(d=>d.severity==='error'),JSON.stringify(input.diagnostics));
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(input,runtime);
  assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
  const pptx=await exportPptx(measured);
  assert.equal(pptx.status,'generated',JSON.stringify(pptx.diagnostics));
  const objects=pptx.objectMap.filter(entry=>['horizontal','vertical'].includes(entry.sourceNodeId));
  assert.equal(objects.length,2);assert.ok(objects.every(entry=>entry.support==='native-shape'));
  const parts=unzipSync(pptx.pptxBytes),doc=new DOMParser().parseFromString(strFromU8(parts['ppt/slides/slide1.xml']),'application/xml');
  const p='http://schemas.openxmlformats.org/presentationml/2006/main',a='http://schemas.openxmlformats.org/drawingml/2006/main';
  const shapes=[...doc.getElementsByTagNameNS(p,'sp')];
  for(const [name,end] of [['horizontal','00FF00'],['vertical','FF0000']]){
   const shape=shapes.find(item=>item.getElementsByTagNameNS(p,'cNvPr')[0]?.getAttribute('name')===name);
   assert.ok(shape,`${name} must remain an editable PowerPoint shape`);
   assert.equal(shape.getElementsByTagNameNS(a,'prstGeom')[0]?.getAttribute('prst'),'rightArrow');
   const gradient=shape.getElementsByTagNameNS(a,'gradFill')[0];assert.ok(gradient,`${name} must retain its gradient`);
   const stops=[...gradient.getElementsByTagNameNS(a,'gs')];
   assert.deepEqual(stops.map(stop=>[stop.getAttribute('pos'),stop.getElementsByTagNameNS(a,'srgbClr')[0]?.getAttribute('val')]),[['0','0070C0'],['100000',end]]);
  }
  const readback=await readPptx(pptx.pptxBytes,{allowPartial:true});
  assert.equal(readback.status,'parsed',JSON.stringify(readback.diagnostics));
  for(const [name,end] of [['horizontal','#00ff00'],['vertical','#ff0000']]){
   const vector=readback.model.slides[0].nodes.find(node=>node.id===name)?.content.editableVector;
   assert.equal(vector?.shape,'rightArrow',JSON.stringify(readback.diagnostics));assert.deepEqual([vector.gradient.from,vector.gradient.to],['#0070c0',end]);
  }
 }finally{await runtime.close();}
});

test('edited SVG geometry survives as a picture with an editability warning',async()=>{
 const parsed=await readPptx(zipSync(await fixture()),{allowPartial:true});
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const original=exportHtml(parsed.model).html,match=/<path d="M (-?\d+(?:\.\d+)?) /.exec(original);
 assert.ok(match,'fixture must contain an editable path');
 const editedX=String(Number(match[1])+1),edited=original.replace(match[0],`<path d="M ${editedX} `);
 assert.notEqual(edited,original);
 const input=await readInput({html:edited});
 assert.ok(!input.diagnostics.some(d=>d.severity==='error'),JSON.stringify(input.diagnostics));
 assert.ok(!input.presetVectors.some(entry=>entry.nodeId==='horizontal'));
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const measured=await measureInput(input,runtime);
  assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
  assert.ok(measured.diagnostics.some(d=>d.code==='PPTX_SHAPE_IMAGE_APPROXIMATED'&&d.nodeId==='horizontal'));
  const pptx=await exportPptx(measured);assert.equal(pptx.status,'generated',JSON.stringify(pptx.diagnostics));
  assert.ok(pptx.diagnostics.some(d=>d.code==='PPTX_SHAPE_IMAGE_APPROXIMATED'&&d.nodeId==='horizontal'));
  assert.equal(pptx.objectMap.find(entry=>entry.sourceNodeId==='horizontal')?.support,'picture');
  assert.equal(pptx.objectMap.find(entry=>entry.sourceNodeId==='vertical')?.support,'native-shape');
  const parts=unzipSync(pptx.pptxBytes),svgs=Object.entries(parts).filter(([name])=>/^ppt\/media\/.*\.svg$/.test(name)).map(([,bytes])=>strFromU8(bytes));
  assert.ok(svgs.some(svg=>svg.includes(`<path d="M ${editedX} `)),'PPTX SVG must contain the user-edited path');
 }finally{await runtime.close();}
});
test('unsupported gradient angles and external SVG references are rejected',async()=>{
 const parts=await fixture(),key='ppt/slides/slide1.xml';parts[key]=strToU8(strFromU8(parts[key]).replace('ang="0"','ang="12345"'));
 const parsed=await readPptx(zipSync(parts),{allowPartial:true});assert.equal(parsed.status,'parsed');
 assert.ok(parsed.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='horizontal'));
 const out=exportHtml(parsed.model);assert.equal(out.status,'generated');
 const tampered=out.html.replace(/fill="url\(#[^)]+\)"/,'fill="url(https://example.invalid/gradient)"');assert.notEqual(tampered,out.html);
 assert.ok((await readInput({html:tampered})).diagnostics.some(d=>d.code==='INPUT_INVALID'));
});

test('gradient artwork exported to PowerPoint preserves the lighter linear-RGB midpoint',async()=>{
 const parsed=await readPptx(zipSync(await fixture()),{allowPartial:true});const html=exportHtml(parsed.model).html.replaceAll(/ data-pptx-vector="[^"]*"/g,'');
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html}),runtime);
  const {exportPptx}=await import('../src/html-to-pptx/export.mjs');const out=await exportPptx(measured);assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));
  const parts=unzipSync(out.pptxBytes);const svgs=Object.entries(parts).filter(([name])=>/^ppt\/media\/.*\.svg$/.test(name)).map(([,bytes])=>strFromU8(bytes));
  assert.ok(svgs.some(svg=>/offset="0\.5"[^>]*stop-color="#bc508c"/i.test(svg)),svgs.join('\n'));
 }finally{await runtime.close();}
});
