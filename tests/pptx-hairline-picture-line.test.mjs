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
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

const png='iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAF0lEQVR4nGP4z8Dwn+E/QwMjmP7P8B8APeIHeyMDVGUAAAAASUVORK5CYII=';
const red='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
async function fixture(kind,line,{theme=false}={}){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 if(kind==='picture')slide.addImage({data:`data:image/png;base64,${png}`,x:1,y:1,w:2,h:1,objectName:'subject'});
 else slide.addShape(ppt.ShapeType.line,{x:1,y:1,w:2,h:1,line:{color:'FF0000',width:1},objectName:'subject'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';let xml=strFromU8(parts[key]);
 const tag=kind==='picture'?'pic':'sp',shape=xml.match(new RegExp(`<p:${tag}>[\\s\\S]*?<\\/p:${tag}>`))?.[0];assert.ok(shape);
 let changed=kind==='picture'?shape.replace('</p:spPr>',`${line}</p:spPr>`):shape.replace(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/,line);
 if(theme){
  changed=changed.replace('</p:spPr>','</p:spPr><p:style><a:lnRef idx="1"><a:schemeClr val="dk1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="dk1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="dk1"/></a:effectRef></p:style>');
  const themeKey='ppt/theme/theme1.xml',original=strFromU8(parts[themeKey]),updated=original.replace(/(<a:lnStyleLst>\s*<a:ln\s+w=")[^"]+/,'$125400');assert.notEqual(updated,original);parts[themeKey]=strToU8(updated);
 }
 assert.notEqual(changed,shape);parts[key]=strToU8(xml.replace(shape,changed));return zipSync(parts);
}

test('visible picture borders and lines with omitted or zero widths receive a visible approximation and warning',async()=>{
 for(const kind of ['picture','line'])for(const line of [`<a:ln>${red}</a:ln>`,`<a:ln w="0">${red}</a:ln>`]){
  const result=await readPptx(await fixture(kind,line));assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const target=kind==='picture'?'subject::outline':'subject',node=result.model.slides[0].nodes.find(n=>n.id===target);
  assert.equal(node?.style.stroke.toLowerCase(),'#ff0000');assert.equal(node.style.strokeWidth,1);
  const warning=result.diagnostics.find(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'&&d.objectName==='subject');assert.ok(warning,JSON.stringify(result.diagnostics));
  assert.match(publicDiagnostic(warning).message,/선|테두리/);
 }
});

test('transparent, absent and inherited or positive width picture and line outlines keep their meaning',async()=>{
 const cases=[
  {line:'<a:ln w="0"><a:noFill/></a:ln>',width:0},
  {line:'<a:ln w="0"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>',width:0},
  {line:`<a:ln w="12700">${red}</a:ln>`,width:4/3},
  {line:`<a:ln>${red}</a:ln>`,width:8/3,theme:true},
 ];
 for(const kind of ['picture','line'])for(const options of cases){
  const result=await readPptx(await fixture(kind,options.line,options));assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const target=kind==='picture'?'subject::outline':'subject',node=result.model.slides[0].nodes.find(n=>n.id===target);
  if(kind==='picture'&&options.width===0)assert.equal(node,undefined);
  else assert.ok(Math.abs(node.style.strokeWidth-options.width)<1e-9,`${kind} ${options.line}`);
  assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'),`${kind} ${options.line}`);
 }
});

test('complex zero-width outlines do not silently become plain lines',async()=>{
 const line=`<a:ln w="0">${red}<a:prstDash val="dash"/></a:ln>`;
 for(const kind of ['picture','line']){
  const bytes=await fixture(kind,line);assert.equal((await readPptx(bytes)).status,'failed',kind);
  const partial=await readPptx(bytes,{allowPartial:true});assert.equal(partial.status,'parsed');
  assert.ok(partial.diagnostics.some(d=>d.objectName==='subject'&&['PPTX_OBJECT_PLACEHOLDER','PPTX_IMAGE_APPEARANCE_APPROXIMATED'].includes(d.code)),kind);
  assert.ok(!partial.diagnostics.some(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'),kind);
 }
});

test('an unsupported picture on an earlier slide cannot suppress a later same-named border',async()=>{
 const ppt=new PptxGenJS();
 for(let i=0;i<2;i++)ppt.addSlide().addImage({data:`data:image/png;base64,${png}`,x:1,y:1,w:2,h:1,objectName:'subject'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),first='ppt/slides/slide1.xml',second='ppt/slides/slide2.xml';
 const firstXml=strFromU8(parts[first]),secondXml=strFromU8(parts[second]);
 const flipped=firstXml.replace(/(<p:spPr>\s*)<a:xfrm>/,'$1<a:xfrm flipH="1">');assert.notEqual(flipped,firstXml);parts[first]=strToU8(flipped);
 const outlined=secondXml.replace('</p:spPr>',`<a:ln w="0">${red}</a:ln></p:spPr>`);assert.notEqual(outlined,secondXml);parts[second]=strToU8(outlined);
 const result=await readPptx(zipSync(parts),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 assert.ok(result.diagnostics.some(d=>d.slideNumber===1&&d.objectName==='subject'&&d.code==='PPTX_OBJECT_PLACEHOLDER'));
 const outline=result.model.slides[1].nodes.find(n=>n.id==='subject::outline');assert.equal(outline?.style.strokeWidth,1);
 assert.ok(result.diagnostics.some(d=>d.slideNumber===2&&d.objectName==='subject'&&d.code==='PPTX_HAIRLINE_APPROXIMATED'));
});

test('an unsupported object on an earlier slide cannot suppress a later same-named arrowhead',async()=>{
 const ppt=new PptxGenJS();
 for(let i=0;i<2;i++)ppt.addSlide().addShape(ppt.ShapeType.line,{x:1,y:1,w:2,h:1,line:{color:'FF0000',width:1},objectName:'subject'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),first='ppt/slides/slide1.xml',second='ppt/slides/slide2.xml';
 const firstXml=strFromU8(parts[first]),secondXml=strFromU8(parts[second]);
 const rotated=firstXml.replace(/(<p:spPr>\s*)<a:xfrm>/,'$1<a:xfrm rot="1800000">');assert.notEqual(rotated,firstXml);parts[first]=strToU8(rotated);
 const arrow=secondXml.replace('</a:ln>','<a:tailEnd type="triangle" w="sm" len="sm"/></a:ln>');assert.notEqual(arrow,secondXml);parts[second]=strToU8(arrow);
 const result=await readPptx(zipSync(parts),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 assert.ok(result.diagnostics.some(d=>d.slideNumber===1&&d.objectName==='subject'&&d.code==='PPTX_OBJECT_PLACEHOLDER'));
 const nodes=result.model.slides[1].nodes,line=nodes.find(n=>n.id==='subject');assert.equal(line?.kind,'line');
 assert.equal(line.style.endArrowType,'triangle');assert.deepEqual(line.style.triangleEnds,{end:{width:'sm',length:'sm'}});
 assert.ok(Math.abs(line.style.strokeWidth-4/3)<1e-9);assert.deepEqual(line.style.endpoints,{start:{x:96,y:96},end:{x:288,y:192}});
 assert.ok(!nodes.some(n=>n.id==='subject::arrow-tail'));
 assert.ok(!result.diagnostics.some(d=>d.slideNumber===2&&d.objectName==='subject'&&d.code==='PPTX_OBJECT_PLACEHOLDER'));
});

test('approximated picture borders and lines stay editable after HTML and PPT export',async()=>{
 const runtime=await createBrowserRuntime({capture:false});try{
  for(const kind of ['picture','line']){
   const parsed=await readPptx(await fixture(kind,`<a:ln w="0">${red}</a:ln>`));assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
   const html=exportHtml(parsed.model);assert.equal(html.status,'generated');
   const output=await exportPptx(await measureInput(await readInput({html:html.html}),runtime));assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
   const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);assert.match(xml,/FF0000/i);assert.match(xml,/<a:ln w="[1-9]\d*"/);
   if(kind==='picture'){assert.match(xml,/<p:pic>/);assert.match(xml,/name="subject::outline"/);}
   else assert.match(xml,/name="subject"/);
  }
 }finally{await runtime.close();}
});
