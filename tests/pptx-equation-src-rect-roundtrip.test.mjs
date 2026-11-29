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

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg==','base64');
async function fixture(){
 const ppt=new PptxGenJS();ppt.addSlide().addImage({data:'data:image/png;base64,'+png.toString('base64'),x:1,y:2,w:3,h:1});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml',xml=strFromU8(parts[key]);
 const pic=xml.match(/<p:pic>[\s\S]*?<\/p:pic>/)?.[0],xfrm=pic?.match(/<a:xfrm>[\s\S]*?<\/a:xfrm>/)?.[0],rid=pic?.match(/r:embed="([^"]+)"/)?.[1];assert.ok(pic&&xfrm&&rid);
 const nv='<p:nvSpPr><p:cNvPr id="2" name="cropped equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>';
 const math='<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:f><m:num><m:r><a:rPr><a:latin typeface="+mn-ea"/></a:rPr><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></a14:m></a:p></p:txBody>';
 const alt=`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><mc:Choice Requires="a14"><p:sp>${nv}<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>${math}</p:sp></mc:Choice><mc:Fallback><p:sp>${nv}<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect l="-146" t="-275"/></a:stretch></a:blipFill></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>`;
 parts[key]=strToU8(xml.replace(pic,alt));return zipSync(parts);
}

test('a cropped native equation can be imported again after PPTX to HTML to PPTX',async()=>{
 const first=await readPptx(await fixture(),{allowPartial:true});
 assert.equal(first.status,'parsed',JSON.stringify(first.diagnostics));
 const initial=first.model.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='equation');assert.ok(initial);
 assert.deepEqual(initial.content.crop,{left:146,top:274,right:0,bottom:0});
 assert.ok(initial.content.preservedNative.payload.themeDependencies.includes('font:+mn-ea'));
 const html=exportHtml(first.model);assert.equal(html.status,'generated',JSON.stringify(html.diagnostics));
 const runtime=await createBrowserRuntime({capture:false});let ppt;
 try{const measured=await measureInput(await readInput({html:html.html}),runtime);ppt=await exportPptx(measured);assert.equal(ppt.status,'generated',JSON.stringify(ppt.diagnostics));}finally{await runtime.close();}
 const slide=strFromU8(unzipSync(ppt.pptxBytes)['ppt/slides/slide1.xml']);
 assert.match(slide,/<a:srcRect[^>]*l="146"[^>]*t="274"/);assert.match(slide,/<m:f>/);
 let renderCalls=0;
 const second=await readPptx(ppt.pptxBytes,{allowPartial:true},{renderEquationImages:async()=>{renderCalls++;throw Error('must reuse validated picture');}});
 assert.equal(second.status,'parsed',JSON.stringify(second.diagnostics));assert.equal(renderCalls,0);
 assert.ok(!second.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'));
 const image=second.model.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='equation');assert.ok(image);
 assert.deepEqual(image.content.crop,{left:146,top:274,right:0,bottom:0});
 assert.equal(image.content.preservedNative.payload.mathCount,1);assert.match(image.content.preservedNative.payload.txBodyXml,/<m:f>/);
 const secondHtml=exportHtml(second.model);assert.equal(secondHtml.status,'generated',JSON.stringify(secondHtml.diagnostics));
 assert.match(secondHtml.html,/data-pptx-preserved=/);assert.doesNotMatch(secondHtml.html,/data-placeholder-marker/);
});

test('the parser rejects malformed or duplicated source and fill rectangles',async()=>{
 const original=unzipSync(await fixture()),key='ppt/slides/slide1.xml',xml=strFromU8(original[key]);
 const srcCases=['<a:srcRect l="-1"/>','<a:srcRect l="50000" r="50000"/>','<a:srcRect l=""/>','<a:srcRect other="1"/>','<a:srcRect l="1"/><a:srcRect r="2"/>'];
 for(const src of srcCases){
  const parts={...original},altered=xml.replace('<a:stretch>',`${src}<a:stretch>`);assert.notEqual(altered,xml);
  parts[key]=strToU8(altered);const result=await readPptx(zipSync(parts),{allowPartial:true});
  assert.equal(result.status,'failed',src);assert.ok(result.diagnostics.some(d=>d.blocking),src);
 }
 const parts={...original},changed=xml.replace('<a:fillRect l="-146" t="-275"/>','<a:fillRect l="-146" t="-275"/><a:fillRect/>');assert.notEqual(changed,xml);
 parts[key]=strToU8(changed);const result=await readPptx(zipSync(parts),{allowPartial:true});
 assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(d=>d.blocking));
});
