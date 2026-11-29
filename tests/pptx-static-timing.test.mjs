import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';

test('supported slide transitions survive strict conversion while static HTML explains the limitation',async()=>{
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 slide.addText('Visible content',{x:1,y:1,w:4,h:1,fontFace:'Arial',fontSize:18});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
 const xml=strFromU8(parts[key]);parts[key]=strToU8(xml.replace('</p:sld>','<p:transition><p:fade/></p:transition></p:sld>'));assert.notEqual(xml,strFromU8(parts[key]));
 const result=await readPptx(zipSync(parts));assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
 assert.match(exportHtml(result.model).html,/Visible content/);assert.doesNotMatch(exportHtml(result.model).html,/data-placeholder-marker/);
 const warning=result.diagnostics.find(d=>d.code==='PPTX_TRANSITION_NATIVE_PRESERVED');assert.equal(warning?.severity,'warning');
 assert.match(publicDiagnostic(warning).message,/화면 전환/);
 const html=exportHtml(result.model).html;assert.match(html,/data-pptx-transition/);assert.doesNotMatch(html,/data-animation-omitted/);
 const runtime=await createBrowserRuntime({capture:false});try{
  const measured=await measureInput(await readInput({html}),runtime);
  assert.ok(measured.diagnostics.some(d=>d.code==='PPTX_TRANSITION_NATIVE_PRESERVED'&&d.severity==='warning'));
 }finally{await runtime.close();}
});

test('object animations remain blocked unless the user explicitly allows partial conversion',async()=>{
 const ppt=new PptxGenJS();ppt.addSlide();const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
 parts[key]=strToU8(strFromU8(parts[key]).replace('</p:sld>','<p:timing><p:tnLst/></p:timing></p:sld>'));
 assert.equal((await readPptx(zipSync(parts))).status,'failed');
 const result=await readPptx(zipSync(parts),{allowPartial:true});assert.equal(result.status,'parsed');
 assert.ok(result.diagnostics.some(d=>d.code==='PPTX_ANIMATION_OMITTED'));
});
