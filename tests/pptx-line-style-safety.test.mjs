import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {applyLineEffects} from '../src/html-to-pptx/line-effects.mjs';

async function makeHtml(effect){
 const p=new PptxGenJS(),s=p.addSlide();s.background={color:'FFFFFF'};
 s.addShape(p.ShapeType.line,{x:1,y:1,w:3,h:0,line:{color:'000000',width:2.25,...(effect?{}:{beginArrowType:'arrow',endArrowType:'arrow'})},objectName:'subject'});
 let bytes=new Uint8Array(await p.write({outputType:'uint8array'}));
 if(effect){const lineEffects={glow:{radius:63500,color:'#1465f4',alpha:40000},innerShadow:{blur:63500,distance:50800,direction:13500000,color:'#000000',alpha:50000}};bytes=applyLineEffects(bytes,{slides:[{nodes:[{id:'subject',kind:'line',style:{lineEffects}}]}]},[{pptSlideNumber:1,sourceNodeId:'subject',pptObjectId:2}]);}
 const parsed=await readPptx(bytes);assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));return exportHtml(parsed.model).html;
}

test('SVG line opacity, cap, and vector effects cannot disappear during PowerPoint export',async()=>{
 const runtime=await createBrowserRuntime({capture:false});try{
  for(const effect of [false,true]){
   const html=await makeHtml(effect);
   const baseline=await exportPptx(await measureInput(await readInput({html}),runtime));assert.equal(baseline.status,'generated',JSON.stringify(baseline.diagnostics));
   for(const declaration of ['opacity:0.5;','stroke-opacity:0.5;','stroke-linecap:round;','vector-effect:non-scaling-stroke;','transform:translateX(10px);','visibility:hidden;','display:none;','mix-blend-mode:multiply;','mask-image:linear-gradient(black,transparent);','clip-path:inset(10%);','rotate:10deg;','scale:2;','translate:10px;']){
    const changed=html.replace('stroke:#000000;',`stroke:#000000;${declaration}`);assert.notEqual(changed,html);
    const result=await exportPptx(await measureInput(await readInput({html:changed}),runtime));
    assert.equal(result.status,'failed',`${effect?'effect':'arrow'} ${declaration}: ${JSON.stringify(result.diagnostics)}`);
   }
   for(const declaration of ['opacity:0.5;','transform:translateX(10px);','filter:blur(2px);','clip-path:inset(10%);','mix-blend-mode:multiply;','mask-image:linear-gradient(black,transparent);','margin:5px;','padding:5px;','border:2px solid red;','position:relative;','display:inline;','visibility:hidden;','box-shadow:0 0 5px blue;','contain:paint;','zoom:2;']){
    const changed=html.replace('overflow:visible;display:block','overflow:visible;display:block;'+declaration);assert.notEqual(changed,html);
    const result=await exportPptx(await measureInput(await readInput({html:changed}),runtime));
    assert.equal(result.status,'failed',`${effect?'effect':'arrow'} SVG ${declaration}: ${JSON.stringify(result.diagnostics)}`);
   }
   const viewBox=html.replace('<svg xmlns=','<svg viewBox="0 0 2 2" xmlns=');assert.notEqual(viewBox,html);
   const viewBoxResult=await exportPptx(await measureInput(await readInput({html:viewBox}),runtime));assert.equal(viewBoxResult.status,'failed',JSON.stringify(viewBoxResult.diagnostics));
   if(effect){
    const changed=html.replace(/(data-source-id="subject"[^>]*style="[^"]*opacity:)1;/,(_,prefix)=>prefix+'0.5;');assert.notEqual(changed,html);
    const result=await exportPptx(await measureInput(await readInput({html:changed}),runtime));assert.equal(result.status,'failed',JSON.stringify(result.diagnostics));
   }
  }
 }finally{await runtime.close();}
});

test('CSS changes to visible arrowhead paths cannot be silently ignored',async()=>{
 const runtime=await createBrowserRuntime({capture:false});try{
  const html=await makeHtml(false);
  const baseline=await exportPptx(await measureInput(await readInput({html}),runtime));assert.equal(baseline.status,'generated',JSON.stringify(baseline.diagnostics));
  for(const declaration of ['stroke-width:3!important','stroke-opacity:.5!important','stroke-linecap:round!important','stroke-linejoin:round!important']){
   const changed=html.replace('</head>',`<style>marker path{${declaration}}</style></head>`);assert.notEqual(changed,html);
   const result=await exportPptx(await measureInput(await readInput({html:changed}),runtime));
   assert.equal(result.status,'failed',`${declaration}: ${JSON.stringify(result.diagnostics)}`);
  }
 }finally{await runtime.close();}
});
