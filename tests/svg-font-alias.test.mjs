import test,{before,after} from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import {createHash} from 'node:crypto';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {inspectPptxIndependently} from './inspect-pptx.mjs';
import {identifyFontMappings} from '../src/html-to-pptx/font-profiles.mjs';

const faces=[
  [400,'Pretendard-Regular.otf','3ffbacde6ab8411f1d2db54bb9b1f0b3ee2a738932033722cf0388c06aed1c93','Pretendard Regular','Pretendard',false],
  [600,'Pretendard-SemiBold.otf','c89bc43027dc7cde5726e96223376f8eec09302b2fc1f8147fd5b57cfc376118','Pretendard SemiBold','Pretendard SemiBold',false],
  [700,'Pretendard-Bold.otf','2e91915fab54df71cc9598ebf608b2bdb54c6fe3c066ac61dff0bc44fca71cc7','Pretendard Bold','Pretendard',true],
];
const hasVerifiedFile=([,name,hash])=>[process.env.SystemRoot&&path.join(process.env.SystemRoot,'Fonts'),process.env.LOCALAPPDATA&&path.join(process.env.LOCALAPPDATA,'Microsoft','Windows','Fonts')].filter(Boolean).some(dir=>{
  try{return createHash('sha256').update(fs.readFileSync(path.join(dir,name))).digest('hex')===hash;}catch{return false;}
});
let runtime,probes;
before(async()=>{
  runtime=await createBrowserRuntime({capture:false});
  const session=await runtime.render(await readInput({html:'<svg viewBox="0 0 800 600"></svg>'}));
  try{probes=await session.page.evaluate(async names=>{
    const out={};for(const name of names){try{await new FontFace('__test_font',`local(${JSON.stringify(name)})`).load();out[name]=true;}catch{out[name]=false;}}return out;
  },['Pretendard',...faces.map(f=>f[3])]);}finally{await session.context.close();}
});
after(async()=>runtime?.close());
const text=(weight,style='normal')=>`<text x="20" y="50" font-family="Pretendard" font-size="20" font-weight="${weight}" font-style="${style}">Editable text</text>`;
const standalone=body=>`<svg viewBox="0 0 800 600">${body}</svg>`;
const mixed=body=>`<section data-slide style="width:800px;height:600px"><svg width="400" height="200" viewBox="0 0 400 200">${body}</svg></section>`;
const requireAlias=(t,required)=>{
  if(probes.Pretendard||required.some(face=>!hasVerifiedFile(face)||!probes[face[3]])){
    t.skip('Requires this exact verified local font set and a browser that cannot resolve its family name directly');return false;
  }
  return true;
};

test('verified installed SVG face aliases resolve each used weight and export its native face',async t=>{
  if(!requireAlias(t,faces))return;
  for(const [weight,,,,pptFamily,pptBold] of faces){
    const input=await readInput({html:standalone(text(weight))});
    const measured=await measureInput(input,runtime),exported=await exportPptx(measured);
    assert.equal(exported.status,'generated',`${weight}: ${JSON.stringify(exported.diagnostics)}`);
    const mapping=exported.profile.fontMappings.find(m=>m.sourceFamily==='Pretendard'&&m.sourceWeight===weight);
    assert.equal(mapping?.nativeFamily,pptFamily);
    assert.equal(mapping?.nativeBold,pptBold);
    const audit=await inspectPptxIndependently(exported.pptxBytes);
    assert.equal(audit.nativeTextCount,1);
    const run=audit.slides[0].objects.find(object=>object.kind==='text').runs[0];
    assert.equal(run.font,pptFamily);assert.equal(run.bold,pptBold);
  }
});

test('mixed SVG exports a verified semibold face without replacing it with bold',async t=>{
  if(!requireAlias(t,[faces[1]]))return;
  const measured=await measureInput(await readInput({html:mixed(text(600))}),runtime);
  const exported=await exportPptx(measured);
  assert.equal(exported.status,'generated',JSON.stringify(exported.diagnostics));
  const audit=await inspectPptxIndependently(exported.pptxBytes);
  const run=audit.slides[0].objects.find(object=>object.kind==='text').runs[0];
  assert.equal(run.font,'Pretendard SemiBold');assert.equal(run.bold,false);
});

test('mixed SVG checks each face even after an earlier available regular run',async t=>{
  if(!requireAlias(t,[faces[0]]))return;
  const regular=await measureInput(await readInput({html:mixed(text(400))}),runtime);
  assert.ok(!regular.diagnostics.some(d=>d.code==='FONT_UNAVAILABLE'),JSON.stringify(regular.diagnostics));
  const missingWeight=await measureInput(await readInput({html:mixed(text(400)+text(900))}),runtime);
  assert.ok(missingWeight.diagnostics.some(d=>d.code==='FONT_UNAVAILABLE'),JSON.stringify(missingWeight.diagnostics));
  const missingItalic=await measureInput(await readInput({html:mixed(text(400)+text(400,'italic'))}),runtime);
  assert.ok(missingItalic.diagnostics.some(d=>d.code==='FONT_UNAVAILABLE'),JSON.stringify(missingItalic.diagnostics));
});

test('SVG text with an uninstalled family remains unavailable',async()=>{
  const html=standalone('<text x="20" y="50" font-family="MissingFamilySvgTest_942845" font-size="20">Editable text</text>');
  const measured=await measureInput(await readInput({html}),runtime);
  assert.ok(measured.diagnostics.some(d=>d.code==='FONT_UNAVAILABLE'),JSON.stringify(measured.diagnostics));
});

test('verified webfont bold mapping names the PowerPoint family and bold face',t=>{
 if(!hasVerifiedFile(faces[2])){t.skip('Requires the exact verified installed Bold face');return;}
 const sha256='9599f12fd42fc0bce1cd50b47a0c022e108d7aa64dd0d1bb0ed44f3282d900b4';
 const input={fontFaces:[{family:'Synthetic Source',css:'url(font.woff2)',assetIds:['font'],hasLocal:false}],assetRefs:[{usage:'font',url:'font.woff2',assetId:'font'}],assets:[{id:'font',sha256}]};
 const bold=identifyFontMappings(input).find(m=>m.sourceWeight===700);
 assert.equal(bold?.nativeFamily,'Pretendard');assert.equal(bold.nativeBold,true);
});
