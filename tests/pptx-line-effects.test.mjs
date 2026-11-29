import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {DOMParser} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {parseLineEffects,validLineEffects,applyLineEffects,lineEffectsFilter} from '../src/html-to-pptx/line-effects.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';

const xml='<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:glow rad="63500"><a:schemeClr val="accent1"><a:satMod val="200000"/><a:alpha val="40000"/></a:schemeClr></a:glow><a:innerShdw blurRad="63500" dist="50800" dir="13500000"><a:prstClr val="black"><a:alpha val="50000"/></a:prstClr></a:innerShdw></a:effectLst>';
const read=x=>new DOMParser().parseFromString(x,'application/xml').documentElement;
const parse=x=>parseLineEffects(read(x),key=>key==='accent1'?'#336699':null);

test('only the verified glow and inner-shadow settings are reduced to bounded, explicit RGB values',()=>{
 const effects=parse(xml);assert.deepEqual(effects,{glow:{radius:63500,color:'#0066cc',alpha:40000},innerShadow:{blur:63500,distance:50800,direction:13500000,color:'#000000',alpha:50000}});
 assert.equal(validLineEffects(effects),true);
 for(const source of [xml.replace('200000','-1'),xml.replace('val="black"','val="blue"'),xml.replace('<a:innerShdw','<a:outerShdw').replace('</a:innerShdw>','</a:outerShdw>'),xml.replace('rad="63500"','rad="NaN"'),xml.replace('</a:glow>','<a:extLst/></a:glow>')])assert.equal(parse(source),null);
 assert.equal(validLineEffects({...effects,glow:{...effects.glow,color:'url(https://invalid)'}}),false);
 assert.equal(validLineEffects({...effects,other:'unexpected'}),false);
});

test('PPT output retains native editable line effects and does not use an image',async()=>{
 const effects=parse(xml),p=new PptxGenJS(),s=p.addSlide();s.addShape(p.ShapeType.line,{x:1,y:1,w:3,h:0,line:{color:'000000',width:2.25},objectName:'line'});
 const original=new Uint8Array(await p.write({outputType:'uint8array'})),model={slides:[{nodes:[{id:'line',kind:'line',style:{lineEffects:effects}}]}]},map=[{pptSlideNumber:1,sourceNodeId:'line',pptObjectId:2}];
 const output=applyLineEffects(original,model,map),slide=strFromU8(unzipSync(output)['ppt/slides/slide1.xml']);
 assert.match(slide,/<p:sp>/);assert.doesNotMatch(slide,/<p:pic>/);assert.match(slide,/<a:glow rad="63500">/);assert.match(slide,/<a:srgbClr val="0066CC"><a:alpha val="40000"/);assert.match(slide,/<a:innerShdw blurRad="63500" dist="50800" dir="13500000">/);
 const parsed=await readPptx(output);assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const subject=parsed.model.slides[0].nodes.find(n=>n.id==='line');assert.equal(subject.kind,'line');assert.deepEqual(subject.style.lineEffects,effects);
 const rendered=lineEffectsFilter(effects,'effect-0123456789abcdefabcd',{x1:0,y1:1,x2:100,y2:1,strokeWidth:3});assert.match(rendered,/<feGaussianBlur/);assert.match(rendered,/<feOffset/);assert.doesNotMatch(rendered,/https?:/);
 assert.throws(()=>applyLineEffects(original,{slides:[{nodes:[{id:'line',kind:'line',style:{lineEffects:{...effects,glow:{...effects.glow,color:'red"/><x>'}}}}]}]},map));
});

test('duplicated effect-line geometry or stroke colors remain unsupported',async()=>{
 const effects=parse(xml),p=new PptxGenJS(),s=p.addSlide();s.addShape(p.ShapeType.line,{x:1,y:1,w:3,h:0,line:{color:'000000',width:2.25},objectName:'line'});
 const raw=new Uint8Array(await p.write({outputType:'uint8array'})),model={slides:[{nodes:[{id:'line',kind:'line',style:{lineEffects:effects}}]}]},map=[{pptSlideNumber:1,sourceNodeId:'line',pptObjectId:2}],base=applyLineEffects(raw,model,map),key='ppt/slides/slide1.xml';
 for(const change of [
  s=>s.replace(/(<p:spPr>\s*)(<a:xfrm>[\s\S]*?<\/a:xfrm>)/,'$1$2$2'),
  s=>s.replace(/(<a:prstGeom\b[\s\S]*?<\/a:prstGeom>)/,'$1$1'),
  s=>s.replace(/(<a:ln\b[\s\S]*?<\/a:ln>)/,'$1$1'),
  s=>s.replace('<a:srgbClr val="000000"/>','<a:srgbClr val="000000"/><a:srgbClr val="FFFFFF"/>'),
 ]){
  const parts=unzipSync(base),original=strFromU8(parts[key]),modified=change(original);assert.notEqual(modified,original);parts[key]=strToU8(modified);
  const input=zipSync(parts),strict=await readPptx(input);assert.equal(strict.status,'failed',JSON.stringify(strict.diagnostics));
  const partial=await readPptx(input,{allowPartial:true});assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='line'),JSON.stringify(partial.diagnostics));
 }
});

test('line effects survive HTML and current edits cannot silently restore stale effects',async()=>{
 const effects=parse(xml),p=new PptxGenJS(),s=p.addSlide();s.background={color:'FFFFFF'};s.addShape(p.ShapeType.line,{x:1,y:1,w:3,h:0,line:{color:'000000',width:2.25},objectName:'line'});
 const raw=new Uint8Array(await p.write({outputType:'uint8array'})),model={slides:[{nodes:[{id:'line',kind:'line',style:{lineEffects:effects}}]}]},map=[{pptSlideNumber:1,sourceNodeId:'line',pptObjectId:2}],parsed=await readPptx(applyLineEffects(raw,model,map));
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const html=exportHtml(parsed.model).html;assert.match(html,/data-pptx-line-effects=/);
 const runtime=await createBrowserRuntime({capture:false});try{
  const convert=async source=>exportPptx(await measureInput(await readInput({html:source}),runtime));
  const input=await readInput({html});assert.equal(input.lineEffects.length,1,JSON.stringify(input.diagnostics));
  const measured=await measureInput(input,runtime),line=measured.model.slides[0].nodes.find(n=>n.id==='line');assert.deepEqual(line.style.lineEffects,effects,JSON.stringify(measured.diagnostics));
  const output=await exportPptx(measured);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));assert.equal(output.objectMap.find(o=>o.sourceNodeId==='line').support,'native-shape');
  const generated=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);assert.match(generated,/<a:glow rad="63500">/);assert.match(generated,/<a:innerShdw blurRad="63500"/);assert.doesNotMatch(generated,/<p:pic>/);
  const edited=html.replace('stroke:#000000','stroke:#ff0000');assert.notEqual(edited,html);const colored=await convert(edited);assert.equal(colored.status,'generated',JSON.stringify(colored.diagnostics));
  const coloredXml=strFromU8(unzipSync(colored.pptxBytes)['ppt/slides/slide1.xml']);assert.match(coloredXml,/<a:srgbClr val="FF0000"/);assert.match(coloredXml,/<a:glow\b/);
  const removed=html.replace(/ filter="url\(#effect-[a-f\d]+\)"/,'');assert.notEqual(removed,html);const removedInput=await measureInput(await readInput({html:removed}),runtime);assert.ok(!removedInput.model.slides[0].nodes.find(n=>n.id==='line').style.lineEffects);const without=await exportPptx(removedInput);assert.equal(without.status,'generated',JSON.stringify(without.diagnostics));
  const withoutXml=strFromU8(unzipSync(without.pptxBytes)['ppt/slides/slide1.xml']);assert.doesNotMatch(withoutXml,/<a:glow\b/);assert.doesNotMatch(withoutXml,/<a:innerShdw\b/);
  const changed=html.replace('result="glowBlur"','result="different"');assert.notEqual(changed,html);const bad=await convert(changed);assert.equal(bad.status,'failed');assert.ok(bad.diagnostics.some(d=>d.code==='PRESERVED_PREVIEW_CHANGED'));
  const tampered=html.replace('flood-opacity="0.4"','flood-opacity="0.9"');assert.notEqual(tampered,html);assert.ok((await readInput({html:tampered})).diagnostics.some(d=>d.code==='PRESERVED_PREVIEW_CHANGED'));
  const styled=html.replace('</style>','feFlood { flood-opacity: 0.9 !important; }</style>');const altered=await measureInput(await readInput({html:styled}),runtime);assert.ok(altered.diagnostics.some(d=>d.code==='PRESERVED_PREVIEW_CHANGED'));
  const css=html.replace('</head>','<style>feFlood{flood-color:red!important}</style></head>');assert.notEqual(css,html);const cssBad=await convert(css);assert.equal(cssBad.status,'failed');assert.ok(cssBad.diagnostics.some(d=>d.code==='PRESERVED_PREVIEW_CHANGED'));
 }finally{await runtime.close();}
});
