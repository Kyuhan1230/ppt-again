import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {DOMParser} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

async function fixture(mode='hairline'){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 slide.addShape(ppt.ShapeType.rightArrow,{x:1,y:1,w:4,h:2,fill:{color:'DDEEFF'},line:{color:'FF0000',width:1},objectName:'arrow'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';let xml=strFromU8(parts[key]);
 const shape=xml.match(/<p:sp>[\s\S]*?<\/p:sp>/)?.[0],line=shape?.match(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/)?.[0];assert.ok(line);
 const transparent=mode.startsWith('transparent');
 let changed=shape.replace(line,mode==='nofill'?'<a:ln w="0"><a:noFill/></a:ln>':transparent?`<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/>${mode==='transparent-later'?'<a:alphaOff val="100000"/>':''}</a:srgbClr></a:solidFill><a:prstDash val="solid"/>${mode==='transparent-effect'?'<a:effectLst><a:outerShdw/></a:effectLst>':''}</a:ln>`:line.replace('w="12700"',`w="${mode==='positive'?12700:0}"`));
 if(['adjusted','bad-adjustment'].includes(mode)){
  const old='<a:prstGeom prst="rightArrow"><a:avLst></a:avLst></a:prstGeom>';
  const value=mode==='adjusted'?'val 34830':'*/ 1 2 3';
  assert.ok(changed.includes(old));changed=changed.replace(old,`<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="${value}"/><a:gd name="adj2" fmla="val 72450"/></a:avLst></a:prstGeom>`);
 }
 if(mode==='dash')changed=changed.replace('<a:prstDash val="solid"/>','<a:prstDash val="dash"/>');
 if(mode==='effect')changed=changed.replace('</p:spPr>','<a:effectLst><a:outerShdw/></a:effectLst></p:spPr>');
 if(mode==='gradient')changed=changed.replace('<a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill>','<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="DDEEFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="AABBCC"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/><a:tileRect/></a:gradFill>');
 if(mode!=='positive')assert.notEqual(changed,shape,mode);parts[key]=strToU8(xml.replace(shape,changed));return zipSync(parts);
}

test('solid arrows with colored zero-width outlines remain editable vectors and report approximation',async()=>{
 for(const mode of ['hairline','adjusted']){
  const result=await readPptx(await fixture(mode),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const arrow=result.model.slides[0].nodes.find(n=>n.id==='arrow'),vector=arrow?.content.editableVector;
  assert.equal(vector.shape,'rightArrow');assert.equal(vector.stroke,'#ff0000');assert.equal(vector.strokeWidth,1);
  if(mode==='adjusted'){assert.equal(vector.adj1,34830);assert.equal(vector.adj2,72450);}
  const warning=result.diagnostics.find(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'&&d.objectName==='arrow');assert.ok(warning);assert.match(publicDiagnostic(warning).message,/선|테두리/);
  assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'));
 }
});

test('no-fill, transparent and positive-width arrows do not receive hairline approximation',async()=>{
 for(const [mode,stroke,width] of [['nofill','none',0],['transparent','none',0],['positive','#ff0000',4/3]]){
  const result=await readPptx(await fixture(mode),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const vector=result.model.slides[0].nodes.find(n=>n.id==='arrow')?.content.editableVector;assert.equal(vector.stroke,stroke);assert.ok(Math.abs(vector.strokeWidth-width)<1e-9);
  assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'));
 }
});

test('gradient or unsupported arrow appearance is not silently approximated',async()=>{
 for(const mode of ['gradient','dash','effect','bad-adjustment','transparent-later','transparent-effect']){
  const result=await readPptx(await fixture(mode),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'),mode);
 }
});

test('an edited hairline arrow returns as a native PPT shape with its outline and adjustments',async()=>{
 const parsed=await readPptx(await fixture('adjusted'),{allowPartial:true});assert.equal(parsed.status,'parsed');
 const output=exportHtml(parsed.model);assert.equal(output.status,'generated');
 const html=output.html.replace('fill="#ddeeff"','fill="#123456"');assert.notEqual(html,output.html);
 const runtime=await createBrowserRuntime({capture:false});try{
  const result=await exportPptx(await measureInput(await readInput({html}),runtime));assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const xml=strFromU8(unzipSync(result.pptxBytes)['ppt/slides/slide1.xml']),doc=new DOMParser().parseFromString(xml,'application/xml');
  const shapes=[...doc.getElementsByTagNameNS('*','sp')],arrow=shapes.find(s=>s.getElementsByTagNameNS('*','cNvPr')[0]?.getAttribute('name')==='arrow');
  assert.ok(arrow);assert.equal(arrow.getElementsByTagNameNS('*','prstGeom')[0].getAttribute('prst'),'rightArrow');
  assert.ok(arrow.getElementsByTagNameNS('*','srgbClr').length);assert.match(xml,/123456/i);assert.match(xml,/FF0000/i);
  const line=arrow.getElementsByTagNameNS('*','ln')[0];assert.ok(Number(line.getAttribute('w'))>0);
  const guides=[...arrow.getElementsByTagNameNS('*','gd')];assert.ok(guides.some(g=>g.getAttribute('name')==='adj1'&&g.getAttribute('fmla')==='val 34830'));
 }finally{await runtime.close();}
});
