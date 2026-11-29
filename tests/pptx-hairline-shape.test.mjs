import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {DOMParser} from '@xmldom/xmldom';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

const fill='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
async function fixture(kind,line,{theme=false}={}){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 if(kind==='text')slide.addText('Visible text',{x:1,y:1,w:4,h:2,fontFace:'Arial',fontSize:20,fill:{color:'DDEEFF'},line:{color:'FF0000',width:1},objectName:'subject'});
 else slide.addShape(ppt.ShapeType.rect,{x:1,y:1,w:4,h:2,fill:{color:'DDEEFF'},line:{color:'FF0000',width:1},objectName:'subject'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';let xml=strFromU8(parts[key]);
 const shape=xml.match(/<p:sp>[\s\S]*?<\/p:sp>/)?.[0],old=shape?.match(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/)?.[0];assert.ok(old);
 let changed=shape.replace(old,line);
 if(theme){
  changed=changed.replace('</p:spPr>','</p:spPr><p:style><a:lnRef idx="1"><a:schemeClr val="dk1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="dk1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="dk1"/></a:effectRef></p:style>');
  const themeKey='ppt/theme/theme1.xml',original=strFromU8(parts[themeKey]),updated=original.replace(/(<a:lnStyleLst>\s*<a:ln\s+w=")[^"]+/,'$125400');assert.notEqual(updated,original);parts[themeKey]=strToU8(updated);
 }
 parts[key]=strToU8(xml.replace(shape,changed));return zipSync(parts);
}

test('visible omitted or zero-width outlines remain visible with an explicit approximation warning',async()=>{
 for(const kind of ['text','shape'])for(const line of [`<a:ln>${fill}</a:ln>`,`<a:ln w="0">${fill}</a:ln>`]){
  const result=await readPptx(await fixture(kind,line));assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const node=result.model.slides[0].nodes.find(n=>n.id==='subject');assert.equal(node.style.stroke.toLowerCase(),'#ff0000');assert.equal(node.style.strokeWidth,1);
  const warning=result.diagnostics.find(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'&&d.objectName==='subject');assert.ok(warning,JSON.stringify(result.diagnostics));
  assert.equal(warning.severity,'warning');assert.match(publicDiagnostic(warning).message,/선|테두리/);
 }
});

test('invisible or positive-width outlines and theme-inherited width do not receive hairline approximation',async()=>{
 const cases=[
  {line:'<a:ln w="0"><a:noFill/></a:ln>',width:0},
  {line:'<a:ln w="0"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>',width:0},
  {line:`<a:ln w="12700">${fill}</a:ln>`,width:4/3},
  {line:`<a:ln>${fill}</a:ln>`,width:8/3,theme:true},
 ];
 for(const kind of ['text','shape'])for(const options of cases){
  const result=await readPptx(await fixture(kind,options.line,options));assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const node=result.model.slides[0].nodes.find(n=>n.id==='subject');assert.ok(Math.abs(node.style.strokeWidth-options.width)<1e-9,`${kind} ${options.line}`);
  assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'),`${kind} ${options.line}`);
 }
});

test('a hairline text box and its border stay editable after HTML and PPT export',async()=>{
 const result=await readPptx(await fixture('text',`<a:ln>${fill}</a:ln>`));assert.equal(result.status,'parsed');
 const html=exportHtml(result.model);assert.equal(html.status,'generated');assert.match(html.html,/outline:1px solid #ff0000/i);
 const runtime=await createBrowserRuntime({capture:false});try{
  const output=await exportPptx(await measureInput(await readInput({html:html.html}),runtime));assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
  const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
  const doc=new DOMParser().parseFromString(xml,'application/xml');
  const P='http://schemas.openxmlformats.org/presentationml/2006/main',A='http://schemas.openxmlformats.org/drawingml/2006/main';
  const shapes=[...doc.getElementsByTagNameNS(P,'sp')];
  assert.equal(shapes.length,1,'the source text shape stays one native shape');
  assert.equal(doc.getElementsByTagNameNS(P,'pic').length,0,'the editable shape is not replaced with an image');
  const shape=shapes[0],properties=[...shape.childNodes].find(n=>n.namespaceURI===P&&n.localName==='spPr');
  assert.equal(shape.getElementsByTagNameNS(P,'cNvPr')[0].getAttribute('name'),'subject');
  assert.equal([...shape.getElementsByTagNameNS(A,'t')].map(n=>n.textContent).join(''),'Visible text');
  const fill=[...properties.childNodes].find(n=>n.namespaceURI===A&&n.localName==='solidFill');
  const line=[...properties.childNodes].find(n=>n.namespaceURI===A&&n.localName==='ln');
  assert.equal(fill.getElementsByTagNameNS(A,'srgbClr')[0].getAttribute('val'),'DDEEFF');
  assert.equal(line.getElementsByTagNameNS(A,'srgbClr')[0].getAttribute('val'),'FF0000');
  assert.equal(Number(line.getAttribute('w')),9525,'the 1px approximation becomes a 0.75pt line');
  assert.equal(output.objectMap.find(item=>item.sourceNodeId==='subject')?.support,'native-text');
 }finally{await runtime.close();}
});
