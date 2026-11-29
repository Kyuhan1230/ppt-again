import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {parse,serialize} from 'parse5';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const children=(node,name)=>[...(node?.childNodes??[])].filter(item=>item.nodeType===1&&item.localName===name);
const child=(node,name)=>children(node,name)[0];
const all=(node,name)=>[...node.getElementsByTagNameNS('*',name)];
function object(doc,name){
  const properties=all(doc,'cNvPr').find(item=>item.getAttribute('name')===name);
  assert.ok(properties,`Missing object ${name}`);
  return properties.parentNode.parentNode;
}
function body(doc,name){const item=object(doc,name);return child(item,'txBody')??all(item,'txBody')[0];}
function properties(paragraph){return child(paragraph,'pPr');}
function setListBreak(doc,body,value){
  const list=child(body,'lstStyle'),level=doc.createElementNS(A,'a:lvl1pPr');
  level.setAttribute('latinLnBrk',value);list.appendChild(level);
}
function readFlags(bytes,name){
  const doc=new DOMParser().parseFromString(strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']),'application/xml');
  return children(body(doc,name),'p').map(p=>properties(p)?.getAttribute('latinLnBrk')??'');
}
async function fixture(){
  const ppt=new PptxGenJS(),slide=ppt.addSlide();
  slide.addText('한글 words follow here',{x:1,y:.4,w:4,h:.5,fontFace:'Arial',fontSize:14,objectName:'single'});
  slide.addText([{text:'First 한글 words',options:{breakLine:true}},{text:'Second 한글 words'}],{x:1,y:1.2,w:4,h:1,fontFace:'Arial',fontSize:14,objectName:'mixed'});
  slide.addTable([['Cell 한글 words']],{x:1,y:2.6,w:4,h:1,fontFace:'Arial',fontSize:14,objectName:'table'});
  slide.addTable([['One 한글\nTwo 한글']],{x:5,y:2.6,w:4,h:1,fontFace:'Arial',fontSize:14,objectName:'mixed-table'});
  slide.addTable([['Global default table']],{x:1,y:4,w:3,h:.6,fontFace:'Arial',fontSize:14,objectName:'global-table'});
  slide.addTable([['Explicit table']],{x:5,y:4,w:3,h:.6,fontFace:'Arial',fontSize:14,objectName:'explicit-table'});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
  const doc=new DOMParser().parseFromString(strFromU8(parts[key]),'application/xml');
  for(const name of ['single','mixed','table','mixed-table'])setListBreak(doc,body(doc,name),'1');
  const paragraphs=children(body(doc,'mixed'),'p');assert.equal(paragraphs.length,2);
  properties(paragraphs[0]).setAttribute('latinLnBrk','0');
  const tableParagraphs=children(body(doc,'mixed-table'),'p');assert.equal(tableParagraphs.length,2);
  properties(tableParagraphs[0]).setAttribute('latinLnBrk','0');
  properties(children(body(doc,'explicit-table'),'p')[0]).setAttribute('latinLnBrk','1');
  parts[key]=strToU8(new XMLSerializer().serializeToString(doc));
  const presentationKey='ppt/presentation.xml',presentation=new DOMParser().parseFromString(strFromU8(parts[presentationKey]),'application/xml');
  const defaultLevel=child(child(presentation.documentElement,'defaultTextStyle'),'lvl1pPr');assert.ok(defaultLevel);
  defaultLevel.setAttribute('latinLnBrk','1');parts[presentationKey]=strToU8(new XMLSerializer().serializeToString(presentation));
  const masterKey='ppt/slideMasters/slideMaster1.xml',master=new DOMParser().parseFromString(strFromU8(parts[masterKey]),'application/xml');
  for(const element of all(master,'*'))if(/^lvl\d+pPr$|^defPPr$/.test(element.localName))element.removeAttribute('latinLnBrk');
  parts[masterKey]=strToU8(new XMLSerializer().serializeToString(master));
  return zipSync(parts);
}
async function convert(html,runtime){
  const measured=await measureInput(await readInput({html}),runtime),out=await exportPptx(measured);
  assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));return out.pptxBytes;
}
function editObject(html,name,change){
  const doc=parse(html),walk=(node,predicate)=>predicate(node)?node:(node.childNodes??[]).map(child=>walk(child,predicate)).find(Boolean);
  const shape=walk(doc,node=>node.attrs?.some(attr=>attr.name==='data-source-id'&&attr.value===name));
  assert.ok(shape);change(shape,walk);return serialize(doc);
}

test('direct and inherited Latin line breaks survive single, mixed and table paragraphs',async()=>{
  const parsed=await readPptx(await fixture(),{allowPartial:true});
  assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const html=exportHtml(parsed.model).html,runtime=await createBrowserRuntime({capture:false});
  try{
    const output=await convert(html,runtime);
    assert.deepEqual(readFlags(output,'single'),['1']);
    assert.deepEqual(readFlags(output,'mixed'),['0','1']);
    assert.deepEqual(readFlags(output,'table'),['1']);
    assert.deepEqual(readFlags(output,'mixed-table'),['0','1']);
  }finally{await runtime.close();}
});

test('table cells do not assume presentation defaults but keep explicit cell line breaks',async()=>{
  const parsed=await readPptx(await fixture(),{allowPartial:true});assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const cells=parsed.model.slides[0].nodes.find(node=>node.id==='global-table').content.cells;
  assert.equal(cells[0].latinLineBreak,undefined);
  assert.ok((cells[0].paragraphs??[]).every(paragraph=>paragraph.latinLineBreak===undefined));
  const runtime=await createBrowserRuntime({capture:false});try{
    const output=await convert(exportHtml(parsed.model).html,runtime);
    assert.deepEqual(readFlags(output,'global-table'),['']);
    assert.deepEqual(readFlags(output,'explicit-table'),['1']);
    assert.deepEqual(readFlags(output,'table'),['1']);
    assert.deepEqual(readFlags(output,'mixed-table'),['0','1']);
    assert.deepEqual(readFlags(output,'single'),['1']);
  }finally{await runtime.close();}
});

test('current HTML wrap styles and manual text edits supersede old line-break metadata',async()=>{
  const parsed=await readPptx(await fixture(),{allowPartial:true}),html=exportHtml(parsed.model).html;
  const runtime=await createBrowserRuntime({capture:false});
  try{
    for(const [label,edited] of [
      ['parent word-break',editObject(html,'single',shape=>{shape.attrs.find(attr=>attr.name==='style').value+='word-break:keep-all;';})],
      ['descendant overflow-wrap',editObject(html,'single',(shape,walk)=>{const run=walk(shape,item=>item.tagName==='span');assert.ok(run);run.attrs.find(attr=>attr.name==='style').value+='overflow-wrap:anywhere;';})],
      ['manual line break',editObject(html,'single',(shape,walk)=>{const node=walk(shape,item=>item.nodeName==='#text'&&item.value.includes('한글'));assert.ok(node);node.value=node.value.replace('한글','한\n글');})],
      ['invalid metadata',editObject(html,'single',shape=>{const attr=shape.attrs.find(item=>item.name==='data-pptx-latin-line-break');assert.ok(attr);const value=JSON.parse(attr.value);value.version=3;attr.value=JSON.stringify(value);})],
    ]){
      assert.notEqual(edited,html,label);
      const output=await convert(edited,runtime);
      assert.ok(readFlags(output,'single').every(value=>value!== '1'),label);
    }
  }finally{await runtime.close();}
});

test('editing one paragraph drops only its own original line-break setting',async()=>{
  const parsed=await readPptx(await fixture(),{allowPartial:true}),html=exportHtml(parsed.model).html;
  const edited=editObject(html,'mixed',(shape,walk)=>{
    const paragraph=walk(shape,node=>node.attrs?.some(attr=>attr.name==='data-pptx-paragraph')&&walk(node,item=>item.nodeName==='#text'&&item.value.includes('Second')));
    assert.ok(paragraph);paragraph.attrs.find(attr=>attr.name==='style').value+='word-break:break-all;';
  });
  const runtime=await createBrowserRuntime({capture:false});try{
    assert.deepEqual(readFlags(await convert(edited,runtime),'mixed'),['0','']);
  }finally{await runtime.close();}
});
