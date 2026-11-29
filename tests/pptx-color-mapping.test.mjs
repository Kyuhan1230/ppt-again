import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';

const slide='ppt/slides/slide1.xml',layout='ppt/slideLayouts/slideLayout1.xml',master='ppt/slideMasters/slideMaster1.xml';
const wrapper=content=>`<p:clrMapOvr>${content}</p:clrMapOvr>`;
const useMaster=wrapper('<a:masterClrMapping/>');
const useColor=slot=>wrapper(`<a:overrideClrMapping tx1="${slot}"/>`);
async function fixture(){
 const ppt=new PptxGenJS(),s=ppt.addSlide();
 s.addShape(ppt.ShapeType.rect,{x:1,y:1,w:2,h:1,fill:{color:'123456'},line:{transparency:100},objectName:'subject'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),original=strFromU8(parts[slide]);
 let xml=original.replace('<a:srgbClr val="123456"/>','<a:schemeClr val="tx1"/>');assert.notEqual(xml,original);
 xml=xml.replace('<p:spTree>','<p:bg><p:bgRef idx="1001"><a:schemeClr val="tx1"/></p:bgRef></p:bg><p:spTree>');
 parts[slide]=strToU8(xml);return parts;
}
function update(parts,file,fn){const before=strFromU8(parts[file]),after=fn(before);assert.notEqual(after,before,file);parts[file]=strToU8(after);}
function setOverride(parts,file,value){update(parts,file,xml=>xml.replace(useMaster,value));}
function masterMap(parts,fn){update(parts,master,xml=>xml.replace(/<p:clrMap\b[^>]*\/>/,fn));}
function duplicateRelation(parts,file,type){
 update(parts,file,xml=>{const relation=xml.match(new RegExp(`<Relationship\\b[^>]*Type="[^"]+/${type}"[^>]*/>`))?.[0];assert.ok(relation,type);return xml.replace('</Relationships>',relation.replace(/Id="[^"]+"/,'Id="rIdColorMapExtra"')+'</Relationships>');});
}

test('master, slide and layout color maps follow the same precedence for shapes and backgrounds',async()=>{
 const cases=[
  {name:'master',slideMap:'',layoutMap:'',expected:'#000000'},
  {name:'layout override',slideMap:'',layoutMap:useColor('accent2'),expected:'#ed7d31'},
  {name:'slide override',slideMap:useColor('accent1'),layoutMap:useColor('accent2'),expected:'#4472c4'},
  {name:'slide requests master',slideMap:useMaster,layoutMap:useColor('accent2'),expected:'#000000'},
  {name:'layout requests master',slideMap:'',layoutMap:useMaster,expected:'#000000'},
 ];
 for(const c of cases){
  const parts=await fixture();if(c.slideMap!==useMaster)setOverride(parts,slide,c.slideMap);if(c.layoutMap!==useMaster)setOverride(parts,layout,c.layoutMap);
  const result=await readPptx(zipSync(parts));assert.equal(result.status,'parsed',`${c.name}: ${JSON.stringify(result.diagnostics)}`);
  assert.equal(result.model.slides[0].nodes.find(n=>n.id==='subject').style.fill.toLowerCase(),c.expected,c.name);
  assert.equal(result.model.slides[0].background.color.toLowerCase(),c.expected,c.name);
 }
});

test('missing or partial color maps retain support for explicit theme slots',async()=>{
 for(const removeMap of [true,false]){
  const parts=await fixture();setOverride(parts,slide,'');setOverride(parts,layout,'');
  masterMap(parts,old=>removeMap?'':'<p:clrMap tx1="dk1"/>');
  update(parts,slide,xml=>xml.replaceAll('val="tx1"','val="accent1"'));
  const result=await readPptx(zipSync(parts));assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  assert.equal(result.model.slides[0].nodes.find(n=>n.id==='subject').style.fill,'#4472c4');
  assert.equal(result.model.slides[0].background.color.toLowerCase(),'#4472c4');
 }
});

test('nested, duplicate and malformed color map structures block strict and partial conversion',async()=>{
 const corruptions=[
  ['nested master map',parts=>update(parts,master,xml=>xml.replace('<p:cSld','<p:cSld').replace('<p:spTree>','<p:extLst><p:clrMap tx1="lt1"/></p:extLst><p:spTree>'))],
  ['duplicate master map',parts=>masterMap(parts,old=>old+old)],
  ['nested slide wrapper',parts=>update(parts,slide,xml=>xml.replace('<p:spTree>','<p:extLst>'+useColor('accent1')+'</p:extLst><p:spTree>'))],
  ['duplicate slide wrapper',parts=>update(parts,slide,xml=>xml.replace(useMaster,useMaster+useColor('accent1')))],
  ['nested layout wrapper',parts=>update(parts,layout,xml=>xml.replace('<p:spTree>','<p:extLst>'+useColor('accent1')+'</p:extLst><p:spTree>'))],
  ['duplicate layout wrapper',parts=>update(parts,layout,xml=>xml.replace(useMaster,useMaster+useColor('accent1')))],
  ['both override choices',parts=>setOverride(parts,slide,wrapper('<a:masterClrMapping/><a:overrideClrMapping tx1="accent1"/>'))],
  ['orphan override',parts=>update(parts,slide,xml=>xml.replace('<p:spTree>','<p:extLst><a:overrideClrMapping tx1="accent1"/></p:extLst><p:spTree>'))],
  ['wrong namespace wrapper',parts=>setOverride(parts,slide,'<a:clrMapOvr><a:masterClrMapping/></a:clrMapOvr>')],
  ['wrong namespace choice',parts=>setOverride(parts,slide,wrapper('<p:masterClrMapping/>'))],
  ['unknown choice',parts=>setOverride(parts,slide,wrapper('<a:unknown/>'))],
  ['unexpected mapping key',parts=>setOverride(parts,slide,wrapper('<a:overrideClrMapping tx1="accent1" unknown="dk1"/>'))],
  ['unexpected mapping value',parts=>setOverride(parts,slide,useColor('notAThemeSlot'))],
  ['unexpected master mapping key',parts=>masterMap(parts,old=>old.replace('/>',' bogus="dk1"/>'))],
  ['unexpected master mapping value',parts=>masterMap(parts,old=>old.replace('tx1="dk1"','tx1="notAThemeSlot"'))],
  ['duplicate layout relationship',parts=>duplicateRelation(parts,'ppt/slides/_rels/slide1.xml.rels','slideLayout')],
  ['duplicate master relationship',parts=>duplicateRelation(parts,'ppt/slideLayouts/_rels/slideLayout1.xml.rels','slideMaster')],
  ['incorrect layout relationship type',parts=>update(parts,'ppt/slides/_rels/slide1.xml.rels',xml=>xml.replace('/slideLayout"','/image"'))],
  ['incorrect master relationship type',parts=>update(parts,'ppt/slideLayouts/_rels/slideLayout1.xml.rels',xml=>xml.replace('/slideMaster"','/image"'))],
  ['master request with hidden layout override',parts=>update(parts,layout,xml=>xml.replace('<p:spTree>','<p:extLst>'+useColor('accent1')+'</p:extLst><p:spTree>'))],
 ];
 for(const [name,mutate] of corruptions){
  const parts=await fixture();mutate(parts);
  for(const allowPartial of [false,true]){
   const result=await readPptx(zipSync(parts),{allowPartial});assert.equal(result.status,'failed',`${name}: ${JSON.stringify(result.diagnostics)}`);
   assert.ok(result.diagnostics.some(d=>d.code==='INPUT_INVALID'&&d.blocking),name);
  }
 }
});

test('an invalid color map stops chart image extraction before PowerPoint is invoked',async()=>{
 const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const s=ppt.addSlide();s.background={color:'FFFFFF'};
 addNativeChart(s,{id:'chart',kind:'chart',boxCssPx:{x:96,y:100,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Synthetic',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),chart='ppt/charts/chart1.xml';
 update(parts,chart,xml=>xml.replace(/<c:roundedCorners(?:\s+val="[^"]*")?\s*\/>/,'<c:roundedCorners val="1"/><c:style val="9"/>'));
 const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');let calls=0;
 const renderChartImages=async(_bytes,charts)=>{calls++;return charts.map(c=>({...c,bytes:png}));};
 const valid=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages});assert.equal(valid.status,'parsed',JSON.stringify(valid.diagnostics));assert.equal(calls,1);
 update(parts,master,xml=>xml.replace('<p:spTree>','<p:extLst><p:clrMap tx1="lt1"/></p:extLst><p:spTree>'));calls=0;
 const invalid=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages});assert.equal(invalid.status,'failed');assert.equal(calls,0);
 assert.ok(invalid.diagnostics.some(d=>d.code==='INPUT_INVALID'&&d.blocking));
});
