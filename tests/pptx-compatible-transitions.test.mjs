import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {DOMParser} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readCompatibleSlideTransition,applyCompatibleTransitions} from '../src/html-to-pptx/compatible-transitions.mjs';

const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const P14='http://schemas.microsoft.com/office/powerpoint/2010/main';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const documentOf=xml=>new DOMParser({onError:()=>{throw Error('invalid XML');}}).parseFromString(`<p:sld xmlns:p="${P}" xmlns:p14="${P14}" xmlns:mc="${MC}" xmlns:r="${R}"><p:cSld/>${xml}</p:sld>`,'application/xml');
const wrapper=(choice='<p:transition p14:dur="10"/>',fallback='<p:transition/>')=>`<mc:AlternateContent><mc:Choice Requires="p14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;

test('reads the actual Office-compatible transition without inventing object animations',()=>{
 const result=readCompatibleSlideTransition(documentOf(wrapper()).documentElement);
 assert.deepEqual(result,{status:'supported',transition:{type:'none',duration:10}});
});

test('reads a direct supported transition and distinguishes absent transitions',()=>{
 assert.deepEqual(readCompatibleSlideTransition(documentOf('<p:transition spd="slow" advClick="0" advTm="5000"><p:push dir="r"/></p:transition>').documentElement),{status:'supported',transition:{type:'push',speed:'slow',advanceClick:false,advanceTime:5000,direction:'r'}});
 assert.deepEqual(readCompatibleSlideTransition(documentOf('').documentElement),{status:'absent'});
});

test('rejects object animations and untrusted or inconsistent compatibility branches',()=>{
 const cases=[
  '<p:timing><p:tnLst/></p:timing>',
  wrapper()+'<p:timing><p:tnLst/></p:timing>',
  wrapper('<p:transition p14:dur="10"/>','<p:transition advClick="0"/>'),
  wrapper('<p:transition p14:dur="10"/>','<p:transition><p:fade/></p:transition>'),
  wrapper('<p:transition p14:dur="-1"/>'),
  wrapper('<p:transition p14:dur="10" r:id="rId1"/>'),
  wrapper('<p:transition p14:dur="10"><p:sndAc/></p:transition>'),
  '<mc:AlternateContent><mc:Choice Requires="p14"><p:transition p14:dur="10"/></mc:Choice></mc:AlternateContent>',
  wrapper().replace('Requires="p14"','Requires="r"'),
  wrapper().replace('<mc:Fallback>','<mc:Choice Requires="p14"><p:transition/></mc:Choice><mc:Fallback>'),
  '<p:transition><p:none/></p:transition>',
  '<p:transition/><p:transition/>',
  '<p:extLst><p:transition/></p:extLst>'
 ];
 for(const xml of cases)assert.equal(readCompatibleSlideTransition(documentOf(xml).documentElement).status,'unsupported',xml);
});

test('writes an Office-compatible choice and a matching fallback without duration',async()=>{
 const ppt=new PptxGenJS();ppt.addSlide();const bytes=new Uint8Array(await ppt.write({outputType:'uint8array'}));
 const transition={type:'fade',duration:1250,advanceClick:false,advanceTime:5000};
 const output=applyCompatibleTransitions(bytes,{slides:[{transition}]}),parts=unzipSync(output),doc=new DOMParser().parseFromString(strFromU8(parts['ppt/slides/slide1.xml']),'application/xml');
 const wrapper=doc.getElementsByTagNameNS(MC,'AlternateContent')[0];assert.ok(wrapper);
 const choice=wrapper.getElementsByTagNameNS(MC,'Choice')[0],fallback=wrapper.getElementsByTagNameNS(MC,'Fallback')[0];
 const modern=choice.getElementsByTagNameNS(P,'transition')[0],legacy=fallback.getElementsByTagNameNS(P,'transition')[0];
 assert.equal(modern.getAttributeNS(P14,'dur'),'1250');assert.equal(legacy.hasAttributeNS(P14,'dur'),false);
 assert.equal(modern.getAttribute('advClick'),'0');assert.equal(legacy.getAttribute('advClick'),'0');
 assert.equal(modern.getElementsByTagNameNS(P,'fade').length,1);assert.equal(legacy.getElementsByTagNameNS(P,'fade').length,1);
 assert.deepEqual(readCompatibleSlideTransition(doc.documentElement),{status:'supported',transition});
});

test('replaces a legacy direct extension once, without losing another slide',async()=>{
 const ppt=new PptxGenJS();ppt.addSlide();ppt.addSlide();const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml';
 parts[key]=strToU8(strFromU8(parts[key]).replace('</p:sld>',`<p:transition xmlns:p14="${P14}" p14:dur="10"/></p:sld>`));
 const originalSlide2=Buffer.from(parts['ppt/slides/slide2.xml']);
 const output=unzipSync(applyCompatibleTransitions(zipSync(parts),{slides:[{transition:{type:'none',duration:10}},{}]}));
 const doc=new DOMParser().parseFromString(strFromU8(output[key]),'application/xml');assert.equal(doc.getElementsByTagNameNS(MC,'AlternateContent').length,1);
 assert.equal(doc.getElementsByTagNameNS(P,'transition').length,2);assert.deepEqual(Buffer.from(output['ppt/slides/slide2.xml']),originalSlide2);
});

test('rejects malformed data, unsupported timing, and unsafe preexisting transitions',async()=>{
 const ppt=new PptxGenJS();ppt.addSlide();const bytes=new Uint8Array(await ppt.write({outputType:'uint8array'}));
 for(const transition of [{type:'fade',duration:-1},{type:'fade',duration:10,href:'https://example.test'},{type:'push',direction:'bogus'}])assert.throws(()=>applyCompatibleTransitions(bytes,{slides:[{transition}]}));
 const parts=unzipSync(bytes),key='ppt/slides/slide1.xml';parts[key]=strToU8(strFromU8(parts[key]).replace('</p:sld>','<p:timing><p:tnLst/></p:timing></p:sld>'));
 assert.throws(()=>applyCompatibleTransitions(zipSync(parts),{slides:[{transition:{type:'none',duration:10}}]}));
});
