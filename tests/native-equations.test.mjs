import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {DOMParser} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {extractNativeEquation, bindEquationPreview, fingerprintEquationPreview, applyNativeEquations, validateNativeEquation, equationPreviewFromNode, materializeNativeEquationTheme} from '../src/html-to-pptx/native-equations.mjs';
import {buildEquationPreviewPptx} from '../src/html-to-pptx/powerpoint-equation-images.mjs';
import {createHash} from 'node:crypto';
import {normalizeSlideSizes} from '../src/html-to-pptx/slide-size-policy.mjs';

const MC='http://schemas.openxmlformats.org/markup-compatibility/2006';
const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const PNG='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg==';
const source=`<mc:AlternateContent xmlns:mc="${MC}" xmlns:p="${P}" xmlns:a="${A}" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="${M}">
 <mc:Choice Requires="a14"><p:sp><p:nvSpPr><p:cNvPr id="7" name="equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
 <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
 <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:f><m:fPr/><m:num><m:sSub><m:sSubPr/><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></a14:m></a:p></p:txBody></p:sp></mc:Choice>
 <mc:Fallback><p:sp/></mc:Fallback></mc:AlternateContent>`;
const parse=s=>new DOMParser({onError:()=>{throw Error('invalid XML');}}).parseFromString(s,'application/xml');
const preview={assetSha256:'a'.repeat(64),width:192,height:96,opacity:1,crop:{left:0,right:0,top:0,bottom:0},appearance:{}};
const extracted=()=>extractNativeEquation(parse(source).documentElement);
const bound=()=>bindEquationPreview(extracted(),{x:0,y:0,w:1828800,h:914400},preview);

async function picture(){
 const ppt=new PptxGenJS();ppt.addSlide().addImage({data:PNG,x:1,y:2,w:2,h:1});
 return new Uint8Array(await ppt.write({outputType:'uint8array'}));
}
const opts=equation=>[{pptSlideNumber:1,pptObjectId:2,equation,preview}];

function equationModel(payload=extracted(),original=true){
 const bytes=new Uint8Array(Buffer.from('preview')),asset={id:'asset',bytes,sha256:createHash('sha256').update(bytes).digest('hex')};
 const node={id:'equation',kind:'image',boxCssPx:{x:0,y:0,w:192,h:96},style:{opacity:1},content:{assetId:asset.id}};
 node.content.preservedNative={kind:'equation',payload:bindEquationPreview(payload,{x:0,y:0,w:1828800,h:914400},equationPreviewFromNode(node,asset))};
 return {slides:[{id:'slide',widthCssPx:960,heightCssPx:576,nodes:[node]}],assets:[asset],...(original?{pptxSizeEmu:{width:960*9525,height:576*9525}}:{})};
}

test('resizing an equation scales explicit physical formatting while leaving implicit font sizes untouched',()=>{
 const xml=source
  .replace('</p:spPr>','<a:ln w="2000"><a:noFill/></a:ln></p:spPr>')
  .replace('<a:bodyPr/>','<a:bodyPr lIns="2000" tIns="4000"/>')
  .replace('<a:p>','<a:p><a:pPr marL="4000" marR="2000" indent="-1200" defTabSz="8000"><a:lnSpc><a:spcPts val="300"/></a:lnSpc><a:spcBef><a:spcPct val="100000"/></a:spcBef><a:spcAft><a:spcPts val="200"/></a:spcAft><a:defRPr sz="1600"/></a:pPr>')
  .replace('<m:fPr/>','<m:fPr><m:ctrlPr><a:rPr sz="2200"><a:ln w="600"><a:noFill/></a:ln></a:rPr></m:ctrlPr></m:fPr>')
  .replace('<m:r><m:t>x</m:t></m:r>','<m:r><a:rPr sz="2000"/><m:t>x</m:t></m:r>')
  .replace('</a:p>','<a:endParaRPr sz="1400"/></a:p>');
 const equation=extractNativeEquation(parse(xml).documentElement);
 const model=equationModel(equation),before=structuredClone(model);
 const result=normalizeSlideSizes(model,[],{mode:'contain',targetWidthEmu:480*9525,targetHeightEmu:288*9525});
 assert.deepEqual(model,before);
 const payload=result.model.slides[0].nodes[0].content.preservedNative.payload,shape=parse(payload.shapePrXml),body=parse(payload.txBodyXml);
 assert.equal(shape.getElementsByTagNameNS(A,'ln')[0].getAttribute('w'),'1000');
 const bodyPr=body.getElementsByTagNameNS(A,'bodyPr')[0];
 assert.deepEqual(['lIns','tIns','rIns','bIns'].map(name=>bodyPr.getAttribute(name)),['1000','2000','45720','22860']);
 const pPr=body.getElementsByTagNameNS(A,'pPr')[0];
 assert.deepEqual(['marL','marR','indent','defTabSz'].map(name=>pPr.getAttribute(name)),['2000','1000','-600','4000']);
 assert.deepEqual([...body.getElementsByTagNameNS(A,'spcPts')].map(item=>item.getAttribute('val')),['150','100']);
 assert.equal(body.getElementsByTagNameNS(A,'spcPct')[0].getAttribute('val'),'100000');
 assert.deepEqual([...body.getElementsByTagNameNS(A,'rPr')].map(item=>item.getAttribute('sz')),['1100','1000']);
 assert.equal(body.getElementsByTagNameNS(A,'ln')[0].getAttribute('w'),'300');
 assert.equal(body.getElementsByTagNameNS(A,'defRPr')[0].getAttribute('sz'),'800');
 assert.equal(body.getElementsByTagNameNS(A,'endParaRPr')[0].getAttribute('sz'),'700');
 assert.equal(body.getElementsByTagNameNS(M,'r').length,3);
 assert.equal(body.getElementsByTagNameNS(M,'r')[1].getElementsByTagNameNS(A,'rPr').length,0);
 assert.deepEqual(result.normalizationWarnings,[{slideId:'slide',nodeId:'equation',code:'PPTX_EQUATION_SIZE_APPROXIMATED'}]);
});

test('equation formatting uses physical scaling even when its CSS geometry does not resize',()=>{
 const equation=extracted();equation.txBodyXml=equation.txBodyXml.replace('<m:r><m:t>x</m:t></m:r>','<m:r><a:rPr sz="2000"/><m:t>x</m:t></m:r>');
 const model=equationModel(equation,false),policy={mode:'contain',targetWidthEmu:960*9525,targetHeightEmu:576*9525};
 const result=normalizeSlideSizes(model,[],policy),payload=result.model.slides[0].nodes[0].content.preservedNative.payload;
 assert.equal(result.sizePolicy.slides[0].scale,1);
 assert.equal(parse(payload.txBodyXml).getElementsByTagNameNS(A,'rPr')[0].getAttribute('sz'),'1500');
 assert.equal(result.normalizationWarnings[0].code,'PPTX_EQUATION_SIZE_APPROXIMATED');
 const changed=structuredClone(model);changed.slides[0].nodes[0].style.opacity=.5;
 assert.throws(()=>normalizeSlideSizes(changed,[],policy),{code:'PRESERVED_PREVIEW_CHANGED'});
});

test('resizing warns about inherited equation formatting without inventing font sizes',()=>{
 const result=normalizeSlideSizes(equationModel(),[],{mode:'contain',targetWidthEmu:480*9525,targetHeightEmu:288*9525});
 const body=parse(result.model.slides[0].nodes[0].content.preservedNative.payload.txBodyXml);
 assert.equal(body.getElementsByTagNameNS(A,'rPr').length,0);
 assert.equal(body.getElementsByTagNameNS(A,'defRPr').length,0);
 assert.deepEqual(result.normalizationWarnings,[{slideId:'slide',nodeId:'equation',code:'PPTX_EQUATION_SIZE_APPROXIMATED'}]);
});

test('resizing warns when math structure may inherit formatting even if every run has an explicit size',()=>{
 const equation=extractNativeEquation(parse(source.replaceAll('<m:r>','<m:r><a:rPr sz="2000"/>')).documentElement);
 const result=normalizeSlideSizes(equationModel(equation),[],{mode:'contain',targetWidthEmu:480*9525,targetHeightEmu:288*9525});
 const body=parse(result.model.slides[0].nodes[0].content.preservedNative.payload.txBodyXml);
 assert.deepEqual([...body.getElementsByTagNameNS(A,'rPr')].map(item=>item.getAttribute('sz')),['1000','1000','1000']);
 assert.equal(result.normalizationWarnings[0].code,'PPTX_EQUATION_SIZE_APPROXIMATED');
});

test('equation resizing rejects physical sizes outside the native XML bounds',()=>{
 for(const [size,width,height] of [[100,480,288],[400000,1440,864]]){
  const equation=extracted();equation.txBodyXml=equation.txBodyXml.replace('<m:r><m:t>x</m:t></m:r>',`<m:r><a:rPr sz="${size}"/><m:t>x</m:t></m:r>`);
  assert.throws(()=>normalizeSlideSizes(equationModel(equation),[],{mode:'contain',targetWidthEmu:width*9525,targetHeightEmu:height*9525}),{code:'INPUT_INVALID',message:/수식/});
 }
});

test('default dimensions leave a 69-slide synthetic deck with inherited equation sizes unchanged',()=>{
 const model=equationModel(),template=model.slides[0];
 model.slides=Array.from({length:69},(_,index)=>{
  const slide=structuredClone(template);slide.id=`slide-${index+1}`;
  if(index>=30)slide.nodes=[];
  else if(index<20){
   const payload=slide.nodes[0].content.preservedNative.payload;
   payload.txBodyXml=payload.txBodyXml.replace('<m:r><m:t>x</m:t></m:r>','<m:r><a:rPr sz="2000"/><m:t>x</m:t></m:r>');
  }
  return slide;
 });
 const before=structuredClone(model),result=normalizeSlideSizes(model,[]);
 assert.equal(result.model.slides.length,69);
 assert.equal(result.model.slides.flatMap(slide=>slide.nodes).length,30);
 assert.equal(result.normalizationWarnings,undefined);
 assert.deepEqual(result.model,before);
});

test('extracts the native structured equation and its original box',()=>{
 const e=extracted();assert.equal(e.mathCount,1);assert.deepEqual(e.sourceBox,{x:0,y:0,w:1828800,h:914400});
 assert.match(e.txBodyXml,/<m:f>/);assert.match(e.txBodyXml,/<m:sSub>/);assert.equal(validateNativeEquation(e).mathCount,1);
});

test('restores a native math shape with the generated picture as a valid shape fallback',async()=>{
 const bytes=applyNativeEquations(await picture(),opts(bound()));
 const doc=parse(strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']));
 const alt=doc.getElementsByTagNameNS(MC,'AlternateContent');assert.equal(alt.length,1);
 const choice=alt[0].getElementsByTagNameNS(MC,'Choice')[0],fallback=alt[0].getElementsByTagNameNS(MC,'Fallback')[0];
 assert.equal(choice.getElementsByTagNameNS(M,'f').length,1);assert.equal(choice.getElementsByTagNameNS(M,'sSub').length,1);
 assert.equal(fallback.getElementsByTagNameNS(P,'sp').length,1);assert.equal(fallback.getElementsByTagNameNS(P,'pic').length,0);
 assert.equal(fallback.getElementsByTagNameNS(A,'blipFill').length,1);
 for(const branch of [choice,fallback]){
  const pr=branch.getElementsByTagNameNS(P,'cNvPr')[0];assert.equal(pr.getAttribute('id'),'2');
  const off=branch.getElementsByTagNameNS(A,'off')[0];assert.equal(off.getAttribute('x'),'914400');assert.equal(off.getAttribute('y'),'1828800');
 }
});

test('restores a shape inside its group and maps an inset preview back to the original bounds',async()=>{
 const parts=unzipSync(await picture()),path='ppt/slides/slide1.xml',xml=strFromU8(parts[path]);
 const group='<p:grpSp><p:nvGrpSpPr><p:cNvPr id="99" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:pic>';
 parts[path]=strToU8(xml.replace('<p:pic>',group).replace('</p:pic>','</p:pic></p:grpSp>'));
 const equation=bindEquationPreview(extracted(),{x:457200,y:0,w:914400,h:914400},preview);
 const output=applyNativeEquations(zipSync(parts),opts(equation)),doc=parse(strFromU8(unzipSync(output)[path]));
 const g=doc.getElementsByTagNameNS(P,'grpSp')[0],alt=g.getElementsByTagNameNS(MC,'AlternateContent')[0];assert.ok(alt);
 const choice=alt.getElementsByTagNameNS(MC,'Choice')[0],fallback=alt.getElementsByTagNameNS(MC,'Fallback')[0];
 assert.equal(choice.getElementsByTagNameNS(A,'off')[0].getAttribute('x'),'0');
 assert.equal(choice.getElementsByTagNameNS(A,'ext')[0].getAttribute('cx'),'3657600');
 assert.equal(fallback.getElementsByTagNameNS(A,'off')[0].getAttribute('x'),'914400');
});

test('preview changes reject native restoration instead of silently replacing the edit',async()=>{
 const equation=bound(),bytes=await picture();
 for(const changed of [{...preview,assetSha256:'b'.repeat(64)},{...preview,width:193},{...preview,opacity:.5},{...preview,crop:{left:1,right:0,top:0,bottom:0}},{...preview,appearance:{filter:'blur(2px)'}}]){
  assert.notEqual(fingerprintEquationPreview(changed),equation.previewHash);
  assert.throws(()=>applyNativeEquations(bytes,opts(equation).map(r=>({...r,preview:changed}))),/preview|미리보기/i);
 }
});

test('allows a subpixel measurement difference without allowing a real resize',async()=>{
 const equation=bound(),bytes=await picture();
 assert.doesNotThrow(()=>applyNativeEquations(bytes,opts(equation).map(r=>({...r,preview:{...preview,width:192.04,height:95.96}}))));
 assert.throws(()=>applyNativeEquations(bytes,opts(equation).map(r=>({...r,preview:{...preview,width:192.051}}))),/미리보기/);
 assert.throws(()=>applyNativeEquations(bytes,opts(equation).map(r=>({...r,preview:{...preview,width:NaN}}))));
});

test('tampered XML, relationships, declarations, unsupported structures and unsafe bounds are refused',()=>{
 const e=bound();
 for(const txBodyXml of [e.txBodyXml.replace('<m:f>', '<m:evil/> <m:f>'), e.txBodyXml.replace('<m:f>', '<m:f xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">'), '<!DOCTYPE x [<!ENTITY y SYSTEM "file:///etc/passwd">]>'+e.txBodyXml, e.txBodyXml+'<x/>', e.txBodyXml.replace('<m:num>', '<m:num foo="1">')])
  assert.throws(()=>validateNativeEquation({...e,txBodyXml}));
 assert.throws(()=>bindEquationPreview(extracted(),{x:0,y:0,w:0,h:1},preview));
 assert.throws(()=>validateNativeEquation({...e,shapePrXml:e.shapePrXml.replace('1828800','99999999999999999999999')}));
});

test('preview fingerprint ignores object position but checks the entire explicit appearance',()=>{
 assert.equal(fingerprintEquationPreview(preview),fingerprintEquationPreview({...preview,appearance:{}}));
 assert.throws(()=>fingerprintEquationPreview({...preview,assetSha256:'not-a-hash'}));
 assert.throws(()=>fingerprintEquationPreview({...preview,width:NaN}));
});

test('before and after HTML image nodes have the same normalized preview state',()=>{
 const data=Buffer.from('preview');const asset={bytes:data,sha256:createHash('sha256').update(data).digest('hex')};
 const node={kind:'image',boxCssPx:{x:0,y:0,w:192,h:96},content:{assetId:'asset'},style:{opacity:1}};
 const measured={...node,boxCssPx:{x:20,y:30,w:192,h:96},style:{opacity:1,radius:0,strokeWidth:0,fill:'rgba(0, 0, 0, 0)',backgroundImage:'none'}};
 assert.deepEqual(equationPreviewFromNode(node,asset),equationPreviewFromNode(measured,asset));
 assert.notEqual(fingerprintEquationPreview(equationPreviewFromNode(node,asset)),fingerprintEquationPreview(equationPreviewFromNode({...measured,style:{...measured.style,radius:2}},asset)));
 assert.throws(()=>equationPreviewFromNode(node,{...asset,sha256:'a'.repeat(64)}));
});

test('preview document contains only sanitized native equation shapes',async()=>{
 const {bytes,requests}=await buildEquationPreviewPptx([extracted(),extracted()]);
 assert.deepEqual(requests,[{slideNumber:1,shapeId:2},{slideNumber:2,shapeId:2}]);
 const parts=unzipSync(bytes);assert.equal(Object.keys(parts).filter(k=>/^ppt\/slides\/slide\d+\.xml$/.test(k)).length,2);
 for(const key of ['ppt/slides/slide1.xml','ppt/slides/slide2.xml']){
  const doc=parse(strFromU8(parts[key]));assert.equal(doc.getElementsByTagNameNS(M,'f').length,1);assert.equal(doc.getElementsByTagNameNS(M,'sSub').length,1);
 }
 assert.ok(!Object.keys(parts).some(k=>!k.endsWith('/')&&/vba|charts|embeddings/i.test(k)));
 await assert.rejects(()=>buildEquationPreviewPptx([{...extracted(),txBodyXml:'<!DOCTYPE x>'+extracted().txBodyXml}]));
});

test('source theme slots can be fixed to checked colors and fonts without losing luminance',()=>{
 const e=extracted(),themed={...e,shapePrXml:e.shapePrXml.replace(/<a:noFill[^>]*\/>/,'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr></a:solidFill>'),txBodyXml:e.txBodyXml.replace('<m:r><m:t>x</m:t></m:r>','<m:r><a:rPr><a:latin typeface="+mn-ea"/></a:rPr><m:t>x</m:t></m:r>')};
 assert.deepEqual(validateNativeEquation(themed).themeDependencies,['color:bg1','font:+mn-ea']);
 assert.throws(()=>materializeNativeEquationTheme(themed));
 const fixed=materializeNativeEquationTheme(themed,{fonts:{'+mn-ea':'Malgun Gothic'},colors:{bg1:'FFFFFF'}});
 assert.deepEqual(fixed.themeDependencies,[]);assert.match(fixed.shapePrXml,/<a:srgbClr val="FFFFFF"><a:lumMod val="95000"\/>/);
 assert.match(fixed.txBodyXml,/typeface="Malgun Gothic"/);
});
