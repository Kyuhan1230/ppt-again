import test from 'node:test';
import assert from 'node:assert/strict';
import {DOMParser} from '@xmldom/xmldom';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {gradientEllipseArtwork} from '../src/html-to-pptx/gradient-ellipse.mjs';
import {resolveAsset} from '../src/html-to-pptx/assets.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const parse=xml=>new DOMParser().parseFromString(xml,'application/xml');
const children=(node,namespace,name)=>[...(node?.getElementsByTagNameNS(namespace,name)??[])];

const shape=`<p:sp xmlns:p="${P}" xmlns:a="${A}">
  <p:nvSpPr><p:cNvPr id="3" name="synthetic-circle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="952500" y="1905000"/><a:ext cx="914400" cy="914400"/></a:xfrm>
    <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
    <a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="E62848"/></a:gs><a:gs pos="50000"><a:schemeClr val="tx2"/></a:gs><a:gs pos="100000"><a:srgbClr val="3049E8"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
    <a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="bg1"><a:lumMod val="85000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:ln>
  </p:spPr>
  <p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>
  <p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US" dirty="0"><a:latin typeface="Arial"/></a:endParaRPr></a:p></p:txBody>
</p:sp>`;
const theme=`<a:theme xmlns:a="${A}"><a:themeElements><a:clrScheme name="synthetic"><a:dk2><a:srgbClr val="32BF80"/></a:dk2><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1></a:clrScheme><a:fmtScheme name="synthetic"><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln></a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
const colorMap=`<p:clrMap xmlns:p="${P}" tx2="dk2" bg1="lt1"/>`;
function fixture({shapeXml=shape,themeXml=theme,mapXml=colorMap,group=false}={}){
  const wrapper=group?`<p:grpSp><p:nvGrpSpPr/><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="800000" cy="800000"/><a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></p:grpSpPr>${shapeXml}</p:grpSp>`:shapeXml;
  const slideDoc=parse(`<p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>${wrapper}</p:spTree></p:cSld></p:sld>`),themeDoc=parse(themeXml);
  const masterDoc=parse(`<p:sldMaster xmlns:p="${P}" xmlns:a="${A}">${mapXml}</p:sldMaster>`),layoutDocs=[parse(`<p:sldLayout xmlns:p="${P}" xmlns:a="${A}"/>`)];
  return {object:children(slideDoc,P,'sp')[0],box:group?{x:80,y:160,w:76.8,h:76.8}:{x:100,y:200,w:96,h:96},map:group?{sx:.8,sy:.8,tx:0,ty:0}:{sx:1,sy:1,tx:0,ty:0},colorMap:children(masterDoc,P,'clrMap')[0],slideDoc,layoutDocs,masterDoc,colorScheme:children(themeDoc,A,'clrScheme')[0],themeDoc};
}

test('preserves the three fill stops and separate inherited-width outline as a self-contained SVG',()=>{
  const result=gradientEllipseArtwork(fixture());assert.ok(result);
  assert.equal(result.strokeWidth,12700/9525);
  assert.ok(result.box.x<100&&result.box.y<200&&result.box.w>96&&result.box.h>96);
  assert.match(result.svg,/<linearGradient id="fill"[^>]*y1="0"[^>]*y2="1"[^>]*sRGB/);
  assert.match(result.svg,/<stop offset="0" stop-color="#e62848"\/><stop offset="0.5" stop-color="#32bf80"\/><stop offset="1" stop-color="#3049e8"\/>/);
  assert.match(result.svg,/<stop offset="0" stop-color="#d9d9d9"\/><stop offset="1" stop-color="#f2f2f2"\/>/);
  assert.doesNotMatch(result.svg,/<script|\bhref=|url\((?!#)/i);
});

test('uses composed group coordinates and preserves the inherited line width',()=>{
  const result=gradientEllipseArtwork(fixture({group:true}));assert.ok(result);
  assert.equal(result.strokeWidth,12700/9525);
  assert.ok(Math.abs(result.box.w-(76.8+12700/9525))<1e-9);
});

test('rejects missing text, structure, transform and inherited-effect guarantees',()=>{
  const cases=[
    shape.replace('<p:nvPr/>','<p:nvPr><p:ph idx="4"/></p:nvPr>'),
    shape.replace('<p:cNvPr id="3" name="synthetic-circle"/>','<p:cNvPr id="3" name="synthetic-circle"><a:hlinkClick/></p:cNvPr>'),
    shape.replace('<a:endParaRPr lang="en-US" dirty="0">','<a:r><a:t>visible</a:t></a:r><a:endParaRPr lang="en-US" dirty="0">'),
    shape.replace('<p:spPr>','<p:spPr><a:effectLst><a:outerShdw/></a:effectLst>'),
    shape.replace('<a:effectRef idx="0">','<a:effectRef idx="1">'),
    shape.replace('<a:xfrm>','<a:xfrm rot="60000">'),
    shape.replace('cx="914400" cy="914400"','cx="914400" cy="800000"'),
    shape.replace('<a:avLst/>','<a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst>'),
  ];
  for(const shapeXml of cases)assert.equal(gradientEllipseArtwork(fixture({shapeXml})),null);
  const grouped=fixture({group:true});grouped.map.sx=.81;assert.equal(gradientEllipseArtwork(grouped),null);
  const changedBox=fixture();changedBox.box.x++;assert.equal(gradientEllipseArtwork(changedBox),null);
});

test('rejects unsupported colors, gradients, theme lines and external content',()=>{
  const cases=[
    shape.replace('val="tx2"','val="unmapped"'),
    shape.replace('<a:lumMod val="85000"/>','<a:shade val="85000"/>'),
    shape.replace('<a:lumMod val="85000"/>','<a:lumMod val="100001"/>'),
    shape.replace('pos="50000"','pos="40000"'),
    shape.replace('ang="5400000"','ang="0"'),
    shape.replace('scaled="0"','scaled="1"'),
    shape.replace('<a:ln>','<a:ln w="0">'),
    shape.replace('<a:ln>','<a:ln><a:extLst/>'),
    shape.replace('<a:srgbClr val="E62848"/>','<a:srgbClr val="E62848" href="https://example.invalid"/>'),
  ];
  for(const shapeXml of cases)assert.equal(gradientEllipseArtwork(fixture({shapeXml})),null);
  assert.equal(gradientEllipseArtwork(fixture({themeXml:theme.replace('w="12700"','w="0"')})),null);
  assert.equal(gradientEllipseArtwork(fixture({mapXml:colorMap.replace('tx2="dk2"','tx2="missing"')})),null);
  const invalidSystem=theme.replace('<a:srgbClr val="FFFFFF"/>','<a:sysClr val="notASystemColor" lastClr="FFFFFF"/>');
  const missingFallback=theme.replace('<a:srgbClr val="FFFFFF"/>','<a:sysClr val="window"/>');
  const invalidFallback=theme.replace('<a:srgbClr val="FFFFFF"/>','<a:sysClr val="window" lastClr="bad"/>');
  for(const themeXml of [invalidSystem,missingFallback,invalidFallback])assert.equal(gradientEllipseArtwork(fixture({themeXml})),null);
  const fakeTheme=theme.replace('<a:dk2><a:srgbClr val="32BF80"/></a:dk2>','<a:notAColor><a:srgbClr val="32BF80"/></a:notAColor>');
  assert.equal(gradientEllipseArtwork(fixture({themeXml:fakeTheme,mapXml:colorMap.replace('tx2="dk2"','tx2="notAColor"')})),null);
  assert.equal(gradientEllipseArtwork(fixture({shapeXml:shape.replace('val="tx2"','val="notAColor"'),mapXml:colorMap.replace('tx2="dk2"','notAColor="dk2"')})),null);
  assert.equal(gradientEllipseArtwork(fixture({shapeXml:shape.replace('val="tx2"','val="phClr"'),mapXml:colorMap.replace('tx2="dk2"','phClr="dk2"')})),null);
  assert.equal(gradientEllipseArtwork(fixture({shapeXml:shape.replace('val="accent1"','val="notAColor"')})),null);
});

test('requires a unique standard theme hierarchy for colors and line styles',()=>{
  const cases=[
    theme.replaceAll('a:themeElements','a:notThemeElements'),
    theme.replaceAll('a:fmtScheme','a:notFmtScheme'),
    theme.replace('<a:clrScheme name="synthetic">','<a:wrapper><a:clrScheme name="synthetic">').replace('</a:clrScheme>','</a:clrScheme></a:wrapper>'),
    theme.replace('</a:theme>','<a:themeElements/></a:theme>'),
    theme.replace('</a:themeElements>','<a:fmtScheme/></a:themeElements>'),
  ];
  for(const themeXml of cases)assert.equal(gradientEllipseArtwork(fixture({themeXml})),null);
});

test('requires standard color maps and rejects hidden or duplicate overrides',()=>{
  const fakeMaster=fixture(),masterRoot=fakeMaster.masterDoc.documentElement;
  const cSld=fakeMaster.masterDoc.createElementNS(P,'p:cSld'),ext=fakeMaster.masterDoc.createElementNS(P,'p:extLst'),fakeMap=fakeMaster.masterDoc.createElementNS(P,'p:clrMap');
  fakeMap.setAttribute('tx2','lt1');fakeMap.setAttribute('bg1','lt1');ext.appendChild(fakeMap);cSld.appendChild(ext);masterRoot.insertBefore(cSld,masterRoot.firstChild);fakeMaster.colorMap=fakeMap;
  assert.equal(gradientEllipseArtwork(fakeMaster),null);
  const hidden=fixture(),doc=hidden.slideDoc,root=doc.documentElement,wrapper=doc.createElementNS(P,'p:clrMapOvr'),master=doc.createElementNS(A,'a:masterClrMapping');
  wrapper.appendChild(master);children(doc,P,'cSld')[0].appendChild(wrapper);
  const legit=doc.createElementNS(P,'p:clrMapOvr'),override=doc.createElementNS(A,'a:overrideClrMapping');override.setAttribute('tx2','dk2');override.setAttribute('bg1','lt1');legit.appendChild(override);root.appendChild(legit);
  assert.equal(gradientEllipseArtwork(hidden),null);
  const valid=fixture(),validDoc=valid.slideDoc,validWrap=validDoc.createElementNS(P,'p:clrMapOvr'),validOverride=validDoc.createElementNS(A,'a:overrideClrMapping');
  validOverride.setAttribute('tx2','dk2');validOverride.setAttribute('bg1','lt1');validWrap.appendChild(validOverride);validDoc.documentElement.appendChild(validWrap);valid.colorMap=validOverride;
  assert.ok(gradientEllipseArtwork(valid));
  const duplicate=validWrap.cloneNode(true);validDoc.documentElement.appendChild(duplicate);
  assert.equal(gradientEllipseArtwork(valid),null);
  const layout=fixture(),layoutDoc=layout.layoutDocs[0],layoutWrap=layoutDoc.createElementNS(P,'p:clrMapOvr'),layoutOverride=layoutDoc.createElementNS(A,'a:overrideClrMapping');
  layoutOverride.setAttribute('tx2','lt1');layoutOverride.setAttribute('bg1','lt1');layoutWrap.appendChild(layoutOverride);layoutDoc.documentElement.appendChild(layoutWrap);
  assert.match(gradientEllipseArtwork(layout).svg,/<stop offset="0.5" stop-color="#ffffff"\/>/);
  const slideWrap=layout.slideDoc.createElementNS(P,'p:clrMapOvr'),useMaster=layout.slideDoc.createElementNS(A,'a:masterClrMapping');
  slideWrap.appendChild(useMaster);layout.slideDoc.documentElement.appendChild(slideWrap);
  assert.match(gradientEllipseArtwork(layout).svg,/<stop offset="0.5" stop-color="#32bf80"\/>/);
  const missingLayout=fixture();missingLayout.layoutDocs=[];assert.equal(gradientEllipseArtwork(missingLayout),null);
});

test('marks a verified window system-color fallback so callers can warn that it is fixed',()=>{
  const systemTheme=theme.replace('<a:srgbClr val="FFFFFF"/>','<a:sysClr val="window" lastClr="FFFFFF"/>');
  const result=gradientEllipseArtwork(fixture({themeXml:systemTheme}));
  assert.ok(result);assert.equal(result.usesSystemColor,true);
  assert.match(result.svg,/stop-color="#d9d9d9"/);
  assert.equal(gradientEllipseArtwork(fixture()).usesSystemColor,false);
});

async function syntheticPresentation({extraEffect=false,invalidScheme=false}={}){
  const ppt=new PptxGenJS(),slide=ppt.addSlide();
  slide.addShape(ppt.ShapeType.ellipse,{x:1,y:2,w:1,h:1,objectName:'synthetic-circle',fill:{color:'CC3399'},line:{color:'8833CC',width:1}});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
  const slidePath='ppt/slides/slide1.xml';let slideXml=strFromU8(parts[slidePath]);
  const previous=slideXml.match(/<p:sp>.*?<p:cNvPr[^>]*name="synthetic-circle"[\s\S]*?<\/p:sp>/)?.[0];assert.ok(previous);
  const replacement=extraEffect?shape.replace('<p:spPr>','<p:spPr><a:effectLst><a:outerShdw/></a:effectLst>'):shape;
  slideXml=slideXml.replace(previous,replacement);parts[slidePath]=strToU8(slideXml);
  const themePath='ppt/theme/theme1.xml';let themeXml=strFromU8(parts[themePath]);
  const dark=invalidScheme?'<a:dk2><a:srgbClr val="not-a-color"/></a:dk2>':'<a:dk2><a:srgbClr val="32BF80"/></a:dk2>';
  const replacedDark=themeXml.replace(/<a:dk2>[\s\S]*?<\/a:dk2>/,dark);assert.notEqual(replacedDark,themeXml);themeXml=replacedDark;
  const replacedLight=themeXml.replace(/<a:lt1>[\s\S]*?<\/a:lt1>/,'<a:lt1><a:sysClr val="window" lastClr="C8C8C8"/></a:lt1>');assert.notEqual(replacedLight,themeXml);themeXml=replacedLight;
  themeXml=themeXml.replaceAll('<a:miter lim="800000"/>','');parts[themePath]=strToU8(themeXml);
  return zipSync(parts);
}

test('PPT import preserves an editable gradient ellipse and reports fixed system color',async()=>{
  const bytes=await syntheticPresentation(),strict=await readPptx(bytes);
  assert.equal(strict.status,'parsed',JSON.stringify(strict.diagnostics));
  const partial=await readPptx(bytes,{allowPartial:true});
  assert.equal(partial.status,'parsed',JSON.stringify(partial.diagnostics));
  assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_GRADIENT_NATIVE_PRESERVED'&&d.severity==='warning'));
  assert.ok(partial.diagnostics.some(d=>d.code==='PPTX_SYSTEM_COLOR_APPROXIMATED'&&d.severity==='warning'));
  assert.equal(partial.diagnostics.filter(d=>d.code==='PPTX_OBJECT_PLACEHOLDER').length,0);
  const image=partial.model.slides[0].nodes.find(node=>node.id==='synthetic-circle');
  assert.equal(image?.kind,'image');assert.equal(image.content.editableVector,undefined);
  assert.equal(image.content.preservedNative.kind,'gradientEllipse');
  assert.equal(partial.model.assets.find(asset=>asset.id===image.content.assetId)?.mime,'image/svg+xml');
  assert.match(exportHtml(partial.model).html,/data:image\/svg\+xml;base64,/);
});

test('PPT partial import does not replace ellipses with inherited effects or invalid theme colors',async()=>{
  for(const options of [{extraEffect:true},{invalidScheme:true}]){
    const result=await readPptx(await syntheticPresentation(options),{allowPartial:true});
    assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
    assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'));
    assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_GRADIENT_IMAGE_FALLBACK'));
  }
});

test('PPT analysis preview reports each gradient and fixed-system-color warning once',async()=>{
  const bytes=await syntheticPresentation();
  const {measured}=await runConversion({operation:'analyze-pptx',input:{bytes,options:{allowPartial:true}}});
  assert.equal(measured.diagnostics.filter(d=>d.severity==='error').length,0,JSON.stringify(measured.diagnostics));
  for(const code of ['PPTX_GRADIENT_NATIVE_PRESERVED','PPTX_SYSTEM_COLOR_APPROXIMATED']){
    const items=measured.diagnostics.filter(d=>d.code===code);
    assert.equal(items.length,1,JSON.stringify(measured.diagnostics));
    assert.equal(items[0].nodeId,'synthetic-circle');
  }
  assert.equal(measured.previews.length,1);
});

test('strict PPT to HTML to PPT preserves editable ellipse gradients',async()=>{
  const source=await readPptx(await syntheticPresentation());assert.equal(source.status,'parsed',JSON.stringify(source.diagnostics));
  const html=exportHtml(source.model).html,runtime=await createBrowserRuntime({capture:false});
  try{
    const measured=await measureInput(await readInput({html}),runtime);assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
    const output=await exportPptx(measured);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
    assert.equal(output.objectMap.find(o=>o.sourceNodeId==='synthetic-circle')?.support,'native-shape');
    const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
    assert.match(xml,/<a:prstGeom prst="ellipse"/);assert.equal((xml.match(/<a:gradFill/g)??[]).length,2);
  }finally{await runtime.close();}
});

test('HTML reinput stores the fallback in PPT as a picture, not an editable ellipse',async()=>{
  const result=gradientEllipseArtwork(fixture());assert.ok(result);
  const asset=resolveAsset('synthetic.svg',[{path:'synthetic.svg',mime:'image/svg+xml',bytes:Buffer.from(result.svg)}]);
  const model={version:1,sourceDigest:'a'.repeat(64),pptxSizeEmu:{width:9144000,height:5143500},assets:[asset],slides:[{id:'slide-1',widthCssPx:960,heightCssPx:540,background:{color:'#ffffff',image:'none'},nodes:[{id:'gradient-ellipse',kind:'image',boxCssPx:result.box,zOrder:0,content:{assetId:asset.id},style:{opacity:1},sourceRef:{slideId:'slide-1',elementId:'gradient-ellipse'},parentId:null}]}]};
  const html=exportHtml(model);assert.equal(html.status,'generated',JSON.stringify(html.diagnostics));assert.match(html.html,/data:image\/svg\+xml;base64,/);
  const runtime=await createBrowserRuntime({capture:false});
  try{
    const measured=await measureInput(await readInput({html:html.html}),runtime),output=await exportPptx(measured);
    assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
    assert.ok(output.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&/그림 객체/.test(d.message)));
    const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
    assert.match(xml,/<p:pic>/);assert.doesNotMatch(xml,/<a:prstGeom prst="ellipse"/);
    const checked=await readPptx(output.pptxBytes,{allowPartial:true});
    assert.equal(checked.status,'parsed',JSON.stringify(checked.diagnostics));
    assert.equal(checked.model.slides[0].nodes.filter(node=>node.kind==='image').length,1);
  }finally{await runtime.close();}
});
