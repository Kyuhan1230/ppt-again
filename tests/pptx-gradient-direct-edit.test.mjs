import test from 'node:test';
import assert from 'node:assert/strict';
import {DOMParser} from '@xmldom/xmldom';
import {gradientEllipseArtwork} from '../src/html-to-pptx/gradient-ellipse.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main',P='http://schemas.openxmlformats.org/presentationml/2006/main';
const parse=s=>new DOMParser().parseFromString(s,'application/xml');
const shape=`<p:sp xmlns:p="${P}" xmlns:a="${A}"><p:nvSpPr><p:cNvPr id="2" name="editable"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="952500" y="1905000"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="50000"><a:srgbClr val="32BF80"/></a:gs><a:gs pos="100000"><a:srgbClr val="3049E8"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="0"/><a:tileRect/></a:gradFill><a:ln w="12700"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="D9D9D9"/></a:gs><a:gs pos="100000"><a:srgbClr val="F2F2F2"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:ln></p:spPr></p:sp>`;
const theme=`<a:theme xmlns:a="${A}"><a:themeElements><a:clrScheme name="synthetic"><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1></a:clrScheme><a:fmtScheme name="synthetic"><a:lnStyleLst/></a:fmtScheme></a:themeElements><a:objectDefaults/></a:theme>`;
function fixture(shapeXml=shape,themeXml=theme){
 const slideDoc=parse(`<p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>${shapeXml}</p:spTree></p:cSld></p:sld>`),themeDoc=parse(themeXml),masterDoc=parse(`<p:sldMaster xmlns:p="${P}" xmlns:a="${A}"><p:clrMap bg1="lt1"/></p:sldMaster>`);
 return {object:slideDoc.getElementsByTagNameNS(P,'sp')[0],box:{x:100,y:200,w:96,h:96},map:{sx:1,sy:1,tx:0,ty:0},slideDoc,layoutDocs:[parse(`<p:sldLayout xmlns:p="${P}" xmlns:a="${A}"/>`)],masterDoc,colorScheme:themeDoc.getElementsByTagNameNS(A,'clrScheme')[0],themeDoc};
}

test('a PowerPoint-edited native ellipse retains the new fill color and direction on reimport',()=>{
 const result=gradientEllipseArtwork(fixture());assert.ok(result);
 assert.equal(result.native.fill.angle,2700000);assert.equal(result.native.stroke.angle,5400000);
 assert.equal(result.native.fill.stops[0].color,'#ff0000');assert.match(result.svg,/id="fill" x1="0" y1="0" x2="1" y2="1"/);
});

test('unverified inherited defaults, text, gradients and geometry remain unsupported',()=>{
 for(const [shapeXml,themeXml] of [
  [shape,theme.replace('<a:objectDefaults/>','<a:objectDefaults><a:spDef><a:spPr><a:effectLst><a:glow/></a:effectLst></a:spPr></a:spDef></a:objectDefaults>')],
  [shape.replace('</p:sp>','<p:txBody><a:p><a:r><a:t>visible</a:t></a:r></a:p></p:txBody></p:sp>'),theme],
  [shape.replace('rotWithShape="1"','rotWithShape="0"'),theme],
  [shape.replace('<a:tileRect/>','<a:tileRect l="10"/>'),theme],
  [shape.replace('ang="2700000"','ang="21600000"'),theme],
  [shape.replace('pos="50000"','pos="0"'),theme],
  [shape.replace('val="FF0000"','val="notrgb"'),theme],
  [shape.replace('<a:srgbClr val="FF0000"/>','<a:srgbClr val="FF0000"/><a:srgbClr val="00FF00"/>'),theme],
 ])assert.equal(gradientEllipseArtwork(fixture(shapeXml,themeXml)),null);
});
