import test from 'node:test';
import assert from 'node:assert/strict';
import {DOMParser} from '@xmldom/xmldom';
import {parseFragment} from 'parse5';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,strFromU8} from 'fflate';
import {readNativeTriangleEnds,validTriangleEnds,triangleMarkerMarkup,validTriangleMarker,applyNativeTriangleArrows} from '../src/html-to-pptx/native-triangle-arrows.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const parse=s=>new DOMParser().parseFromString(s,'application/xml').documentElement;
const line=`<a:ln xmlns:a="${A}" w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill><a:prstDash val="solid"/><a:round/><a:headEnd type="triangle" w="lg" len="lg"/><a:tailEnd type="none" w="lg" len="lg"/></a:ln>`;

test('strictly reads native triangle ends and their actual size settings',()=>{
 const result=readNativeTriangleEnds(parse(line),{shape:'straightConnector1',strokeWidth:2});assert.deepEqual(result,{begin:{width:'lg',length:'lg'}});assert.equal(validTriangleEnds(result),true);
 const medium=line.replace('type="triangle" w="lg" len="lg"','type="triangle"');assert.deepEqual(readNativeTriangleEnds(parse(medium),{shape:'line',strokeWidth:2}),{begin:{width:'med',length:'med'}});
 for(const xml of [line.replace('cap="flat"','cap="rnd"'),line.replace('<a:round/>','<a:round/><a:effectLst/>'),line.replace('w="lg" len="lg"','w="huge" len="lg"'),line.replace('<a:round/>','<a:round/><a:round/>'),line.replace('<a:schemeClr val="dk1"/>','<a:schemeClr val="dk1"/><a:srgbClr val="FF0000"/>')])assert.equal(readNativeTriangleEnds(parse(xml),{shape:'line',strokeWidth:2}),null);
 assert.equal(readNativeTriangleEnds(parse(line),{shape:'bentConnector3',strokeWidth:2}),null);assert.equal(readNativeTriangleEnds(parse(line),{shape:'line',strokeWidth:0}),null);
});

test('triangle marker uses bounded geometry and altered marker data is rejected',()=>{
 const end={width:'lg',length:'lg'},id='ppt-triangle-abc123';const markup=triangleMarkerMarkup(id,end);
 const element=parseFragment(`<svg>${markup}</svg>`).childNodes[0].childNodes[0];assert.equal(validTriangleMarker(element,id,end),true);
 const altered=parseFragment(`<svg>${markup.replace(' L 6 0',' L 9 0')}</svg>`).childNodes[0].childNodes[0];assert.equal(validTriangleMarker(altered,id,end),false);
 assert.throws(()=>triangleMarkerMarkup('x" onload="alert(1)',end));assert.throws(()=>triangleMarkerMarkup(id,{width:'big',length:'lg'}));
});

test('size-specific arrowheads remain part of the editable native line',async()=>{
 const p=new PptxGenJS(),s=p.addSlide();s.addShape(p.ShapeType.line,{x:1,y:1,w:3,h:1,line:{color:'FF0000',width:1.5,beginArrowType:'triangle',endArrowType:'triangle'},objectName:'line'});
 const bytes=new Uint8Array(await p.write({outputType:'uint8array'})),ends={begin:{width:'lg',length:'lg'},end:{width:'med',length:'sm'}},node={id:'line',kind:'line',style:{triangleEnds:ends}};
 const result=applyNativeTriangleArrows(bytes,[{pptSlideNumber:1,pptObjectId:2,node}]),xml=strFromU8(unzipSync(result)['ppt/slides/slide1.xml']);
 assert.match(xml,/<a:headEnd type="triangle" w="lg" len="lg"\/>/);assert.match(xml,/<a:tailEnd type="triangle" w="med" len="sm"\/>/);assert.doesNotMatch(xml,/<p:pic>/);
 assert.throws(()=>applyNativeTriangleArrows(bytes,[{pptSlideNumber:1,pptObjectId:2,node},{pptSlideNumber:1,pptObjectId:2,node}]));
 assert.throws(()=>applyNativeTriangleArrows(bytes,[{pptSlideNumber:1,pptObjectId:2,node:{...node,style:{triangleEnds:{begin:{width:'bad',length:'lg'}}}}}]));
});
