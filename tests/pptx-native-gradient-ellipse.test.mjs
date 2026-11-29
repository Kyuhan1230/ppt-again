import test from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,strFromU8} from 'fflate';
import {gradientEllipseSvg,validGradientEllipseDescriptor,bindGradientEllipsePreview,validateGradientEllipsePreview,applyNativeGradientEllipses} from '../src/html-to-pptx/native-gradient-ellipse.mjs';

const descriptor={version:1,width:96,height:96,strokeWidth:4/3,
 fill:{angle:5400000,scaled:0,stops:[{pos:0,color:'#e62848'},{pos:50000,color:'#32bf80'},{pos:100000,color:'#3049e8'}]},
 stroke:{angle:5400000,scaled:0,stops:[{pos:0,color:'#d9d9d9'},{pos:100000,color:'#f2f2f2'}]}};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
function context(value=descriptor){
 const bytes=new Uint8Array(Buffer.from(gradientEllipseSvg(value))),asset={id:'asset-'+sha(bytes),mime:'image/svg+xml',sha256:sha(bytes),bytes};
 const node={id:'gradient-ellipse',kind:'image',boxCssPx:{x:100-value.strokeWidth/2,y:200-value.strokeWidth/2,w:value.width+value.strokeWidth,h:value.height+value.strokeWidth},content:{assetId:asset.id},style:{opacity:1},sourceRef:{slideId:'slide-1',elementId:'gradient-ellipse'},parentId:null};
 return {node,asset};
}

test('canonical preview binds the precise fill, outline, angle and dimensions',()=>{
 assert.equal(validGradientEllipseDescriptor(descriptor),true);
 const {node,asset}=context(),payload=bindGradientEllipsePreview(descriptor,node,asset);
 assert.deepEqual(validateGradientEllipsePreview(payload,node,asset).descriptor,descriptor);
 const svg=Buffer.from(asset.bytes).toString('utf8');assert.match(svg,/<stop offset="0\.5" stop-color="#32bf80"\/>/);assert.match(svg,/id="stroke"/);
 const horizontal={...descriptor,fill:{...descriptor.fill,angle:0}};assert.match(gradientEllipseSvg(horizontal),/id="fill" x1="0" y1="0" x2="1" y2="0"/);
 for(const malformed of [
  {...descriptor,width:NaN}, {...descriptor,strokeWidth:0}, {...descriptor,height:30},
  {...descriptor,fill:{...descriptor.fill,angle:-1}}, {...descriptor,fill:{...descriptor.fill,stops:[{pos:0,color:'#000000'},{pos:100000,color:'red"/><script/>'}]}},
  {...descriptor,stroke:{...descriptor.stroke,stops:[{pos:0,color:'#000000'},{pos:50000,color:'#ffffff'}]}},
  {...descriptor,extra:'unexpected'},
 ])assert.equal(validGradientEllipseDescriptor(malformed),false);
});

test('changed visible preview, crop, geometry or appearance never restores stale gradient data',()=>{
 const {node,asset}=context(),payload=bindGradientEllipsePreview(descriptor,node,asset);
 const attempts=[
  [{...node,boxCssPx:{...node.boxCssPx,w:node.boxCssPx.w+2}},asset],
  [{...node,content:{...node.content,crop:{left:1000,right:0,top:0,bottom:0}}},asset],
  [{...node,style:{...node.style,opacity:.5}},asset],
  [{...node,style:{...node.style,equationEffects:{filter:'blur(2px)'}}},asset],
  [node,{...asset,bytes:new Uint8Array(Buffer.from('<svg/>')),sha256:sha(Buffer.from('<svg/>'))}],
 ];
 for(const [changed,image] of attempts)assert.throws(()=>validateGradientEllipsePreview(payload,changed,image),/미리보기|preview/i);
 const moved={...node,boxCssPx:{...node.boxCssPx,x:node.boxCssPx.x+20,y:node.boxCssPx.y+10}};
 assert.ok(validateGradientEllipsePreview(payload,moved,asset));
});

test('PowerPoint output is a native ellipse with independently editable gradients',async()=>{
 const {node,asset}=context(),payload=bindGradientEllipsePreview(descriptor,node,asset),p=new PptxGenJS(),s=p.addSlide();
 s.addImage({x:node.boxCssPx.x/96,y:node.boxCssPx.y/96,w:node.boxCssPx.w/96,h:node.boxCssPx.h/96,data:'data:image/svg+xml;base64,'+Buffer.from(asset.bytes).toString('base64'),objectName:node.id});
 const bytes=new Uint8Array(await p.write({outputType:'uint8array'}));
 const output=applyNativeGradientEllipses(bytes,[{pptSlideNumber:1,pptObjectId:2,payload,node,asset}],.75);
 const xml=strFromU8(unzipSync(output)['ppt/slides/slide1.xml']);assert.doesNotMatch(xml,/<p:pic>/);assert.match(xml,/<a:prstGeom prst="ellipse"/);
 assert.equal((xml.match(/<a:gradFill/g)??[]).length,2);assert.match(xml,/<a:gs pos="50000"><a:srgbClr val="32BF80"/);assert.match(xml,/<a:lin ang="5400000" scaled="0"/);
 const changed={...node,boxCssPx:{...node.boxCssPx,h:node.boxCssPx.h+1}};
 assert.throws(()=>applyNativeGradientEllipses(bytes,[{pptSlideNumber:1,pptObjectId:2,payload,node:changed,asset}],.75));
 assert.throws(()=>applyNativeGradientEllipses(bytes,[{pptSlideNumber:1,pptObjectId:2,payload,node,asset},{pptSlideNumber:1,pptObjectId:2,payload,node,asset}],.75));
});
