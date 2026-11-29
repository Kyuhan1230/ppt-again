import test from 'node:test';
import assert from 'node:assert/strict';
import {deflateSync,crc32} from 'node:zlib';
import {equationPreviewBottomCrop} from '../src/html-to-pptx/equation-preview-crop.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const equation=paint=>({version:1,shapePrXml:`<p:spPr xmlns:p="${P}" xmlns:a="${A}"><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${paint}</p:spPr>`,txBodyXml:`<p:txBody xmlns:p="${P}" xmlns:a="${A}" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="${M}"><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></p:txBody>`});
const solid='<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>';
const chunk=(type,data)=>{const b=Buffer.alloc(12+data.length);b.writeUInt32BE(data.length);b.write(type,4,'ascii');data.copy(b,8);b.writeUInt32BE(crc32(b.subarray(4,8+data.length)),8+data.length);return b;};
function png({width=4,height=10,transparentRows=2,indexed=true,partial=false,filter=0}={}){
 const header=Buffer.alloc(13);header.writeUInt32BE(width);header.writeUInt32BE(height,4);header[8]=8;header[9]=indexed?3:6;
 const rows=[],bpp=indexed?1:4;let previous=Buffer.alloc(width*bpp);
 for(let y=0;y<height;y++){
  const raw=Buffer.alloc(width*bpp),row=Buffer.alloc(1+width*bpp);row[0]=filter;
  for(let x=0;x<width;x++){const clear=y>=height-transparentRows&&!(partial&&x===0);if(indexed)raw[x]=clear?1:0;else{raw[x*4]=200;raw[x*4+3]=clear?0:255;}}
  for(let x=0;x<raw.length;x++){
   const a=x>=bpp?raw[x-bpp]:0,b=previous[x],c=x>=bpp?previous[x-bpp]:0,p=a+b-c,pa=Math.abs(p-a),pb=Math.abs(p-b),pc=Math.abs(p-c);
   const prediction=filter===0?0:filter===1?a:filter===2?b:filter===3?Math.floor((a+b)/2):pa<=pb&&pa<=pc?a:pb<=pc?b:c;
   row[1+x]=(raw[x]-prediction+256)&255;
  }
  previous=raw;rows.push(row);
 }
 return Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),chunk('IHDR',header),...(indexed?[chunk('PLTE',Buffer.from([255,255,255,0,0,0])),chunk('tRNS',Buffer.from([255,0]))]:[]),chunk('IDAT',deflateSync(Buffer.concat(rows))),chunk('IEND',Buffer.alloc(0))]);
}

test('crops only fully transparent trailing rows from a verified opaque rectangle',()=>{
 for(const indexed of [true,false])for(const filter of [0,1,2,3,4])
  assert.deepEqual(equationPreviewBottomCrop(equation(solid),png({indexed,filter})),{left:0,top:0,right:0,bottom:20000});
});
test('transparent shapes, transparent strokes and partially opaque rows are never cropped',()=>{
 assert.equal(equationPreviewBottomCrop(equation('<a:noFill/>'),png()),null);
 assert.equal(equationPreviewBottomCrop(equation('<a:noFill/><a:ln><a:solidFill><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:ln>'),png()),null);
 assert.equal(equationPreviewBottomCrop(equation(solid),png({partial:true})),null);
});
test('an opaque rectangular outline qualifies but unexpectedly large blank margins do not',()=>{
 const outlined=equation('<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>');
 assert.deepEqual(equationPreviewBottomCrop(outlined,png()),{left:0,top:0,right:0,bottom:20000});
 assert.equal(equationPreviewBottomCrop(outlined,png({transparentRows:3})),null);
 assert.equal(equationPreviewBottomCrop(outlined,png({transparentRows:10})),null);
});
test('invalid equation payload and damaged PNG are rejected',()=>{
 assert.throws(()=>equationPreviewBottomCrop({...equation(solid),shapePrXml:'<!DOCTYPE a>'+equation(solid).shapePrXml},png()));
 const bytes=png();bytes[40]^=1;assert.throws(()=>equationPreviewBottomCrop(equation(solid),bytes));
});
