import {stretchImageFragment} from './math-table-fallback.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const XMLNS='http://www.w3.org/2000/xmlns/';
const fail=()=>{throw new Error('수식 그림의 원본 자르기 값이 잘못되었습니다.');};

function emptyRectangle(node,name){
 if(!node||node.nodeType!==1||node.namespaceURI!==A||node.localName!==name)fail();
 if([...node.childNodes].some(c=>c.nodeType!==3||c.data.trim()))fail();
}

function sourceCrop(node){
 if(!node)return {left:0,top:0,right:0,bottom:0};
 emptyRectangle(node,'srcRect');
 const names=new Set(['l','t','r','b']),values={l:0,t:0,r:0,b:0};
 for(const attr of [...node.attributes]){
  if(attr.namespaceURI===XMLNS)continue;
  if(attr.namespaceURI||!names.has(attr.name)||!/^\+?\d+$/.test(attr.value.trim()))fail();
  const n=Number(attr.value.trim());if(!Number.isSafeInteger(n)||n<0||n>=100000)fail();
  values[attr.name]=n;
 }
 if(values.l+values.r>=100000||values.t+values.b>=100000)fail();
 return {left:values.l,top:values.t,right:values.r,bottom:values.b};
}

// Source cropping happens before the image is stretched into the shape. The
// fragment's crop is relative to that already-cropped image, so compose both
// percentages back into coordinates of the original PNG.
export function composeMathImageFragment(box,{fillRect=null,srcRect=null}={}){
 if(!box||!['x','y','w','h'].every(k=>Number.isFinite(box[k])&&Math.abs(box[k])<=10000000000)||box.w<=0||box.h<=0)fail();
 if(fillRect)emptyRectangle(fillRect,'fillRect');
 const src=sourceCrop(srcRect),fragment=stretchImageFragment(box,fillRect);if(!fragment)return null;
 const relative=fragment.crop,availableW=100000-src.left-src.right,availableH=100000-src.top-src.bottom;
 const crop={
  left:Math.round(src.left+availableW*relative.left/100000),
  top:Math.round(src.top+availableH*relative.top/100000),
  right:Math.round(src.right+availableW*relative.right/100000),
  bottom:Math.round(src.bottom+availableH*relative.bottom/100000)
 };
 if(Object.values(crop).some(n=>!Number.isSafeInteger(n)||n<0||n>=100000)||crop.left+crop.right>=100000||crop.top+crop.bottom>=100000)fail();
 return {box:fragment.box,crop};
}
