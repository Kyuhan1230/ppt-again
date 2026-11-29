import {inflateSync} from 'node:zlib';
import {DOMParser} from '@xmldom/xmldom';
import {validateNativeEquation} from './native-equations.mjs';
import {validatePngStructure} from './png-duotone.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const child=(n,name)=>elements(n).find(c=>c.namespaceURI===A&&c.localName===name);

function opaqueSolid(fill){
 const color=child(fill,'srgbClr');if(!color||elements(fill).length!==1)return false;
 const alphas=elements(color).filter(c=>c.namespaceURI===A&&c.localName==='alpha');
 return alphas.length===0||alphas.length===1&&alphas[0].getAttribute('val')==='100000';
}
function hasOpaqueRectangle(payload){
 // This validation rejects foreign XML, relationships, malformed geometry,
 // theme references that are not resolved here, and unsupported effects.
 validateNativeEquation(payload);
 const doc=new DOMParser({onError:()=>{throw new Error('수식 도형을 확인할 수 없습니다.');}}).parseFromString(payload.shapePrXml,'application/xml'),pr=doc.documentElement;
 const geometry=child(pr,'prstGeom');if(geometry?.getAttribute('prst')!=='rect')return false;
 if(opaqueSolid(child(pr,'solidFill')))return true;
 const line=child(pr,'ln');if(!line||line.hasAttribute('w')&&Number(line.getAttribute('w'))<=0)return false;
 return opaqueSolid(child(line,'solidFill'));
}
function paeth(a,b,c){const p=a+b-c,pa=Math.abs(p-a),pb=Math.abs(p-b),pc=Math.abs(p-c);return pa<=pb&&pa<=pc?a:pb<=pc?b:c;}

// Only non-interlaced RGBA/greyscale-alpha and indexed PNGs are interpreted.
// Other valid PNGs are left unchanged. Decoding is bounded by the structural
// validator and by the exact inflated row size.
function trailingTransparentRows(bytes){
 const input=Buffer.from(bytes),width=input.readUInt32BE(16),height=input.readUInt32BE(20),depth=input[24],type=input[25];
 if(input[28]!==0||!(type===3&&[1,2,4,8].includes(depth)||[4,6].includes(type)&&depth===8))return null;
 let offset=8,palette=null,transparency=null,seenData=false;const chunks=[];
 while(offset<input.length){
  const length=input.readUInt32BE(offset),name=input.toString('ascii',offset+4,offset+8),data=input.subarray(offset+8,offset+8+length);
  if(name==='PLTE')palette=data;
  if(name==='tRNS'){if(transparency||seenData||type!==3)throw new Error('PNG 투명도 정보가 잘못되었습니다.');transparency=data;}
  if(name==='IDAT'){seenData=true;chunks.push(data);}
  offset+=length+12;if(name==='IEND')break;
 }
 if(type===3&&(!palette||!transparency))return null;
 if(type===3&&transparency.length>palette.length/3)throw new Error('PNG 투명도 정보가 잘못되었습니다.');
 const channels=type===6?4:type===4?2:1,stride=Math.ceil(width*channels*depth/8),bpp=type===3?1:channels,expected=(stride+1)*height;
 if(!Number.isSafeInteger(expected)||expected>128*1024*1024)throw new Error('PNG 크기 제한을 초과했습니다.');
 const compressed=Buffer.concat(chunks);let inflated;
 try{const result=inflateSync(compressed,{maxOutputLength:expected+1,info:true});if(result.engine.bytesWritten!==compressed.length)throw Error();inflated=result.buffer;}catch{throw new Error('PNG 이미지의 압축 데이터가 잘못되었습니다.');}
 if(inflated.length!==expected)throw new Error('PNG 이미지 크기가 잘못되었습니다.');
 let previous=Buffer.alloc(stride),current=Buffer.alloc(stride),pos=0,trailing=0;
 for(let y=0;y<height;y++){
  const filter=inflated[pos++];if(filter>4)throw new Error('PNG 이미지 필터가 잘못되었습니다.');
  for(let x=0;x<stride;x++){
   const a=x>=bpp?current[x-bpp]:0,b=previous[x],c=x>=bpp?previous[x-bpp]:0;
   const predict=filter===0?0:filter===1?a:filter===2?b:filter===3?Math.floor((a+b)/2):paeth(a,b,c);
   current[x]=(inflated[pos++]+predict)&255;
  }
  let transparent=true;
  for(let x=0;x<width&&transparent;x++){
   let alpha;
   if(type===6)alpha=current[x*4+3];else if(type===4)alpha=current[x*2+1];else{
    const bit=x*depth,index=(current[bit>>3]>>(8-depth-(bit%8)))&((1<<depth)-1);
    alpha=index<transparency.length?transparency[index]:255;
   }
   if(alpha!==0)transparent=false;
  }
  trailing=transparent?trailing+1:0;[previous,current]=[current,previous];
 }
 return {height,trailing};
}

// Office can append a few fully transparent rows to a shape export. An opaque
// rectangle ensures those rows lie outside the painted shape rather than in a
// transparent text box. The small margin cap keeps ambiguous exports intact.
export function equationPreviewBottomCrop(payload,bytes){
 const eligible=hasOpaqueRectangle(payload);validatePngStructure(bytes);if(!eligible)return null;
 const rows=trailingTransparentRows(bytes);if(!rows||!rows.trailing||rows.trailing>=rows.height||rows.trailing>64||rows.trailing>rows.height*.2)return null;
 return {left:0,top:0,right:0,bottom:Math.round(rows.trailing/rows.height*100000)};
}
