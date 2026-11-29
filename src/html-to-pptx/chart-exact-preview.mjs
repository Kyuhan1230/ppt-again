import path from 'node:path';
import {createHash} from 'node:crypto';
import PptxGenJS from 'pptxgenjs';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {strToU8,zipSync} from 'fflate';
import {canvasSize,canvasDiagnostics} from './canvas.mjs';
import {createPackageBudget,unzipBudgeted} from './package-budget.mjs';
import {applyPreservedCharts,validatePreservedChart} from './preserved-chart.mjs';
import {renderPowerPointChartImages} from './powerpoint-chart-images.mjs';
import {validatePngStructure} from './png-duotone.mjs';

const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const REL='http://schemas.openxmlformats.org/package/2006/relationships';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const fail=(message,code='INPUT_INVALID')=>{throw Object.assign(new Error(message),{code});};
const check=(condition,message,code)=>{if(!condition)fail(message,code);};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
function parseXml(bytes){
 check(bytes instanceof Uint8Array,'임시 차트 파일에 필요한 부분이 없습니다.');
 let text;try{text=new TextDecoder('utf-8',{fatal:true}).decode(bytes);}catch{fail('임시 차트 파일의 인코딩이 잘못되었습니다.');}
 check(!/<!DOCTYPE|<!ENTITY/i.test(text),'임시 차트 파일에 DTD를 넣을 수 없습니다.');
 try{return new DOMParser({onError:()=>fail('임시 차트 XML이 잘못되었습니다.')}).parseFromString(text,'application/xml');}catch{fail('임시 차트 XML이 잘못되었습니다.');}
}
function canvas(geometry){
 check(geometry&&Number.isFinite(geometry.slideWidthCssPx)&&geometry.slideWidthCssPx>0&&geometry.slideWidthCssPx<=100000&&Number.isFinite(geometry.slideHeightCssPx)&&geometry.slideHeightCssPx>0&&geometry.slideHeightCssPx<=100000,'차트 장표 크기가 잘못되었습니다.');
 const slide={widthCssPx:geometry.slideWidthCssPx,heightCssPx:geometry.slideHeightCssPx},model={slides:[slide],...(geometry.pptxSizeEmu?{pptxSizeEmu:geometry.pptxSizeEmu}:{})},errors=canvasDiagnostics(model);
 check(!errors.length,'차트 장표의 실제 크기가 잘못되었습니다.');const size=canvasSize(model),box=geometry.boxCssPx;
 check(box&&['x','y','w','h'].every(k=>Number.isFinite(box[k]))&&box.w>0&&box.h>0&&Math.abs(box.x)<=slide.widthCssPx*10&&Math.abs(box.y)<=slide.heightCssPx*10&&box.w<=slide.widthCssPx*10&&box.h<=slide.heightCssPx*10,'차트 미리보기의 위치 또는 크기가 잘못되었습니다.');
 const inches=n=>Math.round(n*size.width/slide.widthCssPx)/914400;
 return {size,box:{x:inches(box.x),y:inches(box.y),w:inches(box.w),h:inches(box.h)}};
}
function background(value){
 if(value===undefined||value===null)return {color:'FFFFFF'};
 if(value==='transparent')return {color:'FFFFFF',transparency:100};
 let match=/^#([\da-f]{3}|[\da-f]{4}|[\da-f]{6}|[\da-f]{8})$/i.exec(value);
 if(match){let hex=match[1];if(hex.length===3||hex.length===4)hex=[...hex].map(c=>c+c).join('');const alpha=hex.length===8?parseInt(hex.slice(6),16)/255:1;return {color:hex.slice(0,6).toUpperCase(),transparency:(1-alpha)*100};}
 match=/^rgba?\(([^)]+)\)$/i.exec(value);
 if(match){const [r,g,b,a=1]=match[1].split(/[, /]+/).filter(Boolean).map(Number);if([r,g,b].every(x=>Number.isFinite(x)&&x>=0&&x<=255)&&Number.isFinite(a)&&a>=0&&a<=1)return {color:[r,g,b].map(x=>Math.round(x).toString(16).padStart(2,'0')).join('').toUpperCase(),transparency:(1-a)*100};}
 fail('차트 장표 배경색을 확인할 수 없습니다.');
}
function withoutPlaceholder(bytes){
 const parts=unzipBudgeted(bytes,{budget:createPackageBudget()}),slide=parseXml(parts['ppt/slides/slide1.xml']);
 check(slide.getElementsByTagNameNS(P,'pic').length===0,'이전 차트 미리보기를 분리하지 못했습니다.');
 const relPath='ppt/slides/_rels/slide1.xml.rels',doc=parseXml(parts[relPath]),root=doc.documentElement;
 check(root?.namespaceURI===REL&&root.localName==='Relationships','임시 차트 관계가 잘못되었습니다.');
 const images=[...root.childNodes].filter(node=>node.nodeType===1&&node.namespaceURI===REL&&node.localName==='Relationship'&&node.getAttribute('Type')===R+'/image');
 check(images.length===1&&!images[0].hasAttribute('TargetMode'),'임시 차트 이미지 관계가 잘못되었습니다.');
 const target=images[0].getAttribute('Target');check(/^\.\.\/media\/[^/]+\.png$/i.test(target),'임시 차트 이미지 경로가 잘못되었습니다.');
 const imagePath=path.posix.normalize(path.posix.join('ppt/slides',target));check(parts[imagePath] instanceof Uint8Array,'임시 차트 이미지가 없습니다.');
 for(const [name,bytes] of Object.entries(parts))if(name.endsWith('.rels')&&name!==relPath){
  const relations=parseXml(bytes);for(const item of relations.getElementsByTagNameNS(REL,'Relationship'))check(!item.getAttribute('Target').endsWith('/'+path.posix.basename(imagePath)),'임시 이미지가 다른 부분에서 사용됩니다.');
 }
 root.removeChild(images[0]);parts[relPath]=strToU8(new XMLSerializer().serializeToString(doc));delete parts[imagePath];
 check(Object.keys(parts).filter(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name)).length===1&&Object.keys(parts).filter(name=>name.endsWith('.xlsx')).length===1,'임시 파일에는 편집 차트와 통합 문서가 하나씩 있어야 합니다.');
 return zipSync(parts,{level:6});
}

// A private one-slide presentation is built from an already validated chart.
// Its old placeholder image is removed before the existing Office renderer is
// called; the original presentation and ChartData are never opened or queried.
export function createExactChartPreviewRenderer(geometry,{renderCharts=renderPowerPointChartImages,signal}={}){
 const layout=canvas(geometry),fill=background(geometry.backgroundColor);check(typeof renderCharts==='function','차트 미리보기 렌더러가 없습니다.');
 return async ({payload,previousPreviewBytes}={})=>{
  check(!signal?.aborted,'차트 미리보기 작업이 취소되었습니다.','ABORTED');
  const verified=validatePreservedChart(payload);check(previousPreviewBytes instanceof Uint8Array,'기존 차트 미리보기가 없습니다.');validatePngStructure(previousPreviewBytes);
  check(hash(previousPreviewBytes)===verified.previewSha256,'기존 차트 미리보기가 변경되었습니다.','PRESERVED_PREVIEW_CHANGED');
  const pptx=new PptxGenJS();pptx.defineLayout({name:'EXACT_CHART',width:layout.size.width/914400,height:layout.size.height/914400});pptx.layout='EXACT_CHART';
  const slide=pptx.addSlide();slide.background=fill;slide.addImage({...layout.box,data:'data:image/png;base64,'+Buffer.from(previousPreviewBytes).toString('base64'),objectName:'chart-preview'});
  const raw=new Uint8Array(await pptx.write({outputType:'uint8array'})),chart=applyPreservedCharts(raw,[{slideNumber:1,objectId:2,payload}]),isolated=withoutPlaceholder(chart);
  check(!signal?.aborted,'차트 미리보기 작업이 취소되었습니다.','ABORTED');
  let result;try{result=await renderCharts(isolated,[{slideNumber:1,shapeId:2}]);}catch(error){throw Object.assign(new Error('수정한 차트의 미리보기를 만들지 못했습니다.'),{code:error?.code??'POWERPOINT_EXPORT_FAILED'});}
  check(!signal?.aborted,'차트 미리보기 작업이 취소되었습니다.','ABORTED');
  const item=Array.isArray(result)&&result.length===1?result[0]:null;
  if(item?.errorCode)fail('수정한 차트의 미리보기를 만들지 못했습니다.',item.errorCode);
  check(item?.slideNumber===1&&item.shapeId===2&&item.bytes instanceof Uint8Array,'수정한 차트 미리보기 결과가 잘못되었습니다.','POWERPOINT_EXPORT_FAILED');
  validatePngStructure(item.bytes);return new Uint8Array(item.bytes);
 };
}
