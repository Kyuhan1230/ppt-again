import {parseHtml as parse} from './html-parser.mjs';
import * as cssTree from 'css-tree';
import {assetPath, resolveAsset, sha256} from './assets.mjs';
import {diagnostic} from './model.mjs';
import {readChartDeclarations} from './chart-input.mjs';
import {chartText} from './charts.mjs';
import {readEmbeddedSlideData} from './embedded-slide-data.mjs';
import {validInlinePresetVector,recoverPresetVector} from './preset-vector.mjs';
import {validTransition} from './transitions.mjs';
import {readPreservedNativeDeclarations} from './preserved-native-input.mjs';
import {readLineEffectsDeclarations} from './line-effects-input.mjs';
import {validSizePolicy} from './size-policy-input.mjs';
import {MIN_SLIDE_EMU,MAX_SLIDE_EMU} from './canvas.mjs';
import {HTML_INPUT_MAX_BYTES} from './input-limits.mjs';

export const attribute = (node, name) => node.attrs?.find(a => a.name === name)?.value;
export function* walkHtml(node) { yield node; for (const child of node.childNodes ?? []) yield* walkHtml(child); }
const nodeText = node => (node.childNodes ?? []).filter(n=>n.nodeName==='#text').map(n=>n.value).join('');
const location = node => ({sourceRef:{path:`${node.tagName ?? node.nodeName}@${node.sourceCodeLocation?.startOffset ?? 0}`}});

export async function readInput({html, assets: provided = [], slideSelector = null, allowTableOverlay = false, sizePolicy} = {},{allowEmbedded=true}={}) {
  const original = typeof html === 'string' ? html : '';
  const input = {schemaVersion:1,profile:'static-slides-v1',source:{html:original,sha256:sha256(original),slideSelector},
    assets:[],project:null,diagnostics:[],styles:[],fontFaces:[],assetRefs:[],charts:[],allowTableOverlay:allowTableOverlay===true};
  const fail = (code,message,loc,severity) => input.diagnostics.push(diagnostic(code,message,loc,severity));
  if(sizePolicy!==undefined){
    if(!validSizePolicy(sizePolicy))fail('INPUT_INVALID','장표 크기 정책이 올바르지 않습니다.');
    else input.sizePolicy={...sizePolicy};
  }
  if (!original.trim() || Buffer.byteLength(original)>HTML_INPUT_MAX_BYTES) { fail('INPUT_INVALID','HTML 문자열이 없거나 16MiB를 초과합니다.'); return input; }
  if (slideSelector !== null && (typeof slideSelector!=='string'||!slideSelector.trim())) fail('INPUT_INVALID','장표 선택자는 비어 있지 않은 문자열이어야 합니다.');
  if (!Array.isArray(provided)) { fail('INPUT_INVALID','제공 자산 목록은 배열이어야 합니다.'); provided=[]; }
  const paths = new Set(); let total = 0;
  for (const a of provided) {
    try {
      const p=assetPath(a.path);if(paths.has(p))throw new Error(`중복 자산 경로: ${p}`);paths.add(p);
      if (!(a.bytes instanceof Uint8Array)) throw new Error(`자산 바이트가 없습니다: ${p}`);
      total+=a.bytes.length;
    } catch(e) { fail('INPUT_INVALID',e.message,{sourceRef:{path:'assets'}}); }
  }
  if(total>64*1024*1024) { fail('INPUT_INVALID','제공 자산의 총 크기가 64MiB를 초과합니다.'); return input; }
  if(input.diagnostics.some(d=>d.severity==='error'))return input;
  // Keep a digest of the entire supplied asset mapping, including unreferenced
  // entries, so a later inspection cannot reuse a stale selection silently.
  input.source.providedAssetsHash=sha256(JSON.stringify(provided.map(a=>[assetPath(a.path),sha256(a.bytes)]).sort((a,b)=>a[0].localeCompare(b[0]))));
  const tree = parse(original,{sourceCodeLocationInfo:true}),nodes=[...walkHtml(tree)];
  if(allowEmbedded&&!slideSelector&&!nodes.some(n=>attribute(n,'data-slide')!==undefined||attribute(n,'data-slidehandoff')!==undefined)){
    const embedded=readEmbeddedSlideData(tree);
    if(embedded.matched){
      input.embeddedSlides=[];input.diagnostics.push(...embedded.diagnostics);const sharedAssets=new Map(),faces=new Map();
      for(const [index,document] of embedded.documents.entries()){
        const child=await readInput({html:document.html,assets:[...provided,...document.assets],allowTableOverlay},{allowEmbedded:false});
        child.assets=child.assets.map(asset=>{if(!sharedAssets.has(asset.id))sharedAssets.set(asset.id,asset);return sharedAssets.get(asset.id);});
        for(const face of child.fontFaces){const key=JSON.stringify([face.family,face.weight,face.style,face.assetIds,face.unicodeRange]);if(!faces.has(key))faces.set(key,face);}
        input.diagnostics.push(...child.diagnostics.map(d=>({...d,slideId:`slide-${index+1}`,sourceRef:{...d.sourceRef,path:`embedded.pages[${index}].${d.sourceRef?.path??''}`}})));input.embeddedSlides.push(child);
      }
      input.assets=[...sharedAssets.values()];input.fontFaces=[...faces.values()];return input;
    }
  }
  const byId = new Map();
  const addAsset = (url,loc,usage='image',basePath=null) => {
    try {
      const a=resolveAsset(url,provided,{basePath});
      if ((usage==='image' && !a.mime.startsWith('image/')) || (usage==='font'&&!a.mime.startsWith('font/')) || (usage==='stylesheet'&&a.mime!=='text/css')) throw new Error('자산의 용도와 MIME이 다릅니다.');
      if(!byId.has(a.id)){byId.set(a.id,a);input.assets.push(a);}
      input.assetRefs.push({...loc,url,basePath,assetId:a.id,usage}); return a;
    } catch(e) { fail(usage==='font'?'FONT_UNAVAILABLE':'ASSET_MISSING',e.message,loc); return null; }
  };
  const scanCss = (css,loc,basePath=null) => {
    input.styles.push({css,...loc,basePath});
    try {
      const ast=cssTree.parse(css);
      cssTree.walk(ast,function(n){
        if(n.type==='Atrule'&&n.name.toLowerCase()==='import')fail('UNSUPPORTED_OBJECT','CSS @import는 제공된 단일 스타일시트로 합쳐 주세요.',loc);
        if(n.type==='Atrule'&&n.name.toLowerCase()==='font-face') {
          const declarations={},assetIds=[],localNames=[];let hasLocal=false;
          n.block?.children.forEach(d=>{if(d.type==='Declaration')declarations[d.property.toLowerCase()]=cssTree.generate(d.value);});
          cssTree.walk(n,child=>{
            if(child.type==='Function'&&child.name.toLowerCase()==='local'){hasLocal=true;const args=child.children?.toArray()??[];if(args.length===1&&args[0].type==='String')localNames.push(args[0].value);}
            if(child.type==='Url'){const asset=addAsset(child.value,loc,'font',basePath);if(asset&&!assetIds.includes(asset.id))assetIds.push(asset.id);}
          });
          const family=(declarations['font-family']??'').replace(/^["']|["']$/g,''),weight=declarations['font-weight']??'normal',style=declarations['font-style']??'normal';
          const selfLocal=localNames.length===1&&localNames[0]===family&&declarations.src===`local(${JSON.stringify(family)})`&&assetIds.length===0&&['normal','400'].includes(weight)&&style==='normal'&&Object.keys(declarations).every(k=>['font-family','src','font-weight','font-style'].includes(k));
          input.fontFaces.push({family,weight,style,selfLocal,
            unicodeRange:declarations['unicode-range']??null,stretch:declarations['font-stretch']??'normal',hasLocal,assetIds,
            adjusted:['size-adjust','ascent-override','descent-override','line-gap-override'].some(key=>key in declarations),css:cssTree.generate(n),...loc});
          return this.skip;
        }
        if(n.type==='Url'&&!n.value.startsWith('#')) addAsset(n.value,loc,this.atrule?.name.toLowerCase()==='font-face'?'font':'image',basePath);
      });
    }catch(e){fail('INPUT_INVALID',`CSS를 해석할 수 없습니다: ${e.message}`,loc);}
  };
  const chartInput=readChartDeclarations(tree);input.charts=chartInput.charts;input.diagnostics.push(...chartInput.diagnostics);
  const insideChart=node=>{for(let p=node.parentNode;p;p=p.parentNode)if(p.tagName==='figure'&&attribute(p,'data-chart-id')!==undefined)return true;return false;};
  if(input.charts.length){
    let characters=input.charts.flatMap(c=>chartText(c.content)).reduce((sum,text)=>sum+text.length,0);
    for(const node of nodes)if(node.nodeName==='#text'&&!['script','style'].includes(node.parentNode?.tagName)&&!insideChart(node))characters+=node.value.length;
    if(characters>2000000)fail('LIMIT_EXCEEDED','차트와 본문의 전체 문구가 2,000,000자를 초과합니다.');
  }
  const generated=nodes.find(n=>n.tagName==='html'&&attribute(n,'data-slidehandoff')!==undefined);
  const preserved=readPreservedNativeDeclarations(tree);
  input.diagnostics.push(...preserved.diagnostics);
  if(preserved.objects.length&&!generated)fail('INPUT_INVALID','보존된 차트와 수식은 이 프로그램에서 만든 장표 HTML에서만 사용할 수 있습니다.');
  input.preservedNative=generated?preserved.objects:[];
  const lineEffects=readLineEffectsDeclarations(tree);
  input.diagnostics.push(...lineEffects.diagnostics);
  if(lineEffects.objects.length&&!generated)fail('INPUT_INVALID','보존된 선 효과는 이 프로그램에서 만든 장표 HTML에서만 사용할 수 있습니다.');
  input.lineEffects=generated?lineEffects.objects:[];
  if(generated){
    const version=attribute(generated,'data-slidehandoff');
    if(!['1','2'].includes(version))fail('INPUT_INVALID','지원하지 않는 Slidehandoff HTML 버전입니다.');
    else input.profile=`editable-slides-v${version}`;
    const roots=nodes.filter(n=>attribute(n,'data-slide')!==undefined);
    input.declaredSlideCount=roots.length;
    if(!roots.length||roots.length>200)fail('INPUT_INVALID','장표는 1~200장이어야 합니다.');
    input.pptxSizeEmu={width:Number(attribute(roots[0]??{},'data-ppt-width-emu')),height:Number(attribute(roots[0]??{},'data-ppt-height-emu'))};
    if(!Object.values(input.pptxSizeEmu).every(n=>Number.isSafeInteger(n)&&n>=MIN_SLIDE_EMU&&n<=MAX_SLIDE_EMU))fail('INPUT_INVALID','원본 PPT 장표 크기는 각 변이 1~56인치여야 합니다.');
    if(roots.some(n=>Number(attribute(n,'data-ppt-width-emu'))!==input.pptxSizeEmu.width||Number(attribute(n,'data-ppt-height-emu'))!==input.pptxSizeEmu.height))fail('INPUT_INVALID','PPT 크기 메타데이터가 장표마다 다릅니다.');
  }
  const dataNodes=nodes.filter(n=>n.tagName==='script'&&attribute(n,'id')==='project-data');
  if(dataNodes.length) {
    if(input.charts.length){fail('UNSUPPORTED_OBJECT','project-data 안의 차트 선언은 아직 지원하지 않습니다.');return input;}
    if(generated){fail('INPUT_INVALID','현재 HTML과 project-data를 동시에 입력할 수 없습니다.');return input;}
    input.profile='project-data-v1';
    if(dataNodes.length!==1)fail('INPUT_INVALID','project-data 스크립트는 한 개여야 합니다.',location(dataNodes[0]));
    else {
      try { input.project=JSON.parse(nodeText(dataNodes[0])); }
      catch { fail('INPUT_INVALID','project-data의 JSON이 올바르지 않습니다.',location(dataNodes[0])); }
    }
  }
  // A presentation-sized outer SVG already declares its slide coordinate system.
  // Keep explicit HTML roots authoritative; small toolbar icons are not slides.
  if(input.profile==='static-slides-v1'&&!slideSelector&&!nodes.some(n=>attribute(n,'data-slide')!==undefined)) {
    const roots=nodes.filter(n=>{
      if(n.tagName!=='svg'||insideChart(n))return false;
      for(let p=n.parentNode;p;p=p.parentNode)if(p.tagName==='svg')return false;
      const v=(attribute(n,'viewBox')??'').trim().split(/[ ,]+/).map(Number);
      return v.length===4&&v.every(Number.isFinite)&&v[2]>=300&&v[3]>=200;
    });
    if(roots.length){input.profile='svg-slides-v1';input.svgRootPaths=roots.map(n=>location(n).sourceRef.path);}
  }
  for(const n of nodes) {
    if(insideChart(n))continue; // The chart display is regenerated from its JSON, never reused.
    if(attribute(n,'data-pptx-transition')!==undefined){try{if(n.tagName!=='section'||attribute(n,'data-slide')===undefined||!validTransition(JSON.parse(attribute(n,'data-pptx-transition'))))throw new Error();}catch{fail('INPUT_INVALID','화면 전환 설정이 올바르지 않습니다.',location(n));}}
    if(n.tagName==='svg'&&attribute(n,'data-preset-vector')!==undefined&&!validInlinePresetVector(n))fail('INPUT_INVALID','SVG 도형의 경로, 숫자 또는 색상이 지원 범위를 벗어났습니다.',location(n));
    if(generated&&n.tagName==='svg'&&attribute(n,'data-pptx-vector')!==undefined){
      const vector=recoverPresetVector(n);let parent=n.parentNode;while(parent&&attribute(parent,'data-slide')===undefined)parent=parent.parentNode;
      if(vector&&parent){input.presetVectors??=[];input.presetVectors.push({slideId:attribute(parent,'data-slide-id'),nodeId:attribute(n,'data-source-id'),vector});}
    }
    if(n.tagName==='style')scanCss(nodeText(n),location(n));
    if(n.tagName==='link'&&attribute(n,'rel')?.toLowerCase().split(/\s+/).includes('stylesheet')) {
      const a=addAsset(attribute(n,'href'),location(n),'stylesheet');if(a)scanCss(Buffer.from(a.bytes).toString('utf8'),location(n),a.path);
    }
    if(attribute(n,'style'))scanCss(`x{${attribute(n,'style')}}`,location(n));
    if(input.profile!=='project-data-v1'&&n.tagName==='img')addAsset(attribute(n,'src'),location(n));
    if(input.profile!=='project-data-v1'&&n.tagName==='image'&&n.namespaceURI==='http://www.w3.org/2000/svg')addAsset(attribute(n,'href'),location(n));
  }
  const p=input.project;
  if(input.profile==='project-data-v1'&&p!==null) {
    if(typeof p!=='object'||Array.isArray(p)||p.version!==1||!Array.isArray(p.slides)||!p.slides.length) {
      fail('INPUT_INVALID','project-data v1의 장표 목록이 필요합니다.',{sourceRef:{path:'project-data'}});input.project=null;return input;
    }
    for(const k of ['width','height'])if(!Number.isFinite(p[k])||p[k]<=0)fail('INPUT_INVALID',`장표 ${k}는 양수여야 합니다.`,{sourceRef:{path:`project-data.${k}`}});
    const slideIds=new Set();
    for(const [i,s] of p.slides.entries()) {
      if(!s||typeof s!=='object'){fail('INPUT_INVALID','잘못된 장표입니다.',{sourceRef:{path:`project-data.slides[${i}]`}});continue;}
      const loc={slideId:s.id??null,sourceRef:{slideId:s.id??null,path:`project-data.slides[${i}]`}};
      if(typeof s.id!=='string'||!s.id||slideIds.has(s.id))fail('INPUT_INVALID','장표 ID가 없거나 중복됩니다.',loc);slideIds.add(s.id);
      if(!Array.isArray(s.nodes)){fail('INPUT_INVALID','장표 객체 목록이 없습니다.',loc);continue;}
      const ids=new Set();
      for(const [j,n] of s.nodes.entries()) {
        if(!n||typeof n!=='object'){fail('INPUT_INVALID','잘못된 객체입니다.',{...loc,sourceRef:{...loc.sourceRef,path:`${loc.sourceRef.path}.nodes[${j}]`}});continue;}
        const at={slideId:s.id??null,nodeId:n.id??null,sourceRef:{slideId:s.id??null,elementId:n.id??null,path:`${loc.sourceRef.path}.nodes[${j}]`}};
        if(typeof n.id!=='string'||!n.id||ids.has(n.id))fail('INPUT_INVALID','객체 ID가 없거나 중복됩니다.',at);ids.add(n.id);
        for(const k of ['x','y','w','h'])if(!Number.isFinite(n[k])||(['w','h'].includes(k)&&(n.type==='line'?n[k]<0:n[k]<=0)))fail('INPUT_INVALID',`객체 ${k} 좌표/크기가 올바르지 않습니다.`,at);
        if(!['text','shape','line','svg','image'].includes(n.type))fail('UNSUPPORTED_OBJECT',`지원하지 않는 객체 종류: ${n.type}`,at);
        if(n.rotation)fail('UNSUPPORTED_OBJECT','회전 객체는 아직 지원하지 않습니다.',at);
        if(n.type==='text') {
          if(typeof n.text!=='string'||!Number.isFinite(n.fontSize)||n.fontSize<=0)fail('INPUT_INVALID','텍스트 문구 또는 글자 크기가 올바르지 않습니다.',at);
        }
        if(['svg','image'].includes(n.type))addAsset(n.src,at);
      }
    }
  }
  return input;
}
