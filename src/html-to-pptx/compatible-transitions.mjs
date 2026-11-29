import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {validTransition} from './transitions.mjs';

const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const P14='http://schemas.microsoft.com/office/powerpoint/2010/main';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006';
const XMLNS='http://www.w3.org/2000/xmlns/';
const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const fail=()=>{throw new Error('화면 전환 정보가 잘못되었거나 지원되지 않습니다.');};
const unsupported=reason=>({status:'unsupported',reason});

function cleanContent(n){return [...(n?.childNodes??[])].every(c=>c.nodeType===1||c.nodeType===3&&!c.data.trim());}
function onlyAttrs(n,names){return [...(n?.attributes??[])].every(a=>a.namespaceURI===XMLNS||!a.namespaceURI&&names.includes(a.name));}
function checkedTransition(n){
 if(!n||n.namespaceURI!==P||n.localName!=='transition'||!cleanContent(n))return null;
 for(const a of [...n.attributes])if(a.namespaceURI!==XMLNS&&!(a.namespaceURI===P14&&a.localName==='dur')&&!(!a.namespaceURI&&['spd','advClick','advTm'].includes(a.name)))return null;
 const hasDuration=n.hasAttributeNS(P14,'dur'),duration=hasDuration?n.getAttributeNS(P14,'dur'):null;
 if(hasDuration&&!/^\d+$/.test(duration))return null;
 if(n.hasAttribute('advTm')&&!/^\d+$/.test(n.getAttribute('advTm')))return null;
 const out={type:'none'};
 if(hasDuration)out.duration=Number(duration);
 if(n.hasAttribute('spd'))out.speed=n.getAttribute('spd');
 if(n.hasAttribute('advClick')){const v=n.getAttribute('advClick');if(!['0','1','true','false'].includes(v))return null;out.advanceClick=['1','true'].includes(v);}
 if(n.hasAttribute('advTm'))out.advanceTime=Number(n.getAttribute('advTm'));
 const kids=elements(n);if(kids.length>1)return null;
 if(kids.length){
  const effect=kids[0];if(effect.namespaceURI!==P||effect.localName==='none'||!cleanContent(effect)||elements(effect).length||!onlyAttrs(effect,['dir','orient','thruBlk']))return null;
  out.type=effect.localName;
  if(effect.hasAttribute('dir'))out.direction=effect.getAttribute('dir');
  if(effect.hasAttribute('orient'))out.orientation=effect.getAttribute('orient');
  if(effect.hasAttribute('thruBlk')){const v=effect.getAttribute('thruBlk');if(!['0','1','true','false'].includes(v))return null;out.throughBlack=['1','true'].includes(v);}
 }
 return validTransition(out)?out:null;
}
function comparable(t){return JSON.stringify(Object.fromEntries(Object.entries(t).filter(([k])=>k!=='duration').sort(([a],[b])=>a.localeCompare(b))));}

function readWrapper(node){
 if(!onlyAttrs(node,[])||!cleanContent(node))return null;
 const branches=elements(node),choice=branches[0],fallback=branches[1];
 if(branches.length!==2||choice?.namespaceURI!==MC||choice.localName!=='Choice'||fallback?.namespaceURI!==MC||fallback.localName!=='Fallback')return null;
 if(!onlyAttrs(choice,['Requires'])||!onlyAttrs(fallback,[])||!cleanContent(choice)||!cleanContent(fallback))return null;
 const required=(choice.getAttribute('Requires')??'').trim().split(/\s+/);
 if(required.length!==1||!required[0]||choice.lookupNamespaceURI(required[0])!==P14)return null;
 const modern=elements(choice),legacy=elements(fallback);
 if(modern.length!==1||legacy.length!==1)return null;
 const current=checkedTransition(modern[0]),older=checkedTransition(legacy[0]);
 if(!current||!older||older.duration!==undefined||comparable(current)!==comparable(older))return null;
 return current;
}

// Object timing trees are intentionally not treated as slide transitions.
// Their targets must be validated and remapped separately before support can
// be claimed; callers should retain the existing blocking diagnostic.
export function readCompatibleSlideTransition(root){
 if(!root||root.namespaceURI!==P||root.localName!=='sld'||root.ownerDocument?.doctype)return unsupported('invalid-slide');
 if([...root.getElementsByTagNameNS('*','timing')].length)return unsupported('object-animation');
 const all=[...root.getElementsByTagNameNS('*','transition')],direct=elements(root).filter(n=>n.namespaceURI===P&&n.localName==='transition');
 const wrappers=elements(root).filter(n=>n.namespaceURI===MC&&n.localName==='AlternateContent'&&n.getElementsByTagNameNS('*','transition').length);
 if(!all.length)return {status:'absent'};
 if(direct.length+wrappers.length!==1)return unsupported('transition-structure');
 if(direct.length){
  if(all.length!==1||all[0]!==direct[0])return unsupported('transition-structure');
  const transition=checkedTransition(direct[0]);return transition?{status:'supported',transition}:unsupported('transition-structure');
 }
 if(all.length!==2||all.some(n=>n.namespaceURI!==P))return unsupported('transition-structure');
 const transition=readWrapper(wrappers[0]);return transition?{status:'supported',transition}:unsupported('transition-structure');
}

function transitionNode(doc,t,withDuration){
 const node=doc.createElementNS(P,'p:transition');
 if(withDuration&&t.duration!==undefined)node.setAttributeNS(P14,'p14:dur',String(t.duration));
 if(t.speed!==undefined)node.setAttribute('spd',t.speed);
 if(t.advanceClick!==undefined)node.setAttribute('advClick',t.advanceClick?'1':'0');
 if(t.advanceTime!==undefined)node.setAttribute('advTm',String(t.advanceTime));
 if(t.type!=='none'){
  const effect=doc.createElementNS(P,`p:${t.type}`);
  if(t.direction!==undefined)effect.setAttribute('dir',t.direction);
  if(t.orientation!==undefined)effect.setAttribute('orient',t.orientation);
  if(t.throughBlack!==undefined)effect.setAttribute('thruBlk',t.throughBlack?'1':'0');
  node.appendChild(effect);
 }
 return node;
}
function parseGeneratedSlide(xml){
 if(typeof xml!=='string'||Buffer.byteLength(xml,'utf8')>32*1024*1024)fail();
 const source=xml.replace(/^\uFEFF?<\?xml\s[^?]*\?>/,'');if(/<[!?]/.test(source))fail();
 try{return new DOMParser({onError:()=>fail()}).parseFromString(source,'application/xml');}catch{fail();}
}

// The writer receives an internally generated PPTX and validated transition
// metadata. Office 2010+ duration lives in a compatibility Choice; the
// fallback keeps the same standard settings without the extension attribute.
export function applyCompatibleTransitions(bytes,model){
 if(!model||!Array.isArray(model.slides))fail();
 if(!model.slides.some(s=>s?.transition!==undefined))return bytes;
 const parts=unzipSync(bytes),ser=new XMLSerializer();
 for(const [i,slide] of model.slides.entries()){
  if(slide?.transition===undefined)continue;const t=slide.transition;if(!validTransition(t))fail();
  const file=`ppt/slides/slide${i+1}.xml`;if(!parts[file])fail();const doc=parseGeneratedSlide(strFromU8(parts[file])),root=doc.documentElement;
  const old=readCompatibleSlideTransition(root);if(old.status==='unsupported')fail();
  const existing=elements(root).find(n=>n.namespaceURI===P&&n.localName==='transition'||n.namespaceURI===MC&&n.localName==='AlternateContent'&&n.getElementsByTagNameNS('*','transition').length);
  const before=existing??elements(root).find(n=>n.namespaceURI===P&&['timing','extLst'].includes(n.localName))??null;
  let node;
  if(t.duration!==undefined){
   node=doc.createElementNS(MC,'mc:AlternateContent');node.setAttributeNS(XMLNS,'xmlns:mc',MC);node.setAttributeNS(XMLNS,'xmlns:p14',P14);
   const choice=doc.createElementNS(MC,'mc:Choice'),fallback=doc.createElementNS(MC,'mc:Fallback');choice.setAttribute('Requires','p14');
   choice.appendChild(transitionNode(doc,t,true));fallback.appendChild(transitionNode(doc,t,false));node.appendChild(choice);node.appendChild(fallback);
  }else node=transitionNode(doc,t,false);
  root.insertBefore(node,before);if(existing)root.removeChild(existing);
  const check=readCompatibleSlideTransition(root);if(check.status!=='supported'||comparable(check.transition)!==comparable(t)||check.transition.duration!==t.duration)fail();
  parts[file]=strToU8(ser.serializeToString(doc));
 }
 return zipSync(parts,{level:6});
}
