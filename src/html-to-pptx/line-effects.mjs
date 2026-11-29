import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';

const A='http://schemas.openxmlformats.org/drawingml/2006/main',XMLNS='http://www.w3.org/2000/xmlns/';
const elements=node=>[...(node?.childNodes??[])].filter(n=>n.nodeType===1);
const clean=node=>[...(node?.childNodes??[])].every(n=>n.nodeType===1?clean(n):n.nodeType===3&&!n.data.trim());
const onlyAttrs=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI===XMLNS||!a.namespaceURI&&names.includes(a.name));
const integer=(s,max)=>/^\d+$/.test(s??'')&&Number.isSafeInteger(Number(s))&&Number(s)<=max?Number(s):null;
const alphaNode=node=>node?.namespaceURI===A&&node.localName==='alpha'&&onlyAttrs(node,['val'])&&!elements(node).length?integer(node.getAttribute('val'),100000):null;
const record=v=>v&&typeof v==='object'&&!Array.isArray(v);
const keys=(v,expected)=>record(v)&&Object.keys(v).length===expected.length&&expected.every(k=>Object.hasOwn(v,k));
const rgb=v=>typeof v==='string'&&/^#[a-f\d]{6}$/i.test(v);

function saturated(color,factor){
  const channels=[1,3,5].map(i=>parseInt(color.slice(i,i+2),16)/255),max=Math.max(...channels),min=Math.min(...channels),delta=max-min,l=(max+min)/2;
  if(!delta)return color.toLowerCase();
  const sat=Math.min(1,delta/(1-Math.abs(2*l-1))*factor);
  let h=max===channels[0]?((channels[1]-channels[2])/delta)%6:max===channels[1]?(channels[2]-channels[0])/delta+2:(channels[0]-channels[1])/delta+4;h=(h+6)%6;
  const c=(1-Math.abs(2*l-1))*sat,x=c*(1-Math.abs(h%2-1)),m=l-c/2;
  return '#'+(h<1?[c,x,0]:h<2?[x,c,0]:h<3?[0,c,x]:h<4?[0,x,c]:h<5?[x,0,c]:[c,0,x]).map(n=>Math.round((n+m)*255).toString(16).padStart(2,'0')).join('');
}

// Only a simple, explicitly defined glow and black inner shadow are accepted.
// The caller resolves one plain theme RGB value; arbitrary theme transforms,
// effects, color schemes, extension nodes and XML are never forwarded.
export function parseLineEffects(list,resolveTheme){
  if(list?.namespaceURI!==A||list.localName!=='effectLst'||!onlyAttrs(list,[])||!clean(list))return null;
  const [glow,shadow]=elements(list);if(elements(list).length!==2||glow?.namespaceURI!==A||glow.localName!=='glow'||shadow?.namespaceURI!==A||shadow.localName!=='innerShdw'||!onlyAttrs(glow,['rad'])||!onlyAttrs(shadow,['blurRad','dist','dir']))return null;
  const radius=integer(glow.getAttribute('rad'),12700000),blur=integer(shadow.getAttribute('blurRad'),12700000),distance=integer(shadow.getAttribute('dist'),12700000),direction=integer(shadow.getAttribute('dir'),21599999);
  if([radius,blur,distance,direction].some(v=>v===null))return null;
  const gc=elements(glow)[0],sc=elements(shadow)[0];if(elements(glow).length!==1||elements(shadow).length!==1||gc?.namespaceURI!==A||sc?.namespaceURI!==A||!onlyAttrs(gc,['val'])||!onlyAttrs(sc,['val']))return null;
  if(sc.localName!=='prstClr'||sc.getAttribute('val')!=='black'||elements(sc).length!==1)return null;
  const shadowAlpha=alphaNode(elements(sc)[0]);if(shadowAlpha===null)return null;
  const transforms=elements(gc);let color,alpha;
  if(gc.localName==='schemeClr'){
    const name=gc.getAttribute('val'),sat=transforms[0];
    if(!/^[a-zA-Z0-9]+$/.test(name)||transforms.length!==2||sat.namespaceURI!==A||sat.localName!=='satMod'||!onlyAttrs(sat,['val'])||elements(sat).length)return null;
    const factor=integer(sat.getAttribute('val'),1000000);alpha=alphaNode(transforms[1]);const base=typeof resolveTheme==='function'?resolveTheme(name):null;
    if(factor===null||alpha===null||!rgb(base))return null;color=saturated(base,factor/100000);
  }else if(gc.localName==='srgbClr'){
    const raw=gc.getAttribute('val');if(!/^[a-f\d]{6}$/i.test(raw)||transforms.length!==1)return null;
    alpha=alphaNode(transforms[0]);if(alpha===null)return null;color=`#${raw.toLowerCase()}`;
  }else return null;
  return {glow:{radius,color,alpha},innerShadow:{blur,distance,direction,color:'#000000',alpha:shadowAlpha}};
}

export function validLineEffects(v){
  if(!keys(v,['glow','innerShadow'])||!keys(v.glow,['radius','color','alpha'])||!keys(v.innerShadow,['blur','distance','direction','color','alpha']))return false;
  const g=v.glow,s=v.innerShadow,between=(n,max)=>Number.isSafeInteger(n)&&n>=0&&n<=max;
  return between(g.radius,12700000)&&rgb(g.color)&&between(g.alpha,100000)&&between(s.blur,12700000)&&between(s.distance,12700000)&&between(s.direction,21599999)&&s.color==='#000000'&&between(s.alpha,100000);
}

// A preview approximation; PowerPoint receives the native effect properties.
// The filter is deterministic so an edited HTML filter can be checked before
// restoring these properties. The caller must not reuse stale effect metadata.
export function lineEffectsFilter(effects,id,{x1,y1,x2,y2,strokeWidth}){
  if(!validLineEffects(effects)||!/^effect-[a-f\d]{20}$/.test(id)||![x1,y1,x2,y2,strokeWidth].every(n=>Number.isFinite(n)&&Math.abs(n)<=100000)||strokeWidth<=0)throw new Error('Invalid line effect preview');
  const n=v=>String(Number(v.toFixed(8))),g=effects.glow,s=effects.innerShadow,spread=g.radius/9525/2,blur=g.radius/9525/4,innerBlur=s.blur/9525/2,dist=s.distance/9525,angle=s.direction/60000*Math.PI/180,margin=spread+4*Math.max(blur,innerBlur)+dist+strokeWidth;
  const x=Math.min(x1,x2)-margin,y=Math.min(y1,y2)-margin,w=Math.abs(x2-x1)+2*margin,h=Math.abs(y2-y1)+2*margin;
  return `<filter id="${id}" filterUnits="userSpaceOnUse" x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}" color-interpolation-filters="sRGB"><feMorphology in="SourceAlpha" operator="dilate" radius="${n(spread)}" result="glowSpread"/><feGaussianBlur in="glowSpread" stdDeviation="${n(blur)}" result="glowBlur"/><feFlood flood-color="${g.color}" flood-opacity="${n(g.alpha/100000)}" result="glowColor"/><feComposite in="glowColor" in2="glowBlur" operator="in" result="glow"/><feGaussianBlur in="SourceAlpha" stdDeviation="${n(innerBlur)}" result="shadowBlur"/><feOffset in="shadowBlur" dx="${n(dist*Math.cos(angle))}" dy="${n(dist*Math.sin(angle))}" result="shadowOffset"/><feComposite in="SourceAlpha" in2="shadowOffset" operator="out" result="shadowMask"/><feFlood flood-color="${s.color}" flood-opacity="${n(s.alpha/100000)}" result="shadowColor"/><feComposite in="shadowColor" in2="shadowMask" operator="in" result="shadow"/><feMerge><feMergeNode in="glow"/><feMergeNode in="SourceGraphic"/><feMergeNode in="shadow"/></feMerge></filter>`;
}

// This postprocessor locates a newly generated native line by its verified
// object-map identity and writes only the bounded fields above.
export function applyLineEffects(bytes,model,objectMap){
  if(!model.slides.some(s=>s.nodes.some(n=>n.style?.lineEffects!==undefined||n.style?.lineCap!==undefined)))return bytes;
  const parts=unzipSync(bytes),serializer=new XMLSerializer();
  for(const [index,slide] of model.slides.entries()){
    const nodes=slide.nodes.filter(n=>n.style?.lineEffects!==undefined||n.style?.lineCap!==undefined);if(!nodes.length)continue;
    const path=`ppt/slides/slide${index+1}.xml`;if(!parts[path])throw new Error('Line effect slide missing');
    const doc=new DOMParser().parseFromString(strFromU8(parts[path]),'application/xml');
    const create=(name,attrs={})=>{const el=doc.createElementNS(A,`a:${name}`);for(const [k,v] of Object.entries(attrs))el.setAttribute(k,String(v));return el;};
    for(const node of nodes){
      const effect=node.style.lineEffects;if(node.kind!=='line'||effect!==undefined&&!validLineEffects(effect)||node.style.lineCap!==undefined&&node.style.lineCap!=='flat')throw new Error('Invalid line formatting');
      const matches=objectMap.filter(e=>e.pptSlideNumber===index+1&&e.sourceNodeId===node.id);if(matches.length!==1)throw new Error('Line effect object map is ambiguous');
      const props=[...doc.getElementsByTagNameNS('*','cNvPr')].filter(e=>Number(e.getAttribute('id'))===matches[0].pptObjectId);if(props.length!==1||props[0].parentNode?.localName!=='nvSpPr')throw new Error('Line effect native shape missing');
      const pr=elements(props[0].parentNode.parentNode).find(e=>e.localName==='spPr');if(!pr)throw new Error('Line properties missing');
      if(node.style.lineCap==='flat'){const line=elements(pr).find(e=>e.namespaceURI===A&&e.localName==='ln');if(!line)throw new Error('Line outline missing');line.setAttribute('cap','flat');}
      if(effect===undefined)continue;
      if(elements(pr).some(e=>e.localName==='effectLst'||e.localName==='effectDag'))throw new Error('Line effect conflict');
      const list=create('effectLst'),g=create('glow',{rad:effect.glow.radius}),gColor=create('srgbClr',{val:effect.glow.color.slice(1).toUpperCase()});gColor.appendChild(create('alpha',{val:effect.glow.alpha}));g.appendChild(gColor);list.appendChild(g);
      const s=create('innerShdw',{blurRad:effect.innerShadow.blur,dist:effect.innerShadow.distance,dir:effect.innerShadow.direction}),sColor=create('prstClr',{val:'black'});sColor.appendChild(create('alpha',{val:effect.innerShadow.alpha}));s.appendChild(sColor);list.appendChild(s);
      const next=elements(pr).find(e=>['scene3d','sp3d','extLst'].includes(e.localName));pr.insertBefore(list,next??null);
    }
    parts[path]=strToU8(serializer.serializeToString(doc));
  }
  return zipSync(parts,{level:6});
}
