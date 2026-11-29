import {createHash} from 'node:crypto';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {equationPreviewFromNode,fingerprintEquationPreview} from './native-equations.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main',P='http://schemas.openxmlformats.org/presentationml/2006/main';
const record=v=>v!==null&&typeof v==='object'&&!Array.isArray(v);
const keys=(v,names)=>record(v)&&Object.keys(v).length===names.length&&names.every(k=>Object.hasOwn(v,k));
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const elements=node=>[...(node?.childNodes??[])].filter(n=>n.nodeType===1);
const child=(node,ns,name)=>elements(node).filter(n=>n.namespaceURI===ns&&n.localName===name);
const color=c=>typeof c==='string'&&/^#[a-f\d]{6}$/i.test(c);
const validGradient=g=>keys(g,['angle','scaled','stops'])&&Number.isSafeInteger(g.angle)&&g.angle>=0&&g.angle<21600000&&[0,1].includes(g.scaled)&&Array.isArray(g.stops)&&g.stops.length>=2&&g.stops.length<=8&&g.stops.every((s,i)=>keys(s,['pos','color'])&&Number.isInteger(s.pos)&&s.pos>=0&&s.pos<=100000&&color(s.color)&&(i===0||s.pos>g.stops[i-1].pos))&&g.stops[0].pos===0&&g.stops.at(-1).pos===100000;

export function validGradientEllipseDescriptor(v){
 return keys(v,['version','width','height','strokeWidth','fill','stroke'])&&v.version===1&&[v.width,v.height].every(n=>Number.isFinite(n)&&n>0&&n<=100000)&&Math.abs(v.width-v.height)<=Math.max(v.width,v.height)*1e-5&&Number.isFinite(v.strokeWidth)&&v.strokeWidth>0&&v.strokeWidth<Math.min(v.width,v.height)/4&&validGradient(v.fill)&&validGradient(v.stroke);
}

// Exactly this bounded SVG is the editable shape's HTML preview. No arbitrary
// markup, active content, external resource, or self-declared hash is trusted.
export function gradientEllipseSvg(v){
 if(!validGradientEllipseDescriptor(v))throw new Error('Invalid gradient ellipse');
 const n=x=>String(Number(x.toFixed(8))),w=v.width+v.strokeWidth,h=v.height+v.strokeWidth;
 const coordinates=angle=>{
  if(angle===5400000)return [0,0,0,1];
  if(angle===0)return [0,0,1,0];
  if(angle===10800000)return [1,0,0,0];
  if(angle===16200000)return [0,1,0,0];
  const a=angle/60000*Math.PI/180,dx=Math.cos(a),dy=Math.sin(a),extent=(Math.abs(dx)+Math.abs(dy))/2;
  return [.5-dx*extent,.5-dy*extent,.5+dx*extent,.5+dy*extent];
 };
 const gradient=(id,g)=>{const [x1,y1,x2,y2]=coordinates(g.angle),stops=g.stops.map(s=>`<stop offset="${n(s.pos/100000)}" stop-color="${s.color.toLowerCase()}"/>`).join('');return `<linearGradient id="${id}" x1="${n(x1)}" y1="${n(y1)}" x2="${n(x2)}" y2="${n(y2)}" color-interpolation="sRGB">${stops}</linearGradient>`;};
 return `<svg xmlns="http://www.w3.org/2000/svg" width="${n(w)}" height="${n(h)}" viewBox="0 0 ${n(w)} ${n(h)}"><defs>${gradient('fill',v.fill)}${gradient('stroke',v.stroke)}</defs><ellipse cx="${n(w/2)}" cy="${n(h/2)}" rx="${n(v.width/2)}" ry="${n(v.height/2)}" fill="url(#fill)" stroke="url(#stroke)" stroke-width="${n(v.strokeWidth)}"/></svg>`;
}

const changed=()=>{throw Object.assign(new Error('그라데이션 타원 미리보기가 변경되어 원본 도형 복원을 중단했습니다.'),{code:'PRESERVED_PREVIEW_CHANGED'});};
function inspectPreview(v,node,asset){
 if(!validGradientEllipseDescriptor(v)||asset?.mime!=='image/svg+xml'||!(asset.bytes instanceof Uint8Array))changed();
 const canonical=Buffer.from(gradientEllipseSvg(v),'utf8');if(!Buffer.from(asset.bytes).equals(canonical)||hash(asset.bytes)!==asset.sha256?.toLowerCase())changed();
 let preview;try{preview=equationPreviewFromNode(node,asset);}catch{changed();}
 const a=preview.appearance;
 if(preview.opacity!==1||Object.values(preview.crop).some(Boolean)||a.rounding||a.rotation||a.radius||a.borderWidth||a.fill!=='transparent'||a.backgroundImage!=='none'||a.shadow||a.effects||Math.abs(preview.width-(v.width+v.strokeWidth))>.05||Math.abs(preview.height-(v.height+v.strokeWidth))>.05)changed();
 return preview;
}

export function bindGradientEllipsePreview(v,node,asset){
 const preview=inspectPreview(v,node,asset);
 return {...structuredClone(v),previewHash:fingerprintEquationPreview(preview),previewSize:{width:preview.width,height:preview.height}};
}

export function validateGradientEllipsePreview(payload,node,asset){
 if(!record(payload)||Object.keys(payload).some(k=>!['version','width','height','strokeWidth','fill','stroke','previewHash','previewSize'].includes(k))||!keys(payload.previewSize,['width','height'])||!/^[a-f\d]{64}$/.test(payload.previewHash??''))changed();
 const {previewSize,previewHash,...descriptor}=payload,preview=inspectPreview(descriptor,node,asset);
 if(![previewSize.width,previewSize.height].every(n=>Number.isFinite(n)&&n>0)||Math.abs(preview.width-previewSize.width)>.05||Math.abs(preview.height-previewSize.height)>.05||fingerprintEquationPreview({...preview,width:previewSize.width,height:previewSize.height})!==previewHash)changed();
 return {descriptor,preview};
}

// Replace only a verified generated picture, identified by a unique object ID,
// with a native PowerPoint ellipse. Current edited placement is retained; an
// edited preview or resize is rejected before any XML is changed.
export function applyNativeGradientEllipses(bytes,replacements,pointScale){
 if(!Array.isArray(replacements)||!Number.isFinite(pointScale)||pointScale<=0||pointScale>10000)throw new Error('Invalid gradient ellipse export');
 if(!replacements.length)return bytes;
 const prepared=replacements.map(r=>{if(!Number.isSafeInteger(r.pptSlideNumber)||r.pptSlideNumber<1||!Number.isSafeInteger(r.pptObjectId)||r.pptObjectId<1)throw new Error('Invalid gradient ellipse identity');return {...r,...validateGradientEllipsePreview(r.payload,r.node,r.asset)};});
 if(new Set(prepared.map(r=>`${r.pptSlideNumber}:${r.pptObjectId}`)).size!==prepared.length)throw new Error('Duplicate gradient ellipse identity');
 const parts=unzipSync(bytes),serializer=new XMLSerializer();
 for(const slideNumber of new Set(prepared.map(r=>r.pptSlideNumber))){
  const filename=`ppt/slides/slide${slideNumber}.xml`;if(!parts[filename])throw new Error('Gradient ellipse slide missing');
  const doc=new DOMParser().parseFromString(strFromU8(parts[filename]),'application/xml');
  const create=(ns,prefix,name,attrs={})=>{const el=doc.createElementNS(ns,`${prefix}:${name}`);for(const [k,value] of Object.entries(attrs))el.setAttribute(k,String(value));return el;};
  const gradient=g=>{const fill=create(A,'a','gradFill'),list=create(A,'a','gsLst');for(const stop of g.stops){const gs=create(A,'a','gs',{pos:stop.pos});gs.appendChild(create(A,'a','srgbClr',{val:stop.color.slice(1).toUpperCase()}));list.appendChild(gs);}fill.appendChild(list);fill.appendChild(create(A,'a','lin',{ang:g.angle,scaled:g.scaled}));return fill;};
  for(const r of prepared.filter(v=>v.pptSlideNumber===slideNumber)){
   const found=[...doc.getElementsByTagNameNS(P,'cNvPr')].filter(el=>Number(el.getAttribute('id'))===r.pptObjectId);if(found.length!==1)throw new Error('Gradient ellipse object is ambiguous');
   const nv=found[0],pic=nv.parentNode?.parentNode;if(nv.parentNode?.localName!=='nvPicPr'||pic?.namespaceURI!==P||pic.localName!=='pic'||nv.getAttribute('name')!==r.node.id)throw new Error('Gradient ellipse picture missing');
   const props=child(pic,P,'spPr');if(props.length!==1)throw new Error('Gradient ellipse geometry missing');const transforms=child(props[0],A,'xfrm');if(transforms.length!==1||[...transforms[0].attributes].some(a=>a.name!=='xmlns:a'))throw new Error('Gradient ellipse transform unsupported');
   const off=child(transforms[0],A,'off'),ext=child(transforms[0],A,'ext');if(off.length!==1||ext.length!==1)throw new Error('Gradient ellipse geometry incomplete');
   const values=[off[0].getAttribute('x'),off[0].getAttribute('y'),ext[0].getAttribute('cx'),ext[0].getAttribute('cy')].map(Number),expected=['x','y','w','h'].map(k=>Math.round(r.node.boxCssPx[k]*pointScale*12700));
   if(values.some((n,i)=>!Number.isSafeInteger(n)||Math.abs(n-expected[i])>2)||values[2]<=0||values[3]<=0)throw new Error('Gradient ellipse picture geometry changed');
   const lineWidth=Math.round(r.descriptor.strokeWidth*pointScale*12700),[x,y,w,h]=values;if(lineWidth<=0||w<=lineWidth||h<=lineWidth)throw new Error('Gradient ellipse border geometry invalid');
   const shape=create(P,'p','sp'),nvp=create(P,'p','nvSpPr'),name=nv.getAttribute('name');if(!name||name.length>512)throw new Error('Gradient ellipse name invalid');
   nvp.appendChild(create(P,'p','cNvPr',{id:r.pptObjectId,name}));nvp.appendChild(create(P,'p','cNvSpPr'));nvp.appendChild(create(P,'p','nvPr'));shape.appendChild(nvp);
   const pr=create(P,'p','spPr'),xf=create(A,'a','xfrm');xf.appendChild(create(A,'a','off',{x:Math.round(x+lineWidth/2),y:Math.round(y+lineWidth/2)}));xf.appendChild(create(A,'a','ext',{cx:w-lineWidth,cy:h-lineWidth}));pr.appendChild(xf);
   const geom=create(A,'a','prstGeom',{prst:'ellipse'});geom.appendChild(create(A,'a','avLst'));pr.appendChild(geom);pr.appendChild(gradient(r.descriptor.fill));
   const ln=create(A,'a','ln',{w:lineWidth});ln.appendChild(gradient(r.descriptor.stroke));pr.appendChild(ln);shape.appendChild(pr);pic.parentNode.replaceChild(shape,pic);
  }
  parts[filename]=strToU8(serializer.serializeToString(doc));
 }
 return zipSync(parts,{level:6});
}
