import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {parseFragment} from 'parse5';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

const A='http://schemas.openxmlformats.org/drawingml/2006/main',P='http://schemas.openxmlformats.org/presentationml/2006/main',XMLNS='http://www.w3.org/2000/xmlns/';
const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const attrs=(n,names)=>[...(n?.attributes??[])].every(a=>a.namespaceURI===XMLNS||!a.namespaceURI&&names.includes(a.name));
const noText=n=>[...(n?.childNodes??[])].every(c=>c.nodeType===1||c.nodeType===3&&!c.data.trim());
const record=v=>v!==null&&typeof v==='object'&&!Array.isArray(v);
const validEnd=e=>record(e)&&Object.keys(e).length===2&&['sm','med','lg'].includes(e.width)&&['sm','med','lg'].includes(e.length);
export function validTriangleEnds(value){return record(value)&&Object.keys(value).length>0&&Object.keys(value).every(key=>['begin','end'].includes(key)&&validEnd(value[key]));}

// Read only plain straight lines. Unsupported caps, paint, metadata, dash,
// arrow types or duplicate properties never silently become a native line.
export function readNativeTriangleEnds(line,{shape,strokeWidth}={}){
 if(line?.namespaceURI!==A||line.localName!=='ln'||!['line','straightConnector1'].includes(shape)||!attrs(line,['w','cap','cmpd','algn'])||!noText(line)||!Number.isFinite(strokeWidth)||strokeWidth<=0||strokeWidth>1024)return null;
 if((line.getAttribute('cap')||'flat')!=='flat'||(line.getAttribute('cmpd')||'sng')!=='sng'||(line.getAttribute('algn')||'ctr')!=='ctr')return null;
 if(line.hasAttribute('w')&&!/^\d+$/.test(line.getAttribute('w')))return null;
 const items=elements(line),count=name=>items.filter(n=>n.localName===name),paint=count('solidFill');
 if(paint.length!==1||count('prstDash').length>1||count('round').length>1||count('headEnd').length>1||count('tailEnd').length>1||items.some(n=>n.namespaceURI!==A||!['solidFill','prstDash','round','headEnd','tailEnd'].includes(n.localName)))return null;
 if(!attrs(paint[0],[])||!noText(paint[0])||elements(paint[0]).length!==1)return null;
 const c=elements(paint[0])[0];if(c.namespaceURI!==A||!['srgbClr','schemeClr'].includes(c.localName)||!attrs(c,['val'])||elements(c).length||!noText(c))return null;
 if(c.localName==='srgbClr'?!/^[a-f\d]{6}$/i.test(c.getAttribute('val')):!/^[a-zA-Z0-9]+$/.test(c.getAttribute('val')))return null;
 const dash=count('prstDash')[0];if(dash&&(!attrs(dash,['val'])||dash.getAttribute('val')!=='solid'||elements(dash).length||!noText(dash)))return null;
 const round=count('round')[0];if(round&&(!attrs(round,[])||elements(round).length||!noText(round)))return null;
 const result={};
 for(const [tag,key] of [['headEnd','begin'],['tailEnd','end']]){
  const e=count(tag)[0];if(!e)continue;
  if(!attrs(e,['type','w','len'])||elements(e).length||!noText(e)||!['none','triangle'].includes(e.getAttribute('type')))return null;
  const width=e.getAttribute('w')||'med',length=e.getAttribute('len')||'med';if(!validEnd({width,length}))return null;
  if(e.getAttribute('type')==='triangle')result[key]={width,length};
 }
 return validTriangleEnds(result)?result:null;
}

// Marker dimensions are a bounded preview approximation. PowerPoint receives
// the native end types and original size enums, not this SVG geometry.
export function triangleMarkerMarkup(id,end){
 if(!/^ppt-triangle-[a-zA-Z0-9_-]{1,80}$/.test(id)||!validEnd(end))throw new Error('Invalid triangle marker');
 const length=({sm:3,med:4,lg:6})[end.length],width=({sm:3,med:4,lg:6})[end.width],half=width/2;
 return `<marker id="${id}" markerWidth="${length}" markerHeight="${width}" refX="${length}" refY="0" viewBox="0 -${half} ${length} ${width}" orient="auto-start-reverse" markerUnits="strokeWidth"><path d="M 0 -${half} L ${length} 0 L 0 ${half} Z" fill="context-stroke" stroke="none"/></marker>`;
}
const parseChildren=n=>(n?.childNodes??[]).filter(x=>x.tagName||x.nodeName==='#text'&&x.value.trim());
const canonical=n=>JSON.stringify([n.tagName,(n.attrs??[]).map(a=>[a.namespace??'',a.name,a.value]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b),'en')),parseChildren(n).map(c=>c.tagName?canonical(c):`#text:${c.value}`)]);
export function validTriangleMarker(node,id,end){
 try{const root=parseFragment(`<svg>${triangleMarkerMarkup(id,end)}</svg>`),expected=parseChildren(parseChildren(root)[0])[0];return node?.tagName==='marker'&&canonical(node)===canonical(expected);}catch{return false;}
}

export function applyNativeTriangleArrows(bytes,replacements){
 if(!Array.isArray(replacements))throw new Error('Invalid native triangle replacements');if(!replacements.length)return bytes;
 for(const r of replacements)if(!Number.isSafeInteger(r.pptSlideNumber)||r.pptSlideNumber<1||!Number.isSafeInteger(r.pptObjectId)||r.pptObjectId<1||r.node?.kind!=='line'||!validTriangleEnds(r.node.style?.triangleEnds))throw new Error('Invalid native triangle data');
 if(new Set(replacements.map(r=>`${r.pptSlideNumber}:${r.pptObjectId}`)).size!==replacements.length)throw new Error('Duplicate native triangle identity');
 const parts=unzipSync(bytes),serializer=new XMLSerializer();
 for(const slide of new Set(replacements.map(r=>r.pptSlideNumber))){
  const path=`ppt/slides/slide${slide}.xml`;if(!parts[path])throw new Error('Native triangle slide missing');
  const doc=new DOMParser().parseFromString(strFromU8(parts[path]),'application/xml');
  for(const r of replacements.filter(x=>x.pptSlideNumber===slide)){
   const props=[...doc.getElementsByTagNameNS(P,'cNvPr')].filter(n=>Number(n.getAttribute('id'))===r.pptObjectId);if(props.length!==1||props[0].getAttribute('name')!==r.node.id||props[0].parentNode?.localName!=='nvSpPr')throw new Error('Native triangle line missing');
   const shape=props[0].parentNode.parentNode,pr=elements(shape).filter(n=>n.namespaceURI===P&&n.localName==='spPr');if(pr.length!==1)throw new Error('Native triangle line properties missing');
   const geometry=elements(pr[0]).filter(n=>n.namespaceURI===A&&n.localName==='prstGeom'),lines=elements(pr[0]).filter(n=>n.namespaceURI===A&&n.localName==='ln');
   if(geometry.length!==1||geometry[0].getAttribute('prst')!=='line'||lines.length!==1)throw new Error('Native triangle shape is not a line');
   for(const [name,key] of [['headEnd','begin'],['tailEnd','end']]){
    const found=elements(lines[0]).filter(n=>n.namespaceURI===A&&n.localName===name),expected=r.node.style.triangleEnds[key];
    if(found.length!==(expected?1:0)||expected&&(found[0].getAttribute('type')!=='triangle'||!attrs(found[0],['type'])||elements(found[0]).length||!noText(found[0])))throw new Error('Native triangle endpoints differ from HTML');
    if(expected){found[0].setAttribute('w',expected.width);found[0].setAttribute('len',expected.length);}
   }
  }
  parts[path]=strToU8(serializer.serializeToString(doc));
 }
 return zipSync(parts,{level:6});
}
