import {EMU_PER_CSS_PX} from './canvas.mjs';

const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const child=(n,name)=>elements(n).find(c=>c.localName===name);
const all=(n,name)=>n?[...n.getElementsByTagNameNS('*',name)]:[];
const attr=(n,k,fallback=null)=>n?.hasAttribute(k)?n.getAttribute(k):fallback;
const px=n=>n/EMU_PER_CSS_PX;
const P='http://schemas.openxmlformats.org/presentationml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',A='http://schemas.openxmlformats.org/drawingml/2006/main';
const num=(n,k,fallback=0)=>Number(attr(n,k,fallback));

// Prepare a slide and its inherited theme with shared package lookup state.
export function preparePptxSlide(ref,index,{presRels,xml,relationships,relationRecords,parts,model}){
      const file=presRels.get(attr(ref,'r:id')),doc=xml(file),rels=relationships(file),tree=all(doc,'spTree')[0];
      const slide={id:`slide-${index+1}`,widthCssPx:px(model.pptxSizeEmu.width),heightCssPx:px(model.pptxSizeEmu.height),background:{color:'#ffffff',image:'none'},nodes:[]};model.slides.push(slide);
      const relatedPart=(owner,directory,type)=>{
        const candidates=[...relationRecords(owner).values()].filter(r=>r.type===`${R}/${type}`||r.target.startsWith(directory));
        if(candidates.length>1||candidates.some(r=>r.type!==`${R}/${type}`||!r.target.startsWith(directory)))throw new Error('PPTX 색상 매핑 구조가 잘못되었습니다.');
        return candidates[0]?.target??null;
      };
      const layoutPart=relatedPart(file,'ppt/slideLayouts/','slideLayout'),masterPart=layoutPart?relatedPart(layoutPart,'ppt/slideMasters/','slideMaster'):null;
      const inherited=new Set([layoutPart,masterPart].filter(Boolean));
      const themePart=masterPart&&[...relationRecords(masterPart).values()].find(r=>r.type===`${R}/theme`)?.target;
      const themeDoc=themePart&&parts[themePart]?xml(themePart):null;
      const masterDoc=masterPart?xml(masterPart):null;
      const layoutDocs=[...inherited].filter(p=>p.startsWith('ppt/slideLayouts/')).map(p=>xml(p));
      const colorMap=checkedColorMap(doc,layoutDocs,masterDoc);
      const colorScheme=all(themeDoc,'clrScheme')[0];
  return {file,doc,rels,tree,slide,inherited,layoutPart,masterPart,themeDoc,masterDoc,layoutDocs,colorMap,colorScheme};
}

export function preparePlaceholderContext({layoutDocs,masterDoc}){
  const placeholder=sp=>{
    const nv=child(sp,'nvSpPr'),props=child(nv,'nvPr'),ph=child(props,'ph');
    return [sp,nv,props,ph].every(n=>n?.namespaceURI===P)?ph:null;
  };
  const placeholderMatches=(container,predicate)=>all(container,'sp').filter(sp=>{const p=placeholder(sp),parent=sp.parentNode;return parent?.namespaceURI===P&&parent.localName==='spTree'&&p&&predicate(p);});
  const placeholderContext=owner=>{
    const ph=placeholder(owner),index=attr(ph,'idx','0');
    const layoutMatches=ph?layoutDocs.flatMap(doc=>placeholderMatches(doc,p=>attr(p,'idx','0')===index)):[];
    const matchedLayout=layoutMatches.length===1?layoutMatches[0]:null;
    const phType=attr(placeholder(matchedLayout),'type',attr(ph,'type','obj'));
    let masterMatches=ph?placeholderMatches(masterDoc,p=>attr(p,'type','obj')===phType):[];
    if(ph&&phType==='ctrTitle'&&!masterMatches.length)masterMatches=placeholderMatches(masterDoc,p=>attr(p,'type','obj')==='title');
    return {ph,matchedLayout,phType,masterShape:masterMatches.length===1?masterMatches[0]:null,ambiguousLayout:layoutMatches.length>1};
  };
  return {layoutDocs,placeholderContext};
}

export function visitPptxSlideLayers({doc,inherited,xml,masterPart,masterDoc,tree},visit){
  // PowerPoint layers master below layout below slide. A slide can hide
  // both inherited layers; a layout can independently hide the master.
  const showShapes=d=>!['0','false'].includes(attr(d?.documentElement,'showMasterSp','1'));
  const layoutPart=[...inherited].find(part=>part.startsWith('ppt/slideLayouts/'));
  if(showShapes(doc)){
    const layoutDoc=layoutPart?xml(layoutPart):null;
    if(masterPart&&(!layoutDoc||showShapes(layoutDoc)))visit(all(masterDoc,'spTree')[0],null,undefined,0,masterPart,'master');
    if(layoutDoc)visit(all(layoutDoc,'spTree')[0],null,undefined,0,layoutPart,'layout');
  }
  visit(tree);
}

function checkedColorMap(slideDoc,layoutDocs,masterDoc){
  const fail=()=>{throw new Error('PPTX 색상 매핑 구조가 잘못되었습니다.');};
  const slots=new Set(['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink']);
  const keys=new Set(['bg1','tx1','bg2','tx2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink']);
  const noText=node=>![...(node?.childNodes??[])].some(n=>(n.nodeType===3||n.nodeType===4)&&n.data.trim());
  const onlyAttrs=(node,allowed)=>[...(node?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&allowed.has(a.name));
  const validMap=node=>onlyAttrs(node,keys)&&!elements(node).length&&noText(node)&&[...(node.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||slots.has(a.value));
  if(!Array.isArray(layoutDocs)||layoutDocs.length>1)fail();
  let masterMap=null;
  if(masterDoc){
    const root=masterDoc.documentElement;if(root?.namespaceURI!==P||root.localName!=='sldMaster')fail();
    const maps=all(masterDoc,'clrMap');
    if(maps.length>1||maps.some(n=>n.parentNode!==root||n.namespaceURI!==P)||['clrMapOvr','overrideClrMapping','masterClrMapping'].some(name=>all(masterDoc,name).length))fail();
    if(maps.length){masterMap=maps[0];if(!validMap(masterMap))fail();}
  }
  const modes=[];
  for(const [doc,name] of [[slideDoc,'sld'],...layoutDocs.map(doc=>[doc,'sldLayout'])]){
    const root=doc?.documentElement;if(root?.namespaceURI!==P||root.localName!==name||all(doc,'clrMap').length)fail();
    const wrappers=all(doc,'clrMapOvr'),overrides=all(doc,'overrideClrMapping'),masters=all(doc,'masterClrMapping');
    if(!wrappers.length){if(overrides.length||masters.length)fail();modes.push(null);continue;}
    if(wrappers.length!==1||wrappers[0].namespaceURI!==P||wrappers[0].parentNode!==root||!onlyAttrs(wrappers[0],new Set())||elements(wrappers[0]).length!==1||!noText(wrappers[0]))fail();
    const item=elements(wrappers[0])[0];if(item.namespaceURI!==A||elements(item).length||!noText(item))fail();
    if(item.localName==='overrideClrMapping'){
      if(overrides.length!==1||overrides[0]!==item||masters.length||!validMap(item))fail();
      modes.push(item);
    }else if(item.localName==='masterClrMapping'){
      if(masters.length!==1||masters[0]!==item||overrides.length||!onlyAttrs(item,new Set()))fail();
      modes.push('master');
    }else fail();
  }
  for(const mode of modes){if(mode==='master')return masterMap;if(mode)return mode;}
  return masterMap;
}

// Resolve only solid, unmodified theme backgrounds. More complex theme fills
// stay unsupported rather than being replaced with a guessed color.
export function themeBackground(ref,theme,mapping){
  if(theme.documentElement?.namespaceURI!==A||theme.documentElement.localName!=='theme')return null;
  const fillList=all(theme,'bgFillStyleLst')[0],index=num(ref,'idx')-1001;
  if(!Number.isInteger(index)||index<0||!fillList)return null;
  const fill=elements(fillList)[index];
  if(fill?.namespaceURI!==A||fill.localName!=='solidFill'||elements(fill).length!==1)return null;
  const scheme=all(theme,'clrScheme')[0];
  const resolve=(node,placeholder=null)=>{
    if(!node||node.namespaceURI!==A||elements(node).length)return null;
    if(node.localName==='srgbClr'||node.localName==='sysClr'){
      const hex=attr(node,node.localName==='sysClr'?'lastClr':'val','');
      return /^[a-f\d]{6}$/i.test(hex)?`#${hex}`:null;
    }
    if(node.localName!=='schemeClr')return null;
    let key=attr(node,'val');if(key==='phClr')return placeholder;
    key=attr(mapping,key,key);const slot=child(scheme,key);
    return slot&&elements(slot).length===1?resolve(elements(slot)[0]):null;
  };
  const colors=elements(ref);if(colors.length!==1)return null;
  return resolve(elements(fill)[0],resolve(colors[0]));
}

// Copy embedded faces into the model. A selected replacement font is recorded and not decoded.
