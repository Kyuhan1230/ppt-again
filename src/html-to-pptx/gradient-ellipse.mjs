import {gradientEllipseSvg} from './native-gradient-ellipse.mjs';

// A deliberately narrow fallback for a round, text-free DrawingML ellipse.
// Unknown transforms, paints, themes and inherited effects are rejected.
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const XMLNS='http://www.w3.org/2000/xmlns/';
const schemeSlots=new Set(['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink']);
const schemeNames=new Set([...schemeSlots,'bg1','tx1','bg2','tx2','phClr']);
const schemeMapKeys=['bg1','tx1','bg2','tx2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
const elements=node=>[...(node?.childNodes??[])].filter(child=>child.nodeType===1);
const children=(node,namespace,name)=>elements(node).filter(child=>child.namespaceURI===namespace&&child.localName===name);
const only=(node,namespace,name)=>{const values=children(node,namespace,name);return values.length===1?values[0]:null;};
const attrs=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI===XMLNS||!a.namespaceURI&&names.includes(a.name));
const hasOnlyChildren=(node,namespace,names)=>elements(node).every(n=>n.namespaceURI===namespace&&names.includes(n.localName));
const noText=node=>![...(node?.childNodes??[])].some(n=>(n.nodeType===3||n.nodeType===4)&&n.data.trim());
const integer=(node,key,min,max)=>{
  const value=node?.getAttribute(key);if(!/^-?\d+$/.test(value??''))return null;
  const n=Number(value);return Number.isSafeInteger(n)&&n>=min&&n<=max?n:null;
};
const flagOff=(node,key)=>!node?.hasAttribute(key)||['0','false'].includes(node.getAttribute(key));
const close=(a,b,epsilon=1e-8)=>Math.abs(a-b)<=epsilon*Math.max(1,Math.abs(a),Math.abs(b));

function validColorMap(node){
  return !!node&&attrs(node,schemeMapKeys)&&elements(node).length===0&&noText(node)&&[...(node.attributes??[])].every(a=>a.namespaceURI===XMLNS||!a.namespaceURI&&schemeSlots.has(a.value));
}

// Check the same slide/layout/master documents that select the effective map.
// Any stray or duplicate override is ambiguous, even if it would be ignored.
function selectedColorMap({object,slideDoc,layoutDocs,masterDoc}){
  const slide=slideDoc?.documentElement,master=masterDoc?.documentElement;
  if(slide?.namespaceURI!==P||slide.localName!=='sld'||object?.ownerDocument!==slideDoc||master?.namespaceURI!==P||master.localName!=='sldMaster'||!Array.isArray(layoutDocs)||layoutDocs.length!==1)return null;
  const cSld=only(slide,P,'cSld'),tree=only(cSld,P,'spTree');
  if(!cSld||!tree||slideDoc.getElementsByTagNameNS('*','cSld').length!==1||slideDoc.getElementsByTagNameNS('*','spTree').length!==1)return null;
  const maps=[...masterDoc.getElementsByTagNameNS('*','clrMap')],masterMap=only(master,P,'clrMap');
  if(maps.length!==1||maps[0]!==masterMap||!validColorMap(masterMap))return null;
  const modes=[];
  for(const [doc,name] of [[slideDoc,'sld'],[layoutDocs[0],'sldLayout']]){
    const root=doc?.documentElement;if(root?.namespaceURI!==P||root.localName!==name)return null;
    const wrappers=[...doc.getElementsByTagNameNS('*','clrMapOvr')],overrides=[...doc.getElementsByTagNameNS('*','overrideClrMapping')],masters=[...doc.getElementsByTagNameNS('*','masterClrMapping')];
    if(!wrappers.length){if(overrides.length||masters.length)return null;modes.push(null);continue;}
    const wrapper=only(root,P,'clrMapOvr');
    if(wrappers.length!==1||wrappers[0]!==wrapper||!wrapper||!attrs(wrapper,[])||elements(wrapper).length!==1||!noText(wrapper))return null;
    const item=elements(wrapper)[0];
    if(item.namespaceURI!==A||elements(item).length||!noText(item))return null;
    if(item.localName==='overrideClrMapping'){
      if(overrides.length!==1||overrides[0]!==item||masters.length||!validColorMap(item))return null;
      modes.push(item);
    }else if(item.localName==='masterClrMapping'){
      if(masters.length!==1||masters[0]!==item||overrides.length||!attrs(item,[]))return null;
      modes.push('master');
    }else return null;
  }
  for(const mode of modes){if(mode==='master')break;if(mode)return mode;}
  return masterMap;
}

function transform(node,group=false){
  if(node?.namespaceURI!==A||node.localName!=='xfrm'||!attrs(node,['rot','flipH','flipV'])||!flagOff(node,'flipH')||!flagOff(node,'flipV'))return null;
  if(node.hasAttribute('rot')&&integer(node,'rot',-2147483648,2147483647)!==0)return null;
  const fields=group?['off','ext','chOff','chExt']:['off','ext'];
  if(elements(node).length!==fields.length||!hasOnlyChildren(node,A,fields)||!noText(node))return null;
  const values={};
  for(const name of fields){
    const part=only(node,A,name),size=name==='ext'||name==='chExt',keys=size?['cx','cy']:['x','y'];
    if(!part||!attrs(part,keys)||elements(part).length||!noText(part))return null;
    values[name]=keys.map(key=>integer(part,key,size?1:-2147483648,2147483647));
    if(values[name].some(value=>value===null))return null;
  }
  return values;
}

function groupMap(object){
  const groups=[];let parent=object.parentNode;
  while(parent?.namespaceURI===P&&parent.localName==='grpSp'){
    const props=only(parent,P,'grpSpPr');
    if(!props||!attrs(props,[])||elements(props).length!==1||!noText(props))return null;
    const xfrm=transform(only(props,A,'xfrm'),true);if(!xfrm)return null;
    if(parent.getElementsByTagNameNS(P,'ph').length)return null;
    groups.push(xfrm);parent=parent.parentNode;
    if(groups.length>32)return null;
  }
  if(parent?.namespaceURI!==P||parent.localName!=='spTree')return null;
  let map={sx:1,sy:1,tx:0,ty:0};
  for(const item of groups.reverse()){
    const [x,y]=item.off,[w,h]=item.ext,[cx,cy]=item.chOff,[cw,ch]=item.chExt,sx=w/cw,sy=h/ch;
    if(!Number.isFinite(sx)||!Number.isFinite(sy)||sx<=0||sy<=0||Math.abs(sx-sy)>Math.max(sx,sy)*1e-5)return null;
    map={sx:map.sx*sx,sy:map.sy*sy,tx:map.tx+map.sx*(x-cx*sx),ty:map.ty+map.sy*(y-cy*sy)};
  }
  return Object.values(map).every(Number.isFinite)?map:null;
}

function emptyText(object){
  const text=only(object,P,'txBody');if(!text)return false;
  if(!attrs(text,[])||!hasOnlyChildren(text,A,['bodyPr','lstStyle','p'])||children(text,A,'bodyPr').length!==1||children(text,A,'lstStyle').length!==1||!children(text,A,'p').length)return false;
  const body=only(text,A,'bodyPr'),list=only(text,A,'lstStyle');
  if(!attrs(body,['rtlCol','anchor'])||elements(body).length||!noText(body)||!attrs(list,[])||elements(list).length||!noText(list))return false;
  for(const paragraph of children(text,A,'p')){
    if(!attrs(paragraph,[])||!hasOnlyChildren(paragraph,A,['pPr','endParaRPr'])||children(paragraph,A,'pPr').length>1||children(paragraph,A,'endParaRPr').length>1||!noText(paragraph))return false;
    const props=only(paragraph,A,'pPr'),end=only(paragraph,A,'endParaRPr');
    if(props&&(!attrs(props,['algn'])||elements(props).length||!noText(props)))return false;
    if(end&&(!attrs(end,['lang','altLang','dirty'])||!hasOnlyChildren(end,A,['latin','ea','cs'])||elements(end).some(n=>!attrs(n,['typeface'])||elements(n).length||!noText(n))))return false;
  }
  return true;
}

function nonvisual(object){
  const nv=only(object,P,'nvSpPr');if(!nv||!attrs(nv,[])||elements(nv).length!==3||!hasOnlyChildren(nv,P,['cNvPr','cNvSpPr','nvPr'])||!noText(nv))return false;
  const info=only(nv,P,'cNvPr'),shape=only(nv,P,'cNvSpPr'),extra=only(nv,P,'nvPr');
  return !!info&&!!shape&&!!extra&&attrs(info,['id','name'])&&integer(info,'id',1,2147483647)!==null&&Boolean(info.getAttribute('name'))&&elements(info).length===0&&noText(info)&&attrs(shape,[])&&elements(shape).length===0&&noText(shape)&&attrs(extra,[])&&elements(extra).length===0&&noText(extra);
}

function rgb(node,colorMap,colorScheme,state){
  if(node?.namespaceURI!==A||!['srgbClr','schemeClr'].includes(node.localName)||!attrs(node,['val'])||!noText(node))return null;
  let source=node;
  if(node.localName==='schemeClr'){
    if(!colorMap||![A,P].includes(colorMap.namespaceURI)||!['clrMap','overrideClrMapping'].includes(colorMap.localName)||!attrs(colorMap,schemeMapKeys)||colorScheme?.namespaceURI!==A||colorScheme.localName!=='clrScheme')return null;
    const key=node.getAttribute('val');if(!schemeNames.has(key)||key==='phClr')return null;
    const mapped=colorMap?.getAttribute(key)||key,entry=only(colorScheme,A,mapped);
    if(!schemeSlots.has(mapped))return null;
    if(!entry||elements(entry).length!==1||!attrs(entry,[])||!noText(entry))return null;
    source=elements(entry)[0];
    if(source.namespaceURI!==A||!['srgbClr','sysClr'].includes(source.localName)||!attrs(source,source.localName==='sysClr'?['val','lastClr']:['val'])||elements(source).length||!noText(source))return null;
    // A window system color may change with the OS theme. This fallback uses
    // its validated cached value and reports that fact to the caller.
    if(source.localName==='sysClr'){
      if(source.getAttribute('val')!=='window'||!source.hasAttribute('lastClr'))return null;
      state.usesSystemColor=true;
    }
  }
  const raw=source.localName==='sysClr'?source.getAttribute('lastClr'):source.getAttribute('val');
  if(!/^[\da-f]{6}$/i.test(raw??''))return null;
  const effects=elements(node);if(effects.length>1)return null;
  const channels=[0,2,4].map(i=>parseInt(raw.slice(i,i+2),16));
  if(effects.length){
    const effect=effects[0];if(effect.namespaceURI!==A||effect.localName!=='lumMod'||!attrs(effect,['val'])||elements(effect).length||!noText(effect))return null;
    const value=integer(effect,'val',0,100000);if(value===null||!channels.every(c=>c===channels[0]))return null;
    channels.fill(Math.round(channels[0]*value/100000));
  }
  return '#'+channels.map(c=>c.toString(16).padStart(2,'0')).join('');
}

function gradient(node,positions,colorMap,colorScheme,state,direct=false){
  if(node?.namespaceURI!==A||node.localName!=='gradFill'||!attrs(node,direct?['flip','rotWithShape']:[])||!hasOnlyChildren(node,A,direct?['gsLst','lin','tileRect']:['gsLst','lin'])||!noText(node))return null;
  if(direct&&(node.hasAttribute('flip')&&node.getAttribute('flip')!=='none'||node.hasAttribute('rotWithShape')&&!['1','true'].includes(node.getAttribute('rotWithShape'))))return null;
  const tiles=children(node,A,'tileRect');
  if(tiles.length>(direct?1:0)||tiles.some(tile=>!attrs(tile,['l','t','r','b'])||[...tile.attributes].some(a=>a.namespaceURI!==XMLNS&&integer(tile,a.name,0,0)!==0)||elements(tile).length||!noText(tile)))return null;
  if(elements(node).length!==2+tiles.length)return null;
  const list=only(node,A,'gsLst'),linear=only(node,A,'lin');
  if(!list||!linear||!attrs(list,[])||!attrs(linear,['ang','scaled'])||elements(linear).length||!noText(linear)||!noText(list))return null;
  const angle=integer(linear,'ang',0,21599999),scaled=linear.getAttribute('scaled');
  if(angle===null||!['0','1'].includes(scaled)||!direct&&(angle!==5400000||scaled!=='0'))return null;
  const stops=elements(list);if(direct?(stops.length<2||stops.length>8):stops.length!==positions.length)return null;
  const colors=[];let previous=-1;
  for(let i=0;i<stops.length;i++){
    const stop=stops[i],pos=integer(stop,'pos',0,100000);if(stop.namespaceURI!==A||stop.localName!=='gs'||!attrs(stop,['pos'])||pos===null||pos<=previous||!direct&&pos!==positions[i]||elements(stop).length!==1||!noText(stop))return null;
    const value=rgb(elements(stop)[0],colorMap,colorScheme,state);if(!value)return null;colors.push({pos,color:value});previous=pos;
  }
  if(colors[0].pos!==0||colors.at(-1).pos!==100000)return null;
  return {angle,scaled:Number(scaled),stops:colors};
}

function themeLineList(themeDoc,colorScheme){
  const root=themeDoc?.documentElement;
  if(root?.namespaceURI!==A||root.localName!=='theme'||colorScheme?.ownerDocument!==themeDoc)return null;
  const themes=children(root,A,'themeElements'),allThemes=[...themeDoc.getElementsByTagNameNS(A,'themeElements')];
  if(themes.length!==1||allThemes.length!==1)return null;
  const elementsNode=themes[0],schemes=children(elementsNode,A,'clrScheme'),formats=children(elementsNode,A,'fmtScheme');
  if(schemes.length!==1||schemes[0]!==colorScheme||formats.length!==1||themeDoc.getElementsByTagNameNS(A,'clrScheme').length!==1||themeDoc.getElementsByTagNameNS(A,'fmtScheme').length!==1)return null;
  const lists=children(formats[0],A,'lnStyleLst');
  return lists.length===1&&themeDoc.getElementsByTagNameNS(A,'lnStyleLst').length===1?lists[0]:null;
}

function lineWidth(line,style,lineList){
  if(line?.namespaceURI!==A||line.localName!=='ln'||!attrs(line,['w'])||elements(line).length!==1||!noText(line))return null;
  const reference=only(style,A,'lnRef'),index=integer(reference,'idx',1,1000);
  if(!reference||!attrs(reference,['idx'])||index===null)return null;
  const base=elements(lineList)[index-1];
  if(base?.namespaceURI!==A||base.localName!=='ln'||!attrs(base,['w','cap','cmpd','algn'])||!hasOnlyChildren(base,A,['solidFill','prstDash'])||children(base,A,'solidFill').length!==1||children(base,A,'prstDash').length>1)return null;
  if(['cap','cmpd','algn'].some((k,i)=>base.hasAttribute(k)&&base.getAttribute(k)!==['flat','sng','ctr'][i]))return null;
  const fill=only(base,A,'solidFill'),color=only(fill,A,'schemeClr');
  if(!fill||!attrs(fill,[])||elements(fill).length!==1||!color||!attrs(color,['val'])||color.getAttribute('val')!=='phClr'||elements(color).length||!noText(fill)||!noText(color))return null;
  const dash=only(base,A,'prstDash');if(dash&&(!attrs(dash,['val'])||dash.getAttribute('val')!=='solid'||elements(dash).length||!noText(dash)))return null;
  const width=line.hasAttribute('w')?integer(line,'w',1,9753600):integer(base,'w',1,9753600);
  return width===null?null:width/9525;
}

/** Return a self-contained SVG picture for a narrowly validated ellipse, or null. */
export function gradientEllipseArtwork({object,box,map,slideDoc,layoutDocs,masterDoc,colorScheme,themeDoc}={}){
  try{
    const lineList=themeLineList(themeDoc,colorScheme);if(!lineList)return null;
    const colorMap=selectedColorMap({object,slideDoc,layoutDocs,masterDoc});if(!colorMap)return null;
    if(object?.namespaceURI!==P||object.localName!=='sp'||!attrs(object,[])||!nonvisual(object))return null;
    const direct=elements(object).length===2&&hasOnlyChildren(object,P,['nvSpPr','spPr']);
    if(!direct&&(elements(object).length!==4||!hasOnlyChildren(object,P,['nvSpPr','spPr','style','txBody'])||!emptyText(object)))return null;
    if(direct){
      // A generated shape with no style/text is eligible only when the theme
      // does not contain shape defaults that could add an unseen effect.
      const defaults=[...themeDoc.getElementsByTagNameNS(A,'objectDefaults')];
      if(defaults.length>1||defaults.some(n=>!attrs(n,[])||elements(n).length||!noText(n)))return null;
    }
    const pr=only(object,P,'spPr'),style=only(object,P,'style');
    if(!pr||!attrs(pr,[])||elements(pr).length!==4||!hasOnlyChildren(pr,A,['xfrm','prstGeom','gradFill','ln']))return null;
    if(!direct){
      if(!style||!attrs(style,[])||elements(style).length!==4||!hasOnlyChildren(style,A,['lnRef','fillRef','effectRef','fontRef']))return null;
      const effect=only(style,A,'effectRef');if(!effect||!attrs(effect,['idx'])||effect.getAttribute('idx')!=='0')return null;
      if(!only(style,A,'fillRef')||!only(style,A,'fontRef'))return null;
      for(const ref of elements(style)){
        const color=only(ref,A,'schemeClr');
        if(!attrs(ref,['idx'])||elements(ref).length!==1||!color||!attrs(color,['val'])||!schemeNames.has(color.getAttribute('val'))||!noText(ref)||!noText(color))return null;
        if(elements(color).some(item=>item.namespaceURI!==A||!['shade','lumMod','lumOff'].includes(item.localName)||!attrs(item,['val'])||integer(item,'val',0,100000)===null||elements(item).length||!noText(item)))return null;
      }
    }
    const geometry=only(pr,A,'prstGeom'),list=only(geometry,A,'avLst');
    if(!geometry||!attrs(geometry,['prst'])||geometry.getAttribute('prst')!=='ellipse'||elements(geometry).length!==1||!noText(geometry)||!list||!attrs(list,[])||elements(list).length||!noText(list))return null;
    const xfrm=transform(only(pr,A,'xfrm')),actualMap=groupMap(object);
    if(!xfrm||!actualMap||!map||!['sx','sy','tx','ty'].every(key=>Number.isFinite(map[key])&&close(map[key],actualMap[key])))return null;
    if(!box||!['x','y','w','h'].every(key=>Number.isFinite(box[key])&&Math.abs(box[key])<=100000)||box.w<=0||box.h<=0||Math.abs(box.w-box.h)>Math.max(box.w,box.h)*1e-5)return null;
    const expected={x:(xfrm.off[0]*map.sx+map.tx)/9525,y:(xfrm.off[1]*map.sy+map.ty)/9525,w:xfrm.ext[0]*map.sx/9525,h:xfrm.ext[1]*map.sy/9525};
    if(!Object.keys(expected).every(key=>close(box[key],expected[key])))return null;
    const line=only(pr,A,'ln'),directWidth=direct&&line?.namespaceURI===A&&attrs(line,['w'])&&elements(line).length===1&&noText(line)?integer(line,'w',1,9753600):null,strokeWidth=direct?directWidth===null?null:directWidth/9525:lineWidth(line,style,lineList);if(!strokeWidth||strokeWidth>=Math.min(box.w,box.h)/4)return null;
    const state={usesSystemColor:false};
    const fill=gradient(only(pr,A,'gradFill'),[0,50000,100000],colorMap,colorScheme,state,direct),stroke=gradient(only(line,A,'gradFill'),[0,100000],colorMap,colorScheme,state,direct);
    if(!fill||!stroke)return null;
    const w=box.w+strokeWidth,h=box.h+strokeWidth,half=strokeWidth/2;
    const native={version:1,width:box.w,height:box.h,strokeWidth,fill,stroke};
    const svg=gradientEllipseSvg(native);
    return {svg,box:{x:box.x-half,y:box.y-half,w,h},strokeWidth,usesSystemColor:state.usesSystemColor,native};
  }catch{return null;}
}
