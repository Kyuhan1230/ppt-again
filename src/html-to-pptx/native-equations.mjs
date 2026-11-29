import {createHash} from 'node:crypto';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const A14='http://schemas.microsoft.com/office/drawing/2010/main';
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006';
const XML='http://www.w3.org/XML/1998/namespace';
const XMLNS='http://www.w3.org/2000/xmlns/';
const prefixes=new Map([[P,'p'],[A,'a'],[A14,'a14'],[M,'m']]);
const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const key=n=>`${prefixes.get(n.namespaceURI)??'?'}:${n.localName}`;
const child=(n,ns,name)=>elements(n).find(c=>c.namespaceURI===ns&&c.localName===name);
const bad=()=>{throw new Error('수식 데이터 구조 또는 크기가 올바르지 않습니다.');};
const expr=['m:r','m:f','m:sSub','m:sSup','m:sSubSup','m:d','m:acc'];
const allowedChildren={
 'p:spPr':['a:xfrm','a:prstGeom','a:noFill','a:solidFill','a:ln'],
 'a:xfrm':['a:off','a:ext'], 'a:prstGeom':['a:avLst'],
 'p:txBody':['a:bodyPr','a:lstStyle','a:p'], 'a:bodyPr':['a:spAutoFit','a:noAutofit'],
 'a:p':['a:pPr','a:r','a14:m','a:endParaRPr'],
 'a:pPr':['a:lnSpc','a:spcBef','a:spcAft','a:buFont','a:buChar','a:buNone','a:buClrTx','a:buSzTx','a:buFontTx','a:defRPr'],
 'a:lnSpc':['a:spcPct','a:spcPts'], 'a:spcBef':['a:spcPct','a:spcPts'], 'a:spcAft':['a:spcPct','a:spcPts'],
 'a:r':['a:rPr','a:t'],
 'a:rPr':['a:ln','a:solidFill','a:latin','a:ea','a:cs'],
 'a:defRPr':['a:ln','a:solidFill','a:latin','a:ea','a:cs'],
 'a:endParaRPr':['a:ln','a:solidFill','a:latin','a:ea','a:cs'],
 'a:solidFill':['a:srgbClr','a:schemeClr'], 'a:srgbClr':['a:alpha','a:lumMod'], 'a:schemeClr':['a:lumMod'],
 'a:ln':['a:noFill','a:solidFill','a:prstDash'],
 'a14:m':['m:oMath','m:oMathPara'], 'm:oMathPara':['m:oMathParaPr','m:oMath'],
 'm:oMathParaPr':['m:jc'], 'm:oMath':expr, 'm:e':expr, 'm:num':expr, 'm:den':expr, 'm:sub':expr, 'm:sup':expr,
 'm:r':['m:rPr','a:rPr','m:t'], 'm:rPr':['m:sty'],
 'm:f':['m:fPr','m:num','m:den'], 'm:fPr':['m:ctrlPr'],
 'm:sSub':['m:sSubPr','m:e','m:sub'], 'm:sSubPr':['m:ctrlPr'],
 'm:sSup':['m:sSupPr','m:e','m:sup'], 'm:sSupPr':['m:ctrlPr'],
 'm:sSubSup':['m:sSubSupPr','m:e','m:sub','m:sup'], 'm:sSubSupPr':['m:ctrlPr'],
 'm:d':['m:dPr','m:e'], 'm:dPr':['m:begChr','m:endChr','m:ctrlPr'],
 'm:acc':['m:accPr','m:e'], 'm:accPr':['m:chr','m:ctrlPr'], 'm:ctrlPr':['a:rPr']
};
const runAttrs=['lang','altLang','b','i','u','cap','smtClean','dirty','err','sz'];
const fontAttrs=['typeface','panose','pitchFamily','charset'];
const allowedAttrs={
 'a:off':['x','y'], 'a:ext':['cx','cy'], 'a:prstGeom':['prst'],
 'a:bodyPr':['wrap','rtlCol','lIns','tIns','rIns','bIns','anchor'],
 'a:pPr':['marL','marR','indent','lvl','defTabSz','algn'],
 'a:rPr':runAttrs,'a:defRPr':runAttrs,'a:endParaRPr':runAttrs,
 'a:latin':fontAttrs,'a:ea':fontAttrs,'a:cs':fontAttrs,'a:buFont':fontAttrs,
 'a:buChar':['char'], 'a:spcPct':['val'],'a:spcPts':['val'],
 'a:srgbClr':['val'],'a:schemeClr':['val'],'a:alpha':['val'],'a:lumMod':['val'],
 'a:ln':['w'],'a:prstDash':['val'],
 'm:sty':['m:val'],'m:jc':['m:val'],'m:begChr':['m:val'],'m:endChr':['m:val'],'m:chr':['m:val'],
 'a:t':['xml:space'],'m:t':['xml:space']
};
const integerAttrs=new Set(['x','y','cx','cy','lIns','tIns','rIns','bIns','marL','marR','indent','lvl','defTabSz','sz','pitchFamily','charset','w']);
const booleanAttrs=new Set(['b','i','rtlCol','smtClean','dirty','err']);
const numericVal=new Set(['a:spcPct','a:spcPts','a:alpha','a:lumMod']);
const knownLeaf=new Set(['a:off','a:ext','a:avLst','a:noFill','a:spAutoFit','a:noAutofit','a:lstStyle','a:buFont','a:buChar','a:buNone','a:buClrTx','a:buSzTx','a:buFontTx','a:spcPct','a:spcPts','a:latin','a:ea','a:cs','a:alpha','a:lumMod','a:prstDash','a:t','m:t','m:sty','m:jc','m:begChr','m:endChr','m:chr']);

function parseXml(xml){
 if(typeof xml!=='string'||Buffer.byteLength(xml,'utf8')>100000||/<[!?]/.test(xml))bad();
 try{
  const doc=new DOMParser({onError:()=>bad()}).parseFromString(xml,'application/xml');
  if(doc.doctype||!doc.documentElement||[...doc.childNodes].filter(n=>n.nodeType===1).length!==1)bad();
  return doc;
 }catch{bad();}
}
function parseGeneratedSlide(xml){
 if(typeof xml!=='string'||Buffer.byteLength(xml,'utf8')>32*1024*1024)bad();
 const withoutDeclaration=xml.replace(/^\uFEFF?<\?xml\s[^?]*\?>/,'');
 if(/<[!?]/.test(withoutDeclaration))bad();
 try{return new DOMParser({onError:()=>bad()}).parseFromString(withoutDeclaration,'application/xml');}catch{bad();}
}
function validateAttr(node,attribute){
 if(attribute.namespaceURI===XMLNS){
  if(![P,A,A14,M].includes(attribute.value))bad();
  return;
 }
 const name=attribute.namespaceURI===M?`m:${attribute.localName}`:attribute.namespaceURI===XML?`xml:${attribute.localName}`:attribute.namespaceURI?'?':attribute.name;
 const tag=key(node),v=attribute.value;
 if(!(allowedAttrs[tag]??[]).includes(name)||v.length>256||/[\u0000-\u001f\u007f]/.test(v))bad();
 if(name==='xml:space'&&!['preserve','default'].includes(v))bad();
 if(booleanAttrs.has(name)&&!['0','1','true','false'].includes(v))bad();
 if(integerAttrs.has(name)&&(!/^-?\d+$/.test(v)||!Number.isSafeInteger(Number(v))||Math.abs(Number(v))>10000000000))bad();
 if(name==='val'&&numericVal.has(tag)&&(!/^-?\d+$/.test(v)||Math.abs(Number(v))>10000000))bad();
 const num=Number(v);
 if(['x','y','cx','cy'].includes(name)&&Math.abs(num)>2147483647)bad();
 if(['cx','cy'].includes(name)&&num<=0)bad();
 if(['lIns','tIns','rIns','bIns','marL','marR','defTabSz'].includes(name)&&(num<0||num>51206400))bad();
 if(name==='indent'&&Math.abs(num)>51206400)bad();
 if(name==='lvl'&&(num<0||num>8))bad();
 if(name==='sz'&&(num<100||num>400000))bad();
 if(name==='w'&&(num<0||num>20116800))bad();
 if(name==='pitchFamily'&&(num<0||num>255))bad();
 if(name==='charset'&&(num< -128||num>255))bad();
 if(name==='val'&&['a:alpha','a:lumMod'].includes(tag)&&(num<0||num>100000))bad();
 if(name==='val'&&tag==='a:spcPts'&&(num<0||num>158400))bad();
 if(name==='val'&&tag==='a:spcPct'&&(num<0||num>10000000))bad();
 if(name==='typeface'&&(!v||v.length>128))bad();
 if(['lang','altLang'].includes(name)&&!/^[a-z\d-]{1,40}$/i.test(v))bad();
 if(tag==='a:buChar'&&name==='char'&&[...v].length!==1)bad();
 if(tag==='a:bodyPr'&&name==='wrap'&&!['none','square'].includes(v))bad();
 if(tag==='a:bodyPr'&&name==='anchor'&&!['t','ctr','b','just','dist'].includes(v))bad();
 if(tag==='a:pPr'&&name==='algn'&&!['l','ctr','r','just','justLow','dist','thaiDist'].includes(v))bad();
 if(name==='cap'&&!['none','all','small'].includes(v))bad();
 if(tag==='a:prstGeom'&&name==='prst'&&v!=='rect')bad();
 if(tag==='a:srgbClr'&&name==='val'&&!/^[\da-f]{6}$/i.test(v))bad();
 if(tag==='a:schemeClr'&&name==='val'&&!/^(bg[12]|tx[12]|accent[1-6]|hlink|folHlink|dk[12]|lt[12])$/.test(v))bad();
 if(name==='panose'&&!/^[\da-f]{20}$/i.test(v))bad();
 if(name==='m:val'&&tag==='m:sty'&&!['p','b','i','bi'].includes(v))bad();
 if(name==='m:val'&&tag==='m:jc'&&!['left','right','center','centerGroup'].includes(v))bad();
 if(name==='m:val'&&['m:begChr','m:endChr','m:chr'].includes(tag)&&[...v].length>4)bad();
}
function one(n,tag,min=1,max=1){const count=elements(n).filter(e=>key(e)===tag).length;if(count<min||count>max)bad();}
function validateTree(root,expected){
 if(key(root)!==expected)bad();let count=0,textLength=0;
 function visit(n,depth){
  if(++count>6000||depth>64)bad();const tag=key(n),children=allowedChildren[tag];
  if(!children&&!knownLeaf.has(tag))bad();
  for(const a of [...n.attributes])validateAttr(n,a);
  for(const c of [...n.childNodes]){
   if(c.nodeType===1){if(!(children??[]).includes(key(c)))bad();visit(c,depth+1);}
   else if(c.nodeType===3||c.nodeType===4){
    if(!['a:t','m:t'].includes(tag)&&c.data.trim())bad();
    textLength+=c.data.length;if(textLength>50000)bad();
   }else bad();
  }
  if(tag==='p:spPr'){one(n,'a:xfrm');one(n,'a:prstGeom');one(n,'a:noFill',0);one(n,'a:solidFill',0);one(n,'a:ln',0);if(elements(n).filter(c=>['a:noFill','a:solidFill'].includes(key(c))).length!==1)bad();}
  if(tag==='a:xfrm'){one(n,'a:off');one(n,'a:ext');}
  if(tag==='a:prstGeom')one(n,'a:avLst');
  if(tag==='p:txBody'){one(n,'a:bodyPr');one(n,'a:lstStyle');one(n,'a:p',1,1000);}
  if(tag==='a:bodyPr'&&elements(n).length>1)bad();
  if(tag==='a14:m'){if(elements(n).length!==1)bad();}
  if(tag==='m:oMathPara'){one(n,'m:oMathParaPr',0);one(n,'m:oMath',1,100);}
  if(tag==='m:oMath'&&!elements(n).length)bad();
  if(tag==='m:f'){one(n,'m:fPr',0);one(n,'m:num');one(n,'m:den');}
  if(tag==='m:sSub'){one(n,'m:sSubPr',0);one(n,'m:e');one(n,'m:sub');}
  if(tag==='m:sSup'){one(n,'m:sSupPr',0);one(n,'m:e');one(n,'m:sup');}
  if(tag==='m:sSubSup'){one(n,'m:sSubSupPr',0);one(n,'m:e');one(n,'m:sub');one(n,'m:sup');}
  if(tag==='m:d'){one(n,'m:dPr',0);one(n,'m:e',1,100);}
  if(tag==='m:acc'){one(n,'m:accPr',0);one(n,'m:e');}
  if(tag==='a:r'){one(n,'a:rPr',0);one(n,'a:t');}
  if(tag==='m:r'){one(n,'m:rPr',0);one(n,'a:rPr',0);one(n,'m:t');}
 }
 visit(root,0);
}
function readBox(pr){
 const xf=child(pr,A,'xfrm'),off=child(xf,A,'off'),ext=child(xf,A,'ext');
 const read=(el,name)=>{const v=el?.getAttribute(name);if(!/^-?\d+$/.test(v??'')||!Number.isSafeInteger(Number(v))||Math.abs(Number(v))>10000000000)bad();return Number(v);};
 const box={x:read(off,'x'),y:read(off,'y'),w:read(ext,'cx'),h:read(ext,'cy')};if(box.w<=0||box.h<=0)bad();return box;
}
function validBox(box){
 if(!box||!['x','y','w','h'].every(k=>Number.isFinite(box[k])&&Math.abs(box[k])<=10000000000)||box.w<=0||box.h<=0)bad();
 return {x:box.x,y:box.y,w:box.w,h:box.h};
}
function validatedPayload(payload){
 if(!payload||payload.version!==1)bad();
 const pr=parseXml(payload.shapePrXml).documentElement,body=parseXml(payload.txBodyXml).documentElement;
 validateTree(pr,'p:spPr');validateTree(body,'p:txBody');
 const mathCount=body.getElementsByTagNameNS(M,'oMath').length;if(!mathCount||mathCount>1000)bad();
 const sourceBox=readBox(pr),themeDependencies=new Set();
 for(const e of [pr,body,...pr.getElementsByTagNameNS('*','*'),...body.getElementsByTagNameNS('*','*')]){
  if(['latin','ea','cs','buFont'].includes(e.localName)&&e.getAttribute('typeface')?.startsWith('+'))themeDependencies.add(`font:${e.getAttribute('typeface')}`);
  if(e.namespaceURI===A&&e.localName==='schemeClr')themeDependencies.add(`color:${e.getAttribute('val')}`);
 }
 if(payload.previewBox!==undefined)validBox(payload.previewBox);
 if(payload.previewHash!==undefined&&!/^[a-f0-9]{64}$/.test(payload.previewHash))bad();
 if(payload.previewSize!==undefined&&(!Number.isFinite(payload.previewSize?.width)||!Number.isFinite(payload.previewSize?.height)||payload.previewSize.width<=0||payload.previewSize.height<=0))bad();
 if(payload.previewBox){
  const b=payload.previewBox,relative=[(sourceBox.x-b.x)/b.w,(sourceBox.y-b.y)/b.h,sourceBox.w/b.w,sourceBox.h/b.h];
  if(relative.some(v=>!Number.isFinite(v)||Math.abs(v)>100))bad();
 }
 return {pr,body,sourceBox,mathCount,themeDependencies:[...themeDependencies].sort()};
}
export function validateNativeEquation(payload){
 const {sourceBox,mathCount,themeDependencies}=validatedPayload(payload);return {sourceBox,mathCount,themeDependencies};
}
// Scale only dimensions whose source values are known. Missing font sizes and
// other inherited formatting must not be inferred from the preview.
export function scaleNativeEquation(payload,scale){
 if(!Number.isFinite(scale)||scale<=0)bad();
 const {pr,body}=validatedPayload(payload);
 const resize=(element,name,defaultValue)=>{
  if(!element.hasAttribute(name)&&defaultValue===undefined)return;
  const value=element.hasAttribute(name)?Number(element.getAttribute(name)):defaultValue;
  element.setAttribute(name,String(Math.round(value*scale)));
 };
 for(const root of [pr,body])for(const element of [root,...root.getElementsByTagNameNS('*','*')]){
  if(element.namespaceURI!==A)continue;
  if(element.localName==='bodyPr')for(const [name,value] of [['lIns',91440],['rIns',91440],['tIns',45720],['bIns',45720]])resize(element,name,value);
  if(element.localName==='pPr')for(const name of ['marL','marR','indent','defTabSz'])resize(element,name);
  if(['rPr','defRPr','endParaRPr'].includes(element.localName))resize(element,'sz');
  if(element.localName==='spcPts')resize(element,'val');
  if(element.localName==='ln')resize(element,'w');
 }
 const serializer=new XMLSerializer(),result={...payload,shapePrXml:serializer.serializeToString(pr),txBodyXml:serializer.serializeToString(body)};
 try{validateNativeEquation(result);}catch{throw Object.assign(new Error('수식 서식 크기가 지원 범위를 벗어나 장표 크기를 변경할 수 없습니다.'),{code:'INPUT_INVALID'});}
 return result;
}
// Resolve theme slots while the source slide's checked theme and color map are
// available. Callers must supply the source theme's base RGB (before any
// luminance modifier), not the generated deck's theme color.
export function materializeNativeEquationTheme(payload,{fonts={},colors={}}={}){
 const {pr,body}=validatedPayload(payload);
 for(const root of [pr,body])for(const e of [root,...root.getElementsByTagNameNS('*','*')]){
  if(e.namespaceURI===A&&['latin','ea','cs','buFont'].includes(e.localName)&&e.getAttribute('typeface')?.startsWith('+')){
   const resolved=fonts[e.getAttribute('typeface')];
   if(typeof resolved!=='string'||!resolved||resolved.length>128||resolved.startsWith('+')||/[\u0000-\u001f\u007f]/.test(resolved))bad();
   e.setAttribute('typeface',resolved);
  }
  if(e.namespaceURI===A&&e.localName==='schemeClr'){
   const raw=colors[e.getAttribute('val')],color=typeof raw==='string'?raw.replace(/^#/,''):'';
   if(!/^[a-f\d]{6}$/i.test(color))bad();
   const rgb=e.ownerDocument.createElementNS(A,'a:srgbClr');rgb.setAttribute('val',color.toUpperCase());
   for(const n of [...e.childNodes])rgb.appendChild(n.cloneNode(true));
   e.parentNode.replaceChild(rgb,e);
  }
 }
 const serializer=new XMLSerializer(),result={...payload,shapePrXml:serializer.serializeToString(pr),txBodyXml:serializer.serializeToString(body)};
 return {...result,...validateNativeEquation(result)};
}
export function extractNativeEquation(alternateContent){
 if(alternateContent?.namespaceURI!==MC||alternateContent.localName!=='AlternateContent')bad();
 const alternatives=elements(alternateContent),choice=alternatives[0],fallback=alternatives[1];
 if(alternatives.length!==2||choice?.namespaceURI!==MC||choice.localName!=='Choice'||fallback?.namespaceURI!==MC||fallback.localName!=='Fallback'||choice.getAttribute('Requires')!=='a14'||choice.lookupNamespaceURI('a14')!==A14)bad();
 const shape=elements(choice)[0];if(elements(choice).length!==1||shape?.namespaceURI!==P||shape.localName!=='sp')bad();
 const pr=child(shape,P,'spPr'),body=child(shape,P,'txBody');
 if(!pr||!body||elements(shape).some(n=>n.namespaceURI!==P||!['nvSpPr','spPr','txBody'].includes(n.localName))||shape.getElementsByTagNameNS(P,'ph').length)bad();
 const serializer=new XMLSerializer(),payload={version:1,shapePrXml:serializer.serializeToString(pr),txBodyXml:serializer.serializeToString(body)};
 return {...payload,...validateNativeEquation(payload)};
}
function canonical(value,depth=0){
 if(depth>12)bad();
 if(value===null||typeof value==='boolean')return JSON.stringify(value);
 if(typeof value==='string'){if(value.length>10000)bad();return JSON.stringify(value);}
 if(typeof value==='number'){if(!Number.isFinite(value))bad();return JSON.stringify(value);}
 if(Array.isArray(value)){if(value.length>1000)bad();return `[${value.map(v=>canonical(v,depth+1)).join(',')}]`;}
 if(value&&typeof value==='object'&&(Object.getPrototypeOf(value)===Object.prototype||Object.getPrototypeOf(value)===null)){
  const keys=Object.keys(value).sort();if(keys.length>1000)bad();return `{${keys.map(k=>`${JSON.stringify(k)}:${canonical(value[k],depth+1)}`).join(',')}}`;
 }bad();
}
export function fingerprintEquationPreview(preview){
 if(!preview||!/^[a-f0-9]{64}$/i.test(preview.assetSha256)||![preview.width,preview.height].every(n=>Number.isFinite(n)&&n>0&&n<10000000)||!Number.isFinite(preview.opacity)||preview.opacity<0||preview.opacity>1)bad();
 const crop=preview.crop??{left:0,right:0,top:0,bottom:0};
 if(!['left','right','top','bottom'].every(k=>Number.isInteger(crop[k])&&crop[k]>=0&&crop[k]<100000)||crop.left+crop.right>=100000||crop.top+crop.bottom>=100000)bad();
 const appearance=preview.appearance??{};
 const data=canonical({assetSha256:preview.assetSha256.toLowerCase(),width:preview.width,height:preview.height,opacity:preview.opacity,crop,appearance});
 return createHash('sha256').update(data).digest('hex');
}
// The same adapter is used before HTML export and after browser measurement.
// Additional computed effects must be supplied as `style.equationEffects` by
// the measuring layer; unsupported CSS must be rejected there, too.
export function equationPreviewFromNode(node,asset){
 if(node?.kind!=='image'||!asset||!(asset.bytes instanceof Uint8Array)||!/^[a-f0-9]{64}$/i.test(asset.sha256??'')||createHash('sha256').update(asset.bytes).digest('hex')!==asset.sha256.toLowerCase())bad();
 const st=node.style??{},width=node.boxCssPx?.w,height=node.boxCssPx?.h,border=st.strokeWidth??0;
 const fill=typeof st.fill==='string'&&(/^(transparent|rgba\(\s*0\s*,\s*0\s*,\s*0\s*,\s*0(?:\.0+)?\s*\))$/i.test(st.fill.trim()))?'transparent':st.fill??'transparent';
 const appearance={rounding:node.content?.rounding===true,rotation:st.rotation??0,radius:st.radius??0,borderWidth:border,borderColor:border?st.stroke??'':null,fill,backgroundImage:st.backgroundImage??'none',shadow:st.shadow??null,effects:st.equationEffects??null};
 const preview={assetSha256:asset.sha256.toLowerCase(),width,height,opacity:st.opacity??1,crop:node.content?.crop??{left:0,right:0,top:0,bottom:0},appearance};
 fingerprintEquationPreview(preview);return preview;
}
export function bindEquationPreview(payload,previewBox,preview){
 const checked=validateNativeEquation(payload),box=validBox(previewBox),source=checked.sourceBox;
 const relative=[(source.x-box.x)/box.w,(source.y-box.y)/box.h,source.w/box.w,source.h/box.h];
 if(relative.some(v=>!Number.isFinite(v)||Math.abs(v)>100)||relative[2]<=0||relative[3]<=0)bad();
 return {...payload,...checked,previewBox:box,previewHash:fingerprintEquationPreview(preview),previewSize:{width:preview.width,height:preview.height}};
}
function pictureFallback(doc,picture){
 const nvPic=child(picture,P,'nvPicPr'),cnv=child(nvPic,P,'cNvPr'),blipFill=child(picture,P,'blipFill'),pr=child(picture,P,'spPr');
 if(!cnv||!blipFill||!pr)bad();
 const create=(ns,q)=>doc.createElementNS(ns,q),shape=create(P,'p:sp'),nv=create(P,'p:nvSpPr');
 nv.appendChild(cnv.cloneNode(true));nv.appendChild(create(P,'p:cNvSpPr'));nv.appendChild(create(P,'p:nvPr'));shape.appendChild(nv);
 const shapePr=pr.cloneNode(true),fill=create(A,'a:blipFill');
 for(const a of [...blipFill.attributes]){if(a.namespaceURI===XMLNS)continue;fill.setAttributeNS(a.namespaceURI,a.name,a.value);}
 for(const c of [...blipFill.childNodes])fill.appendChild(c.cloneNode(true));
 const firstPaint=elements(shapePr).find(n=>n.namespaceURI===A&&['noFill','solidFill','gradFill','blipFill','pattFill','grpFill','ln','effectLst','effectDag','scene3d','sp3d'].includes(n.localName));
 if(firstPaint&&['noFill','solidFill','gradFill','blipFill','pattFill','grpFill'].includes(firstPaint.localName))shapePr.replaceChild(fill,firstPaint);else shapePr.insertBefore(fill,firstPaint??null);
 shape.appendChild(shapePr);return shape;
}
function equationChoice(doc,picture,checked,previewBox){
 const source=checked.sourceBox,from=validBox(previewBox),xfrm=child(child(picture,P,'spPr'),A,'xfrm');
 if(!xfrm||xfrm.hasAttribute('rot')||xfrm.hasAttribute('flipH')||xfrm.hasAttribute('flipV'))bad();
 const pbox=readBox({childNodes:[xfrm]}),scaled={x:pbox.x+(source.x-from.x)/from.w*pbox.w,y:pbox.y+(source.y-from.y)/from.h*pbox.h,w:source.w/from.w*pbox.w,h:source.h/from.h*pbox.h};
 if(Object.values(scaled).some(v=>!Number.isFinite(v)||Math.abs(v)>10000000000)||scaled.w<=0||scaled.h<=0)bad();
 const shape=doc.createElementNS(P,'p:sp'),nv=doc.createElementNS(P,'p:nvSpPr');
 const cNv=child(child(picture,P,'nvPicPr'),P,'cNvPr');if(!cNv)bad();nv.appendChild(cNv.cloneNode(true));
 const nvShape=doc.createElementNS(P,'p:cNvSpPr');nvShape.setAttribute('txBox','1');nv.appendChild(nvShape);nv.appendChild(doc.createElementNS(P,'p:nvPr'));shape.appendChild(nv);
 const pr=checked.pr.cloneNode(true),shapeXfrm=child(pr,A,'xfrm'),off=child(shapeXfrm,A,'off'),ext=child(shapeXfrm,A,'ext');
 off.setAttribute('x',String(Math.round(scaled.x)));off.setAttribute('y',String(Math.round(scaled.y)));ext.setAttribute('cx',String(Math.round(scaled.w)));ext.setAttribute('cy',String(Math.round(scaled.h)));
 shape.appendChild(pr);shape.appendChild(checked.body.cloneNode(true));return shape;
}
export function applyNativeEquations(bytes,replacements){
 if(!Array.isArray(replacements))bad();if(!replacements.length)return bytes;
 const prepared=replacements.map(r=>{
  if(!Number.isSafeInteger(r.pptSlideNumber)||r.pptSlideNumber<1||!Number.isSafeInteger(r.pptObjectId)||r.pptObjectId<1)bad();
  const checked=validatedPayload(r.equation);if(!r.equation.previewBox||!r.equation.previewHash||!r.equation.previewSize)bad();
  const size=r.equation.previewSize;
  fingerprintEquationPreview(r.preview);
  if(!r.preview||Math.abs(r.preview.width-size.width)>.05||Math.abs(r.preview.height-size.height)>.05||r.equation.previewHash!==fingerprintEquationPreview({...r.preview,width:size.width,height:size.height}))throw new Error('수식 미리보기가 변경되어 원본 수식 복원을 중단했습니다.');
  return {...r,checked};
 });
 if(new Set(prepared.map(r=>`${r.pptSlideNumber}:${r.pptObjectId}`)).size!==prepared.length)bad();
 const parts=unzipSync(bytes),serializer=new XMLSerializer(),slides=new Map();
 for(const r of prepared){
  const path=`ppt/slides/slide${r.pptSlideNumber}.xml`;if(!parts[path])bad();
  let doc=slides.get(path);if(!doc){doc=parseGeneratedSlide(strFromU8(parts[path]));slides.set(path,doc);}
  const matches=[...doc.getElementsByTagNameNS(P,'cNvPr')].filter(n=>n.getAttribute('id')===String(r.pptObjectId));
  if(matches.length!==1||matches[0].parentNode?.localName!=='nvPicPr'||matches[0].parentNode?.parentNode?.localName!=='pic')bad();
  const picture=matches[0].parentNode.parentNode,wrapper=doc.createElementNS(MC,'mc:AlternateContent'),choice=doc.createElementNS(MC,'mc:Choice'),fallback=doc.createElementNS(MC,'mc:Fallback');
  wrapper.setAttributeNS(XMLNS,'xmlns:mc',MC);choice.setAttributeNS(XMLNS,'xmlns:a14',A14);choice.setAttribute('Requires','a14');
  choice.appendChild(equationChoice(doc,picture,r.checked,r.equation.previewBox));fallback.appendChild(pictureFallback(doc,picture));wrapper.appendChild(choice);wrapper.appendChild(fallback);
  picture.parentNode.replaceChild(wrapper,picture);
 }
 for(const [path,doc] of slides)parts[path]=strToU8(serializer.serializeToString(doc));
 return zipSync(parts,{level:6});
}
