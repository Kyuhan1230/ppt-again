import path from 'node:path';
import {strFromU8} from 'fflate';
import {DOMParser} from '@xmldom/xmldom';
import {diagnostic} from './model.mjs';
import {validateChart} from './charts.mjs';
import {readChartWorkbook,hasExcelPrecisionRisk} from './chart-workbook.mjs';

const C='http://schemas.openxmlformats.org/drawingml/2006/chart',A='http://schemas.openxmlformats.org/drawingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',REL='http://schemas.openxmlformats.org/package/2006/relationships';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006',C14='http://schemas.microsoft.com/office/drawing/2007/8/2/chart',C15='http://schemas.microsoft.com/office/drawing/2012/chart',C16='http://schemas.microsoft.com/office/drawing/2014/chart';
const CHART='application/vnd.openxmlformats-officedocument.drawingml.chart+xml',XLSX='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const chartLeaves=new Set(['v','f','ptCount','formatCode','date1904','lang','roundedCorners','style','autoUpdate','barDir','grouping','varyColors','idx','order','invertIfNegative','smooth','explosion','gapWidth','overlap','axId','delete','axPos','majorTickMark','minorTickMark','tickLblPos','crossAx','crosses','crossBetween','auto','lblAlgn','lblOffset','noMultiLvlLbl','majorUnit','min','max','orientation','firstSliceAng','symbol','size','dLblPos','numFmt','showLegendKey','showVal','showCatName','showSerName','showPercent','showBubbleSize','showLeaderLines','plotVisOnly','dispBlanksAs','showDLblsOverMax','autoTitleDeleted','bubble3D','overlay']);
const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const attrs=(n,k,fallback=null)=>n?.hasAttribute(k)?n.getAttribute(k):fallback;
const reject=(message,code='UNSUPPORTED_OBJECT',chartDetail=null)=>{throw Object.assign(new Error(message),{code,chartDetail});};
const requireValue=(condition,message,code='UNSUPPORTED_OBJECT')=>{if(!condition)reject(message,code);};
const children=(n,k,ns=C)=>elements(n).filter(c=>c.localName===k&&c.namespaceURI===ns);
function one(n,k,required=false,ns=C){const nodes=children(n,k,ns);requireValue(nodes.length<2&&(!required||nodes.length===1),'차트 필수 항목이 없거나 중복됩니다.','INPUT_INVALID');return nodes[0]??null;}
export function chartPrecisionRisk(root){
  for(const cache of [...root.getElementsByTagNameNS(C,'numLit'),...root.getElementsByTagNameNS(C,'numCache')])for(const point of children(cache,'pt'))if(hasExcelPrecisionRisk(one(point,'v',true).textContent))return true;
  return false;
}
function allowed(n,names,ns=C){
  const unsupported=elements(n).find(c=>c.namespaceURI!==ns||!names.includes(c.localName));
  if(unsupported)reject('지원 범위 밖의 차트 구조·서식이 있습니다.','UNSUPPORTED_OBJECT',unsupported.namespaceURI===C?{element:unsupported.localName}:null);
}
function numeric(value){requireValue(typeof value==='string'&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value.trim())&&Number.isFinite(Number(value)),'빈값·유한 수치가 아닌 차트 값은 읽을 수 없습니다.','CHART_DATA_MISMATCH');return Number(value);}
const number=(n,k,fallback=null)=>numeric(attrs(n,k,fallback===null?null:String(fallback)));
function index(n,k='val',max=1000){const value=attrs(n,k);requireValue(/^\d+$/.test(value??'')&&Number(value)<=max,'차트 인덱스가 잘못되었습니다.','CHART_DATA_MISMATCH');return Number(value);}
// Office-produced charts may store axis IDs as signed 32-bit integers even
// though the standard describes an unsigned value. Preserve the exact numeric
// identity and verify all references instead of rejecting that representation.
function axisId(n){const value=attrs(n,'val');requireValue(/^-?\d+$/.test(value??'')&&Number(value)>=-2147483648&&Number(value)<=2147483647,'차트 축 ID가 잘못되었습니다.','INPUT_INVALID');return Number(value);}
function flag(n,fallback=false){const value=attrs(n,'val',n||fallback?'1':'0');requireValue(['0','1','false','true'].includes(value),'차트 표시 값이 잘못되었습니다.','INPUT_INVALID');return ['1','true'].includes(value);}
const exact=(n,k,value,fallback=value)=>{
  const actual=attrs(n,k,fallback);
  if(actual!==value)reject('변경된 차트 배치·서식은 아직 지원하지 않습니다.','UNSUPPORTED_OBJECT',{element:n?.localName,attribute:k,value:actual});
};
const cleanAttrs=(n,names)=>[...n.attributes].every(a=>names.includes(a.name)||a.namespaceURI==='http://www.w3.org/2000/xmlns/');
const plainValue=n=>!elements(n).length&&!n.textContent.trim()&&cleanAttrs(n,['val']);
const booleanValue=n=>plainValue(n)&&['0','1','false','true'].includes(attrs(n,'val','1'));
const uniqueId=n=>n?.namespaceURI===C16&&n.localName==='uniqueId'&&plainValue(n)&&/^\{[\da-f]{8}-[\da-f]{4}-[\da-f]{4}-[\da-f]{4}-[\da-f]{12}\}$/i.test(attrs(n,'val')??'');
const showLeaderLines=n=>n?.namespaceURI===C15&&n.localName==='showLeaderLines'&&booleanValue(n);
function inverseSolidFill(n){
  const ext=n?.parentNode,list=ext?.parentNode,series=list?.parentNode,type=series?.parentNode;
  if(n?.namespaceURI!==C14||n.localName!=='invertSolidFillFmt'||ext?.namespaceURI!==C||ext.localName!=='ext'||attrs(ext,'uri')!=='{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}'||list?.namespaceURI!==C||list.localName!=='extLst'||series?.namespaceURI!==C||series.localName!=='ser'||type?.namespaceURI!==C||!['barChart','bar3DChart','bubbleChart'].includes(type.localName))return false;
  const plot=type.parentNode,chart=plot?.parentNode,root=chart?.parentNode;
  if(plot?.namespaceURI!==C||plot.localName!=='plotArea'||chart?.namespaceURI!==C||chart.localName!=='chart'||root?.namespaceURI!==C||root.localName!=='chartSpace'||root.ownerDocument?.documentElement!==root||children(root,'chart').length!==1||children(chart,'plotArea').length!==1||children(series,'extLst').length!==1||!cleanAttrs(list,[])||elements(list).filter(item=>item.namespaceURI===C&&item.localName==='ext'&&attrs(item,'uri')==='{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}').length!==1)return false;
  const flags=children(series,'invertIfNegative');
  if(flags.length>1||flags.some(flag=>!booleanValue(flag)))return false;
  const seriesProps=children(series,'spPr');if(seriesProps.length!==1||children(seriesProps[0],'solidFill',A).length!==1)return false;
  const only=(parent,ns,name)=>{const items=elements(parent);return items.length===1&&items[0].namespaceURI===ns&&items[0].localName===name?items[0]:null;};
  // PowerPoint accepts this combination despite the published format restriction.
  // For it, accept only a simple, fully validated RGB series fill and empty effects;
  // the original chart still needs image fallback to preserve future negative colors.
  if(flags.length){
    const primary=seriesProps[0],items=elements(primary),fill=children(primary,'solidFill',A)[0],color=only(fill,A,'srgbClr'),effects=children(primary,'effectLst',A);
    if(!cleanAttrs(primary,[])||primary.textContent.trim()||items.some(item=>item!==fill&&!effects.includes(item))||effects.length>1||effects.some(item=>!cleanAttrs(item,[])||elements(item).length||item.textContent.trim())||!cleanAttrs(fill,[])||!color||!plainValue(color)||!/^[\da-f]{6}$/i.test(attrs(color,'val')??''))return false;
  }
  const props=only(n,C14,'spPr'),fill=props&&only(props,A,'solidFill'),color=fill&&only(fill,A,'srgbClr');
  return !!color&&[n,props,fill].every(node=>cleanAttrs(node,[])&&!node.textContent.trim())&&plainValue(color)&&/^[\da-f]{6}$/i.test(attrs(color,'val')??'');
}
function extensions(n){
  if(!n)return;allowed(n,['ext']);
  for(const ext of elements(n)){
    const uri=attrs(ext,'uri'),items=elements(ext);
    requireValue(cleanAttrs(ext,['uri'])&&!ext.textContent.trim()&&(uri==='{C3380CC4-5D6E-409C-BE32-E72D297353CC}'&&items.length===1&&uniqueId(items[0])||uri==='{CE6537A1-D6FC-4f65-9D91-7224C49458BB}'&&(!items.length||items.length===1&&showLeaderLines(items[0]))||uri==='{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}'&&items.length===1&&inverseSolidFill(items[0])),'확장 차트 데이터·서식은 아직 지원하지 않습니다.');
  }
}
function rgb(fill,alpha=100000){
  requireValue(!!fill,'명시적인 차트 색이 없습니다.');allowed(fill,['srgbClr'],A);const c=one(fill,'srgbClr',true,A),hex=attrs(c,'val');
  requireValue(/^[\da-f]{6}$/i.test(hex??''),'이 차트 색은 명시적인 RGB가 아닙니다.');allowed(c,['alpha'],A);
  requireValue(number(one(c,'alpha',false,A),'val',100000)===alpha,'반투명·색 변환 차트 서식은 아직 지원하지 않습니다.');return '#'+hex.toLowerCase();
}
function area(n){
  if(!n)return;allowed(n,['solidFill','noFill','ln','effectLst'],A);
  const fill=one(n,'solidFill',false,A);if(fill)rgb(fill,0);
  const ln=one(n,'ln',false,A);if(ln){allowed(ln,['noFill'],A);requireValue(!!one(ln,'noFill',false,A),'차트 영역의 테두리는 아직 지원하지 않습니다.');}
  requireValue(!elements(one(n,'effectLst',false,A)).length,'차트 효과는 아직 지원하지 않습니다.');
}
function line(n,color,width){
  requireValue(!!n,'차트 선 서식이 없습니다.');allowed(n,['solidFill','prstDash','round','miter','bevel','headEnd','tailEnd'],A);
  requireValue(rgb(one(n,'solidFill',true,A))===color&&Math.abs(number(n,'w')-width)<=1,'변경된 차트 선 색·굵기는 아직 지원하지 않습니다.');
  exact(n,'cap','flat');exact(n,'cmpd','sng');exact(n,'algn','ctr');
  exact(one(n,'prstDash',false,A),'val','solid');for(const k of ['headEnd','tailEnd'])exact(one(n,k,false,A),'type','none');
}
function noLayout(n){if(n)requireValue(!elements(n).length,'수동으로 배치한 차트 요소는 아직 지원하지 않습니다.');}

// This reader retains one common visible typeface/size. Per-label overrides
// that merely replace inactive Office defaults are resolved before comparison.
function textReader(){
  const styles=[];
  const style=(pr,def=null,color='#223845')=>{
    const get=k=>attrs(pr,k,attrs(def,k)),part=k=>one(pr,k,false,A)??one(def,k,false,A);
    for(const p of [pr,def].filter(Boolean))allowed(p,['solidFill','latin','ea','cs'],A);
    requireValue([null,'0','false'].includes(get('b'))&&[null,'0','false'].includes(get('i'))&&[null,'none'].includes(get('u'))&&[null,'noStrike'].includes(get('strike'))&&[null,'none'].includes(get('cap'))&&Number(get('baseline')??0)===0&&Number(get('spc')??0)===0,'개별 차트 글자 서식은 아직 지원하지 않습니다.');
    const family=attrs(part('latin'),'typeface'),size=numeric(get('sz'))/100;
    requireValue(typeof family==='string'&&family.trim()&&family.length<=256&&family.isWellFormed()&&!/[\u0000-\u001f]/.test(family)&&!family.startsWith('+')&&size>0&&rgb(part('solidFill'))===color,'차트의 명시적인 공통 글꼴·색이 필요합니다.');
    for(const k of ['ea','cs'])requireValue(!attrs(part(k),'typeface')||attrs(part(k),'typeface')===family,'서로 다른 문자권 글꼴은 아직 지원하지 않습니다.');
    styles.push({family,size});
  };
  const body=n=>{allowed(n,['bodyPr','lstStyle','p'],A);const b=one(n,'bodyPr',true,A);requireValue(number(b,'rot',0)===0&&attrs(b,'vert','horz')==='horz'&&!elements(b).length&&!elements(one(n,'lstStyle',false,A)).length,'회전·상속 차트 글자 서식은 아직 지원하지 않습니다.');};
  const txPr=(n,color='#223845')=>{
    requireValue(!!n,'명시적인 차트 글자 서식이 없습니다.');body(n);const paragraphs=children(n,'p',A);requireValue(paragraphs.length===1,'복잡한 차트 문단은 아직 지원하지 않습니다.');
    const p=paragraphs[0];allowed(p,['pPr','endParaRPr'],A);const pp=one(p,'pPr',true,A);allowed(pp,['defRPr'],A);style(one(pp,'defRPr',true,A),null,color);
  };
  const title=n=>{
    if(!n)return '';allowed(n,['tx','layout','overlay','spPr','txPr','extLst']);noLayout(one(n,'layout'));requireValue(!flag(one(n,'overlay')),'겹쳐 배치한 차트 제목은 지원하지 않습니다.');area(one(n,'spPr'));extensions(one(n,'extLst'));
    const tx=one(n,'tx',true);allowed(tx,['rich']);const rich=one(tx,'rich',true);body(rich);const ps=children(rich,'p',A);requireValue(ps.length===1,'여러 문단 차트 제목은 지원하지 않습니다.');
    const p=ps[0],pp=one(p,'pPr',false,A),def=one(pp,'defRPr',false,A);allowed(p,['pPr','r','endParaRPr'],A);if(pp)allowed(pp,['defRPr'],A);
    let text='';for(const r of children(p,'r',A)){allowed(r,['rPr','t'],A);style(one(r,'rPr',false,A),def);text+=one(r,'t',true,A).textContent;}
    requireValue(text.length>0,'빈 차트 제목은 지원하지 않습니다.');return text;
  };
  return {style,txPr,title,finish(){requireValue(styles.length>0&&styles.every(s=>s.family===styles[0].family&&s.size===styles[0].size),'차트 글자의 공통 글꼴·크기가 서로 다릅니다.');return {fontFamily:styles[0].family,fontSize:styles[0].size*4/3,fontWeight:400,fontStyle:'normal',color:'#223845',opacity:1};}};
}

function range(formula,workbook){
  requireValue(typeof formula==='string'&&formula.length<=512&&!/[\[\]\\]/.test(formula),'외부·복잡한 차트 셀 참조는 지원하지 않습니다.');
  requireValue(workbook?.cells instanceof Map,'차트 참조를 검증할 내부 Excel 데이터가 없습니다.');
  const match=formula.match(/^(?:'((?:[^']|'')+)'|([^'!:]+))!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?$/);
  requireValue(!!match,'차트 참조는 내부 단일 시트 A1 범위여야 합니다.');
  const sheet=(match[1]?.replaceAll("''","'")??match[2]),cells=workbook.cells.get(sheet);requireValue(cells instanceof Map,'차트가 참조하는 내부 시트가 없습니다.','CHART_DATA_MISMATCH');
  const column=s=>[...s].reduce((v,c)=>v*26+c.charCodeAt(0)-64,0),name=n=>{let s='';for(;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
  const x1=column(match[3]),y1=Number(match[4]),x2=column(match[5]??match[3]),y2=Number(match[6]??match[4]);
  requireValue(x2>=x1&&y2>=y1&&x2<=16384&&y2<=1048576&&(x1===x2||y1===y2)&&(x2-x1+1)*(y2-y1+1)<=1000,'차트 셀 범위가 너무 크거나 단일 행·열이 아닙니다.');
  const values=[];for(let y=y1;y<=y2;y++)for(let x=x1;x<=x2;x++){const key=`${name(x)}${y}`;requireValue(cells.has(key),'차트의 현재 셀이 비어 있거나 없습니다.','CHART_DATA_MISMATCH');values.push(cells.get(key));}return values;
}
function decimalKey(value){
  const match=/^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/.exec(value.trim()),fraction=match[3]??'';let digits=(match[2]+fraction).replace(/^0+/,'');
  if(!digits)return '0';const zeros=/0+$/.exec(digits)?.[0].length??0;if(zeros)digits=digits.slice(0,-zeros);
  const exponent=Number(match[4]??0)-fraction.length+zeros;if(!Number.isSafeInteger(exponent))return null;
  return `${match[1]==='-'?'-':''}${digits}e${exponent}`;
}
function literalData(data,kind,{allowNumericFormat=false,allowRoundedNumbers=false}={}){
  const numericKind=kind==='num';allowed(data,numericKind?['formatCode','ptCount','pt','extLst']:['ptCount','pt','extLst']);extensions(one(data,'extLst'));
  const format=one(data,'formatCode');if(format){requireValue(!elements(format).length&&format.textContent.length<=100000,'차트 수치 서식이 잘못되었습니다.','INPUT_INVALID');if(!allowNumericFormat)requireValue(format.textContent==='General','서식이 지정된 차트 수치는 아직 지원하지 않습니다.');}
  const points=children(data,'pt'),count=one(data,'ptCount');
  requireValue(points.length>0&&points.length<=1000&&(!count||!elements(count).length&&index(count)===points.length),'차트 점 개수가 잘못되었습니다.','CHART_DATA_MISMATCH');
  const values=new Array(points.length),seen=new Set();let textUnits=0;
  for(const point of points){
    allowed(point,['v']);const i=index(point,'idx');requireValue(i<points.length&&!seen.has(i),'차트 점 인덱스가 중복되거나 범위를 벗어났습니다.','CHART_DATA_MISMATCH');seen.add(i);
    const node=one(point,'v',true),value=node.textContent;requireValue(!elements(node).length,'차트 점 값 안에 요소를 넣을 수 없습니다.','CHART_DATA_MISMATCH');
    requireValue(value.length<=100000&&(textUnits+=value.length)<=2000000&&value.isWellFormed()&&!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(value),'차트 점 문구가 잘못되었거나 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');
    if(numericKind){const number=numeric(value);requireValue(allowRoundedNumbers||decimalKey(value)===decimalKey(String(number)),'차트 숫자의 정밀도를 편집 가능한 형태로 보존할 수 없습니다.');values[i]=number;}else values[i]=value;
  }return values;
}
function referenced(parent,kind,workbook,{allowNumericFormat=false,allowRoundedNumbers=false}={}){
  const numericKind=kind==='num',multi=kind==='str'&&parent?.localName==='cat'&&!!one(parent,'multiLvlStrRef'),refName=multi?'multiLvlStrRef':kind+'Ref',cacheName=multi?'multiLvlStrCache':kind+'Cache',literalName=kind+'Lit';
  const direct=kind==='str'&&parent?.localName==='tx',permitted=[refName,...(direct?['v']:[literalName])];allowed(parent,permitted);
  const ref=one(parent,refName),lit=direct?one(parent,'v'):one(parent,literalName);requireValue(!!ref!==!!lit,'차트 데이터 원본이 없거나 중복됩니다.','INPUT_INVALID');
  if(lit){if(!direct)return literalData(lit,kind,{allowNumericFormat,allowRoundedNumbers});requireValue(!elements(lit).length&&lit.textContent.length<=100000&&lit.textContent.isWellFormed()&&!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(lit.textContent),'차트 계열 이름이 잘못되었습니다.','INPUT_INVALID');return [lit.textContent];}
  allowed(ref,['f',cacheName]);
  const formula=one(ref,'f',true);requireValue(!elements(formula).length,'차트 수식 안에 요소를 넣을 수 없습니다.','INPUT_INVALID');
  const values=range(formula.textContent,workbook),cache=one(ref,cacheName,true);allowed(cache,multi?['ptCount','lvl','extLst']:numericKind?['formatCode','ptCount','pt','extLst']:['ptCount','pt','extLst']);extensions(one(cache,'extLst'));
  // PptxGenJS wraps even a single category level; true multilevel labels remain unsupported.
  const points=multi?one(cache,'lvl',true):cache;if(multi)allowed(points,['pt']);
  const format=one(cache,'formatCode');if(format)requireValue(!elements(format).length&&format.textContent.length<=100000,'차트 수치 서식이 잘못되었습니다.','INPUT_INVALID');
  if(numericKind&&!allowNumericFormat)requireValue((format?.textContent??'General')==='General','서식이 지정된 차트 수치는 아직 지원하지 않습니다.');
  const count=one(cache,'ptCount',true);requireValue(!elements(count).length&&index(count)===values.length&&children(points,'pt').length===values.length,'현재 셀 수와 차트 캐시 수가 다릅니다.','CHART_DATA_MISMATCH');
  const seen=new Set();for(const point of children(points,'pt')){
    allowed(point,['v']);const i=index(point,'idx');requireValue(i<values.length&&!seen.has(i),'차트 캐시 인덱스가 중복되거나 범위를 벗어났습니다.','CHART_DATA_MISMATCH');seen.add(i);
    const node=one(point,'v',true);requireValue(!elements(node).length,'차트 캐시 값 안에 요소를 넣을 수 없습니다.','CHART_DATA_MISMATCH');const cached=node.textContent,value=numericKind?numeric(cached):cached;
    requireValue(typeof values[i]===(numericKind?'number':'string')&&value===values[i],'차트 캐시와 현재 내부 Excel 값이 다릅니다.','CHART_DATA_MISMATCH');
  }return values;
}

// Before handing a chart to Office, check all chart formulas and caches, not
// just the first presentation property that the editable reader understands.
function validateFallbackData(root,workbook){
  // An unsupported visual option must not hide malformed values later in XML.
  flag(one(root,'date1904'));flag(one(root,'roundedCorners'));
  const chartStyle=one(root,'style');if(chartStyle){const v=attrs(chartStyle,'val');requireValue(/^\d+$/.test(v??'')&&Number(v)>=1&&Number(v)<=48&&!elements(chartStyle).length,'차트 스타일 번호가 올바르지 않습니다.','INPUT_INVALID');}
  const refs=[],literals=[],names=[],formulas=[];
  const walk=n=>{for(const c of elements(n)){
    if(c.namespaceURI===C&&['strRef','numRef','multiLvlStrRef'].includes(c.localName))refs.push(c);
    if(c.namespaceURI===C&&['strLit','numLit'].includes(c.localName))literals.push(c);
    if(c.namespaceURI===C&&c.localName==='tx'&&one(c,'v'))names.push(c);
    if(c.namespaceURI===C&&c.localName==='f')formulas.push(c);
    if(c.namespaceURI===C&&c.localName==='gapWidth'){const v=attrs(c,'val');requireValue(/^\d+$/.test(v??'')&&Number(v)<=500,'막대 간격 값이 올바르지 않습니다.','INPUT_INVALID');}
    walk(c);
  }};walk(root);
  requireValue(refs.length+literals.length>0&&refs.length+literals.length<=1000&&formulas.length===refs.length,'차트 데이터를 안전하게 검증할 수 없습니다.');let points=0;
  for(const ref of refs){
    requireValue(formulas.includes(one(ref,'f',true)),'차트 수식의 위치가 올바르지 않습니다.','INPUT_INVALID');
    const values=referenced(ref.parentNode,ref.localName==='numRef'?'num':'str',workbook,{allowNumericFormat:true});points+=values.length;
  }
  // Office receives the original, unmodified bytes for an image fallback.
  for(const lit of literals){requireValue(['cat','val','xVal','yVal','bubbleSize'].includes(lit.parentNode?.localName),'차트 직접 데이터의 위치가 올바르지 않습니다.','INPUT_INVALID');const values=referenced(lit.parentNode,lit.localName==='numLit'?'num':'str',workbook,{allowNumericFormat:true,allowRoundedNumbers:true});points+=values.length;}
  for(const name of names){requireValue(name.parentNode?.localName==='ser','차트 계열 이름의 위치가 올바르지 않습니다.','INPUT_INVALID');referenced(name,'str',workbook);}
  requireValue(points<=10000,'차트 데이터 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');
  // A presentation-only failure can occur before the editable reader reaches
  // later series and axes. Validate their shared data and identity invariants
  // before passing the original package to Office.
  const chart=one(root,'chart',true),plot=one(chart,'plotArea',true);
  requireValue(root.getElementsByTagNameNS(C,'chart').length===1&&root.getElementsByTagNameNS(C,'plotArea').length===1,'차트 또는 그리기 영역이 중복되거나 위치가 잘못되었습니다.','INPUT_INVALID');
  const typeNames=['areaChart','area3DChart','barChart','bar3DChart','lineChart','line3DChart','pieChart','pie3DChart','ofPieChart','doughnutChart','radarChart','scatterChart','bubbleChart','stockChart','surfaceChart','surface3DChart'];
  allowed(plot,['layout',...typeNames,'catAx','valAx','dateAx','serAx','dTable','spPr','extLst']);
  {
    const types=elements(plot).filter(node=>node.namespaceURI===C&&typeNames.includes(node.localName));
    requireValue(types.length>0,'지원하는 차트 계열이 없습니다.','INPUT_INVALID');
    for(const series of root.getElementsByTagNameNS(C,'ser'))requireValue(types.includes(series.parentNode),'차트 계열의 위치가 올바르지 않습니다.','INPUT_INVALID');
    const axes=elements(plot).filter(node=>node.namespaceURI===C&&['catAx','valAx','dateAx','serAx'].includes(node.localName)),axisIds=new Set();
    for(const axis of axes){
      const id=axisId(one(axis,'axId',true));requireValue(!axisIds.has(id),'차트 축 ID가 중복됩니다.','INPUT_INVALID');axisIds.add(id);
      const scaling=one(axis,'scaling',true);for(const key of ['min','max','logBase']){const value=one(scaling,key);if(value)number(value,'val');}
      const minimum=one(scaling,'min'),maximum=one(scaling,'max'),majorUnit=one(axis,'majorUnit');
      if(minimum&&maximum)requireValue(number(minimum,'val')<number(maximum,'val'),'차트 축의 최소값은 최대값보다 작아야 합니다.','INPUT_INVALID');
      if(majorUnit)requireValue(number(majorUnit,'val')>0,'차트 축의 주요 간격은 양수여야 합니다.','INPUT_INVALID');
    }
    const axisCross=new Map();
    for(const axis of axes){const id=axisId(one(axis,'axId',true)),cross=axisId(one(axis,'crossAx',true));requireValue(axisIds.has(cross)&&cross!==id,'차트 교차 축을 찾을 수 없거나 자기 자신을 가리킵니다.','INPUT_INVALID');axisCross.set(id,cross);}
    for(const type of types){
      // Some PowerPoint-compatible producers emit one unused third axis ID for
      // a two-axis chart. Require both real axes to match and bound that surplus.
      const refs=children(type,'axId').map(axisId),matched=new Set(refs.filter(id=>axisIds.has(id)));
      const requiresAxes=!['pieChart','pie3DChart','ofPieChart','doughnutChart'].includes(type.localName);
      if(requiresAxes){
        requireValue(axisIds.size>=2&&refs.length>=2&&refs.length<=4&&new Set(refs).size===refs.length&&matched.size>=2&&refs.filter(id=>!axisIds.has(id)).length<=1,'차트가 참조하는 축을 찾을 수 없습니다.','INPUT_INVALID');
        for(const id of matched)requireValue(matched.has(axisCross.get(id)),'차트 축의 교차 관계가 계열에 맞지 않습니다.','INPUT_INVALID');
      }else requireValue(!refs.length,'원형 차트는 축을 참조할 수 없습니다.','INPUT_INVALID');
      const indices=new Set(),orders=new Set(),series=children(type,'ser');requireValue(series.length>0&&series.length<=1000,'차트 계열 수가 잘못되었습니다.','INPUT_INVALID');
      for(const item of series){
        const i=index(one(item,'idx',true)),order=index(one(item,'order',true));requireValue(!indices.has(i)&&!orders.has(order),'차트 계열 순서가 중복됩니다.','INPUT_INVALID');indices.add(i);orders.add(order);
        const scatter=['scatterChart','bubbleChart'].includes(type.localName),cat=one(item,scatter?'xVal':'cat',true),val=one(item,scatter?'yVal':'val',true),source=elements(cat)[0],catKind=source?.namespaceURI===C&&['numRef','numLit'].includes(source.localName)?'num':'str';
        const categories=referenced(cat,catKind,workbook,{allowNumericFormat:true,allowRoundedNumbers:true}),values=referenced(val,'num',workbook,{allowNumericFormat:true,allowRoundedNumbers:true});
        requireValue(categories.length===values.length,'차트 계열의 항목·값 수가 서로 다릅니다.','CHART_DATA_MISMATCH');
        const bubbles=one(item,'bubbleSize');if(bubbles){const sizes=referenced(bubbles,'num',workbook,{allowNumericFormat:true,allowRoundedNumbers:true});requireValue(sizes.length===values.length,'거품 차트의 크기·값 수가 서로 다릅니다.','CHART_DATA_MISMATCH');}
      }
    }
  }
}

export function readChartPackage(parts,chartPath,{budget,contentTypeFor,workbooks=new Map(),allowImageFallback=false}={}){
  const diagnostics=[],presentationWarnings=[];let workbookPath=null,referencedWorkbookPath=null,verifiedWorkbookPath=null,fallbackRoot=null,fallbackWorkbook=null;
  try{
    requireValue(typeof contentTypeFor==='function'&&contentTypeFor(chartPath)===CHART,'지원하는 차트 ContentType이 아닙니다.');
    const xml=file=>{requireValue(parts[file] instanceof Uint8Array&&parts[file].length>0&&parts[file].length<=16*1024*1024,'차트 부분이 없거나 크기 제한을 초과했습니다.','INPUT_INVALID');const value=strFromU8(parts[file]);requireValue(!/<!DOCTYPE|<!ENTITY/i.test(value),'DTD·엔터티는 지원하지 않습니다.');try{return new DOMParser({onError:()=>reject('차트 XML이 잘못되었습니다.','INPUT_INVALID')}).parseFromString(value,'application/xml');}catch{reject('차트 XML이 잘못되었습니다.','INPUT_INVALID');}};
    const root=xml(chartPath).documentElement;requireValue(root.namespaceURI===C&&root.localName==='chartSpace','차트 루트가 잘못되었습니다.','INPUT_INVALID');
    const ext=one(root,'externalData');if(ext){allowed(ext,['autoUpdate']);flag(one(ext,'autoUpdate'));}const rid=ext?.getAttributeNS(R,'id');if(ext)requireValue(!!rid,'차트 내부 데이터 관계가 없습니다.','INPUT_INVALID');
    const relPath=path.posix.join(path.posix.dirname(chartPath),'_rels',path.posix.basename(chartPath)+'.rels'),rels=parts[relPath]?xml(relPath).documentElement:null;
    if(ext)requireValue(!!rels,'차트 데이터 관계가 없습니다.','INPUT_INVALID');
    if(rels){requireValue(rels.namespaceURI===REL&&rels.localName==='Relationships','차트 관계 루트가 잘못되었습니다.','INPUT_INVALID');allowed(rels,['Relationship'],REL);}
    const ids=new Set();let target;
    for(const r of elements(rels)){
      const id=attrs(r,'Id'),to=attrs(r,'Target','');requireValue(id&&!ids.has(id),'차트 관계 ID가 중복되거나 없습니다.','INPUT_INVALID');ids.add(id);
      requireValue(['Internal',null].includes(attrs(r,'TargetMode'))&&attrs(r,'Type')===`${R}/package`,'차트의 외부·추가 관계는 지원하지 않습니다.');
      requireValue(id===rid&&!target&&!/[:\\%?#]/.test(to)&&to,'차트 데이터 관계가 잘못되었습니다.','INPUT_INVALID');target=to;
    }
    let workbook=null;
    if(ext){
      requireValue(!!target,'차트 내부 데이터가 없습니다.','INPUT_INVALID');workbookPath=path.posix.normalize(target.startsWith('/')?target.slice(1):path.posix.join(path.posix.dirname(chartPath),target));
      requireValue(/^ppt\/embeddings\/[^/]+\.xlsx$/.test(workbookPath)&&parts[workbookPath] instanceof Uint8Array&&contentTypeFor(workbookPath)===XLSX,'차트 데이터는 검증된 내부 XLSX여야 합니다.');
      // A validated internal relationship identifies the referenced workbook even
      // if that workbook fails safety checks. This is not validation of its data.
      referencedWorkbookPath=workbookPath;
      if(!workbooks.has(workbookPath))workbooks.set(workbookPath,readChartWorkbook(parts[workbookPath],{budget}));
      workbook=workbooks.get(workbookPath);if(workbook.diagnostics.some(d=>d.severity==='error'))return {content:null,style:null,workbookPath:null,referencedWorkbookPath,verifiedWorkbookPath:null,diagnostics:[...workbook.diagnostics]};verifiedWorkbookPath=workbookPath;
    }
    // Validate extension payloads and leaf elements before any editable or image result.
    let valueTextUnits=0,drawingTextUnits=0,hasInverseFill=false,hasLeaderLines=false;const drawingTextGroups=new Map();for(const node of root.getElementsByTagNameNS('*','*')){
      if(node.namespaceURI===C){
        if(node.localName==='extLst')extensions(node);
        if(chartLeaves.has(node.localName))requireValue(!elements(node).length,'차트 단일 값 안에 요소를 넣을 수 없습니다.',node.localName==='v'?'CHART_DATA_MISMATCH':'INPUT_INVALID');
        if(node.localName==='v'){const length=node.textContent.length;requireValue(length<=100000&&(valueTextUnits+=length)<=2000000,'차트 데이터 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');}
        if(node.localName==='invertIfNegative'){const parent=node.parentNode;requireValue(parent?.namespaceURI===C&&['ser','dPt'].includes(parent.localName)&&children(parent,'invertIfNegative').length===1&&booleanValue(node),'차트 음수 색상 표시 값이 잘못되었습니다.','INPUT_INVALID');}
      }else if(node.namespaceURI===A){
        requireValue(node.localName!=='extLst'||!elements(node).length,'검증하지 않은 차트 확장 데이터는 지원하지 않습니다.');
        if(node.localName==='t'){
          const value=node.textContent;requireValue(!elements(node).length,'차트 문구 안에 요소를 넣을 수 없습니다.','INPUT_INVALID');
          requireValue(value.length<=100000&&(drawingTextUnits+=value.length)<=2000000&&value.isWellFormed()&&!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(value),'차트 문구 크기 제한을 초과했거나 문자가 잘못되었습니다.','LIMIT_EXCEEDED');
          for(let parent=node.parentNode;parent&&parent!==root;parent=parent.parentNode){
            if(parent.namespaceURI===C&&['title','tx'].includes(parent.localName)){const size=(drawingTextGroups.get(parent)??0)+value.length;drawingTextGroups.set(parent,size);requireValue(size<=100000,'차트 문구 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');}
          }
        }
      }
      else if(node.namespaceURI===MC)requireValue(['AlternateContent','Choice','Fallback'].includes(node.localName),'검증하지 않은 차트 호환성 요소는 지원하지 않습니다.');
      else if(node.namespaceURI===C14){
        if(node.localName==='style')requireValue(node.parentNode?.namespaceURI===MC&&node.parentNode.localName==='Choice'&&plainValue(node)&&/^\d{1,3}$/.test(attrs(node,'val')??'')&&Number(attrs(node,'val'))>=1&&Number(attrs(node,'val'))<=148,'검증하지 않은 차트 확장 데이터는 지원하지 않습니다.');
        else{const inverse=node.localName==='invertSolidFillFmt'?node:node.localName==='spPr'?node.parentNode:null;requireValue(inverseSolidFill(inverse),'검증하지 않은 차트 확장 데이터는 지원하지 않습니다.');hasInverseFill=true;}
      }
      else if(node.namespaceURI===C15||node.namespaceURI===C16){const ext=node.parentNode,uri=attrs(ext,'uri');requireValue(ext?.namespaceURI===C&&ext.localName==='ext'&&ext.parentNode?.namespaceURI===C&&ext.parentNode.localName==='extLst'&&(uri==='{C3380CC4-5D6E-409C-BE32-E72D297353CC}'&&uniqueId(node)||uri==='{CE6537A1-D6FC-4f65-9D91-7224C49458BB}'&&showLeaderLines(node)),'검증하지 않은 차트 확장 데이터는 지원하지 않습니다.');if(node.localName==='showLeaderLines'&&flag(node))hasLeaderLines=true;}
      else reject('검증하지 않은 차트 확장 데이터는 지원하지 않습니다.');
    }
    if(allowImageFallback){fallbackRoot=root;fallbackWorkbook=workbook;}
    if(hasInverseFill)reject('음수 계열의 색상 설정은 편집 가능한 형태로 지원하지 않습니다.');
    if(hasLeaderLines)reject('차트 데이터 레이블 연결선은 편집 가능한 형태로 지원하지 않습니다.');
    allowed(root,['date1904','lang','roundedCorners','style','chart','spPr','txPr','externalData','extLst']);extensions(one(root,'extLst'));
    const date1904=flag(one(root,'date1904')),rounded=flag(one(root,'roundedCorners')),chartArea=one(root,'spPr');const chartStyle=one(root,'style');if(chartStyle){const value=attrs(chartStyle,'val');requireValue(/^\d+$/.test(value??'')&&Number(value)>=1&&Number(value)<=48&&!elements(chartStyle).length,'차트 스타일 번호가 올바르지 않습니다.','INPUT_INVALID');if(value!=='2')presentationWarnings.push('선택한 차트 스타일은 아직 재현하지 못합니다.');}
    // With an explicitly transparent fill, invisible border and no effects,
    // rounding the chart area has no visible geometry to preserve.
    if(rounded){const fill=one(chartArea,'solidFill',false,A),noFill=one(chartArea,'noFill',false,A),outline=one(chartArea,'ln',false,A),noOutline=one(outline,'noFill',false,A);requireValue(!(fill&&noFill)&&(!noFill||!elements(noFill).length)&&(!noOutline||!elements(noOutline).length),'차트 영역 채우기 구조가 잘못되었습니다.','INPUT_INVALID');area(chartArea);requireValue(!!chartArea&&(!!fill||!!noFill)&&!!noOutline,'둥근 차트 영역의 배경·테두리는 아직 지원하지 않습니다.');}else area(chartArea);
    const chart=one(root,'chart',true);allowed(chart,['title','autoTitleDeleted','plotArea','legend','plotVisOnly','dispBlanksAs','showDLblsOverMax','extLst']);extensions(one(chart,'extLst'));
    requireValue(flag(one(chart,'plotVisOnly'),true),'숨은 데이터 표시는 아직 지원하지 않습니다.');flag(one(chart,'showDLblsOverMax')); // Every value must remain inside the explicit axis range below.
    exact(one(chart,'dispBlanksAs'),'val','gap');
    const plot=one(chart,'plotArea',true);allowed(plot,['layout','barChart','lineChart','pieChart','catAx','valAx','spPr','extLst']);noLayout(one(plot,'layout'));area(one(plot,'spPr'));extensions(one(plot,'extLst'));
    const types=elements(plot).filter(n=>['barChart','lineChart','pieChart'].includes(n.localName));requireValue(types.length===1,'혼합·3D 차트는 지원하지 않습니다.');const type=types[0],kind=type.localName.slice(0,-5);
    allowed(type,['varyColors','ser','dLbls','extLst',...(kind==='bar'?['barDir','grouping','gapWidth','overlap','axId']:kind==='line'?['grouping','marker','smooth','axId']:['firstSliceAng'])]);extensions(one(type,'extLst'));
    let gapWidth;
    if(kind==='bar'){exact(one(type,'barDir',true),'val','col');exact(one(type,'grouping',true),'val','clustered');gapWidth=number(one(type,'gapWidth'),'val',150);requireValue(Number.isInteger(gapWidth)&&gapWidth>=0&&gapWidth<=500,'막대 간격 값이 올바르지 않습니다.','INPUT_INVALID');requireValue(number(one(type,'overlap'),'val',0)===0,'변경된 막대 겹침은 지원하지 않습니다.');}
    if(kind==='line'){exact(one(type,'grouping'),'val','standard');requireValue(!flag(one(type,'smooth'))&&flag(one(type,'marker'),true),'곡선·표시가 없는 선 차트는 지원하지 않습니다.');}
    if(kind==='pie')requireValue(number(one(type,'firstSliceAng'),'val',0)===0,'회전한 원형 차트는 지원하지 않습니다.');
    requireValue(flag(one(type,'varyColors'))===(kind==='pie'),'개별 색이 지정된 차트는 지원하지 않습니다.');
    const texts=textReader(),title=texts.title(one(chart,'title'));requireValue(!title||!flag(one(chart,'autoTitleDeleted')),'제목 표시 정보가 서로 다릅니다.');
    const legend=one(chart,'legend');if(legend){allowed(legend,['legendPos','layout','overlay','txPr','spPr','extLst']);exact(one(legend,'legendPos',true),'val','b');requireValue(!flag(one(legend,'overlay')),'겹친 차트 범례는 지원하지 않습니다.');noLayout(one(legend,'layout'));area(one(legend,'spPr'));extensions(one(legend,'extLst'));texts.txPr(one(legend,'txPr',true));}
    const axes={},axisNodes=[...children(plot,'catAx'),...children(plot,'valAx')];
    if(kind==='pie')requireValue(axisNodes.length===0,'원형 차트에는 축을 사용할 수 없습니다.');
    else{
      const cat=one(plot,'catAx',true),val=one(plot,'valAx',true);requireValue(axisNodes.length===2,'보조축은 아직 지원하지 않습니다.');
      for(const [axis,name,other,titleKey] of [[cat,'b',val,'xTitle'],[val,'l',cat,'yTitle']]){
        allowed(axis,['axId','scaling','delete','axPos','majorGridlines','minorGridlines','title','numFmt','majorTickMark','minorTickMark','tickLblPos','spPr','txPr','crossAx','crosses','crossBetween','auto','lblAlgn','lblOffset','noMultiLvlLbl','majorUnit','extLst']);extensions(one(axis,'extLst'));
        requireValue(!flag(one(axis,'delete'))&&!one(axis,'minorGridlines'),'숨긴 축·보조 눈금선은 지원하지 않습니다.');exact(one(axis,'axPos',true),'val',name);exact(one(axis,'majorTickMark'),'val','none');exact(one(axis,'minorTickMark'),'val','none');exact(one(axis,'tickLblPos'),'val','low');exact(one(axis,'crosses'),'val','autoZero');
        requireValue(index(one(axis,'crossAx',true),'val',4294967295)===index(one(other,'axId',true),'val',4294967295),'차트 축 연결이 다릅니다.','INPUT_INVALID');
        const scaling=one(axis,'scaling',true);allowed(scaling,axis===val?['orientation','min','max']:['orientation']);exact(one(scaling,'orientation'),'val','minMax');
        const format=one(axis,'numFmt');exact(format,'formatCode','General');if(date1904&&axis===val)requireValue(['0','false'].includes(attrs(format,'sourceLinked')),'날짜 체계의 원본 연결 숫자 서식은 아직 지원하지 않습니다.');texts.txPr(one(axis,'txPr',true));const label=texts.title(one(axis,'title'));if(label)axes[titleKey]=label;
        if(axis===val){requireValue(!!one(axis,'majorGridlines'),'눈금선을 제거한 차트는 아직 지원하지 않습니다.');axes.min=number(one(scaling,'min',true),'val');axes.max=number(one(scaling,'max',true),'val');axes.majorUnit=number(one(axis,'majorUnit',true),'val');exact(one(axis,'crossBetween'),'val','between');}
        else{requireValue(!one(axis,'majorGridlines')&&!one(axis,'majorUnit')&&flag(one(axis,'auto'),true)&&flag(one(axis,'noMultiLvlLbl'),true),'다단·수치 범주 축은 지원하지 않습니다.');exact(one(axis,'lblAlgn'),'val','ctr');requireValue(number(one(axis,'lblOffset'),'val',100)===100,'변경된 축 레이블 간격은 지원하지 않습니다.');}
      }
      const required=[cat,val].map(n=>attrs(one(n,'axId',true),'val')),references=children(type,'axId').map(n=>attrs(n,'val'));
      // PptxGenJS 4 also writes one unused series-axis ID; Office removes it.
      requireValue(new Set(required).size===2&&new Set(references).size===references.length&&references.length>=2&&references.length<=3&&required.every(id=>references.includes(id)),'차트 축 참조가 잘못되었습니다.','INPUT_INVALID');
    }
    const rawSeries=children(type,'ser');requireValue(rawSeries.length>0&&rawSeries.length<=10,'차트 계열 수 제한을 초과했습니다.');const order=new Set(),indices=new Set();
    for(const s of rawSeries){const i=index(one(s,'idx',true)),o=index(one(s,'order',true));requireValue(!indices.has(i)&&!order.has(o),'차트 계열 순서가 중복됩니다.','INPUT_INVALID');indices.add(i);order.add(o);}
    rawSeries.sort((a,b)=>index(one(a,'order',true))-index(one(b,'order',true)));let categories;
    const labels=(series,values)=>{
      const global=one(type,'dLbls'),own=one(series,'dLbls'),points=children(own,'dLbl'),byIndex=new Map();
      requireValue(!children(global,'dLbl').length,'차트 전체의 개별 레이블 지정은 아직 지원하지 않습니다.');
      for(const group of [global,own].filter(Boolean)){allowed(group,['dLbl','numFmt','spPr','txPr','dLblPos','showLegendKey','showVal','showCatName','showSerName','showPercent','showBubbleSize','showLeaderLines','extLst']);extensions(one(group,'extLst'));}
      for(const p of points){allowed(p,['idx','numFmt','spPr','txPr','dLblPos','showLegendKey','showVal','showCatName','showSerName','showPercent','showBubbleSize','showLeaderLines','extLst']);extensions(one(p,'extLst'));const i=index(one(p,'idx',true));requireValue(i<values.length&&!byIndex.has(i),'차트 레이블 인덱스가 잘못되었습니다.');byIndex.set(i,p);}
      for(let i=0;i<values.length;i++){
        const p=byIndex.get(i),pick=k=>one(p,k)??one(own,k)??one(global,k);
        for(const k of ['showLegendKey','showVal','showCatName','showSerName','showPercent','showBubbleSize','showLeaderLines'])requireValue(flag(pick(k))===(kind==='pie'&&k==='showCatName'),'현재 계약에 없는 차트 레이블은 지원하지 않습니다.');
        if(kind==='pie'){exact(pick('dLblPos'),'val','ctr');texts.txPr(pick('txPr'),'#ffffff');area(pick('spPr'));exact(pick('numFmt'),'formatCode','General');}
      }
    };
    const series=rawSeries.map(s=>{
      allowed(s,['idx','order','tx','spPr','invertIfNegative','marker','dPt','dLbls','cat','val','smooth','explosion','extLst']);extensions(one(s,'extLst'));
      requireValue(!flag(one(s,'invertIfNegative'))&&!flag(one(s,'smooth'))&&number(one(s,'explosion'),'val',0)===0,'변경된 계열 효과는 지원하지 않습니다.');
      const names=referenced(one(s,'tx',true),'str',workbook),cats=referenced(one(s,'cat',true),'str',workbook),values=referenced(one(s,'val',true),'num',workbook);
      requireValue(names.length===1&&cats.length===values.length&&(!categories||JSON.stringify(categories)===JSON.stringify(cats)),'차트 계열의 항목·값 수가 서로 다릅니다.','CHART_DATA_MISMATCH');categories=cats;labels(s,values);
      const props=one(s,'spPr',true);allowed(props,['solidFill','ln','effectLst'],A);requireValue(!elements(one(props,'effectLst',false,A)).length,'계열 효과는 지원하지 않습니다.');
      const points=children(s,'dPt');let color;
      if(kind!=='pie'){requireValue(!points.length,'개별 데이터 색은 아직 지원하지 않습니다.');color=rgb(one(kind==='line'?one(props,'ln',true,A):props,'solidFill',true,A));}
      else{
        const pointMap=new Map();for(const p of points){allowed(p,['idx','bubble3D','spPr','extLst']);extensions(one(p,'extLst'));requireValue(!flag(one(p,'bubble3D')),'3D 데이터는 지원하지 않습니다.');const i=index(one(p,'idx',true));requireValue(i<values.length&&!pointMap.has(i),'데이터 색 인덱스가 잘못되었습니다.');pointMap.set(i,p);}
        for(let i=0;i<values.length;i++){const props=one(pointMap.get(i),'spPr')??one(s,'spPr',true),fill=rgb(one(props,'solidFill',true,A));requireValue(!color||color===fill,'각 조각의 다른 색은 아직 지원하지 않습니다.');color=fill;}
      }return {name:names[0],values,color};
    });
    const content={type:kind,categories,series,title,legend:!!legend,axes,...(kind==='bar'&&gapWidth!==33?{gapWidth}:{})},style=texts.finish(),unit=style.fontSize*3/4/12*12700;
    for(const axis of axisNodes){const props=one(axis,'spPr',true);allowed(props,['ln','effectLst'],A);line(one(props,'ln',true,A),'#475569',unit);requireValue(!elements(one(props,'effectLst',false,A)).length,'축 효과는 지원하지 않습니다.');const grid=one(axis,'majorGridlines');if(grid){allowed(grid,['spPr']);const gp=one(grid,'spPr',true);allowed(gp,['ln'],A);line(one(gp,'ln',true,A),'#cbd5e1',unit);}}
    for(const [i,s] of rawSeries.entries()){
      const props=one(s,'spPr',true);
      if(kind==='line'){
        line(one(props,'ln',true,A),series[i].color,2*unit);const marker=one(s,'marker',true);allowed(marker,['symbol','size','spPr']);exact(one(marker,'symbol',true),'val','circle');requireValue(number(one(marker,'size',true),'val')===Math.round(6*unit/12700),'변경된 마커 크기는 지원하지 않습니다.');
        const mp=one(marker,'spPr',true);allowed(mp,['solidFill','ln','effectLst'],A);requireValue(rgb(one(mp,'solidFill',true,A))===series[i].color&&!elements(one(mp,'effectLst',false,A)).length,'개별 마커 서식은 지원하지 않습니다.');line(one(mp,'ln',true,A),series[i].color,unit);
      }else if(kind==='pie'){
        const pointProps=new Map(children(s,'dPt').map(p=>[index(one(p,'idx',true)),one(p,'spPr',true)]));
        for(let j=0;j<categories.length;j++){const p=pointProps.get(j)??props;allowed(p,['solidFill','ln','effectLst'],A);requireValue(!elements(one(p,'effectLst',false,A)).length,'원형 차트 효과는 지원하지 않습니다.');line(one(p,'ln',true,A),'#ffffff',unit);}
      }
      else requireValue(!one(props,'ln',false,A),'변경된 막대 테두리는 아직 지원하지 않습니다.');
    }
    const validation=validateChart(content);
    // A fixed PowerPoint axis may deliberately clip a valid edited value. Our
    // editable HTML chart contract requires every point inside the axis, so
    // preserve the original chart rather than changing its bounds. Only this
    // exact range error is recoverable; malformed/reversed axes remain errors.
    const fixedAxisClips=validation.errors.length===1&&validation.errors[0].path==='axes'&&validation.errors[0].message==='Axis range must include every value'&&Number.isFinite(axes.min)&&Number.isFinite(axes.max)&&axes.min<axes.max&&series.some(item=>item.values.some(value=>value<axes.min||value>axes.max));
    if(fixedAxisClips)reject('고정 축 범위 밖의 값이 있어 차트 원본을 보존합니다.');
    requireValue(validation.valid,'현재 차트 값·축이 지원 계약에 맞지 않습니다.','INPUT_INVALID');
    // Rebuilding a chart from JavaScript numbers would discard the exact
    // original decimal strings, including extra workbook cells. Retain the
    // verified native source so the warning survives later conversions.
    if(chartPrecisionRisk(root)||workbook?.numericPrecisionRisk)reject('긴 숫자의 원본 정밀도를 유지하기 위해 차트와 통합 문서를 보존합니다.');
    // Only these known presentation-only differences can be recovered. Reach this
    // point only after package safety, all formulas/caches, axes and model checks.
    if(presentationWarnings.length){for(const message of presentationWarnings)diagnostics.push({...diagnostic('UNSUPPORTED_OBJECT',message),recoverable:true,reasonKey:'PPTX_CHART_PRESENTATION_UNSUPPORTED'});return {content:null,style:null,workbookPath:null,referencedWorkbookPath,verifiedWorkbookPath,diagnostics,imageFallbackEligible:allowImageFallback};}
    return {content,style,workbookPath,referencedWorkbookPath,verifiedWorkbookPath,diagnostics};
  }catch(error){let e=error,imageFallbackEligible=false;
    if(e.code==='UNSUPPORTED_OBJECT'&&fallbackRoot){try{validateFallbackData(fallbackRoot,fallbackWorkbook);imageFallbackEligible=true;}catch(validationError){e=validationError;}}
    diagnostics.push({...diagnostic(['INPUT_INVALID','UNSUPPORTED_OBJECT','CHART_DATA_MISMATCH','LIMIT_EXCEEDED'].includes(e.code)?e.code:'INPUT_INVALID',e.message),...(e.chartDetail?{chartDetail:e.chartDetail}:{})});return {content:null,style:null,workbookPath:null,referencedWorkbookPath,verifiedWorkbookPath,diagnostics,imageFallbackEligible};}
}
