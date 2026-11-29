import path from 'node:path';
import {createHash} from 'node:crypto';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {strToU8,zipSync} from 'fflate';
import {createPackageBudget,unzipBudgeted} from './package-budget.mjs';
import {readChartPackage,chartPrecisionRisk} from './read-chart.mjs';
import {validatePngStructure} from './png-duotone.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const C='http://schemas.openxmlformats.org/drawingml/2006/chart';
const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL='http://schemas.openxmlformats.org/package/2006/relationships';
const CT='http://schemas.openxmlformats.org/package/2006/content-types';
const XMLNS='http://www.w3.org/2000/xmlns/';
const CHART='application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const XLSX='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const chartLimit=4*1024*1024,workbookLimit=8*1024*1024,totalLimit=12*1024*1024,maxCharts=256;
const elements=node=>[...(node?.childNodes??[])].filter(n=>n.nodeType===1);
const children=(node,ns,name)=>elements(node).filter(n=>n.namespaceURI===ns&&n.localName===name);
const all=(node,ns,name)=>[...node.getElementsByTagNameNS(ns,name)];
const fail=(message,code='INPUT_INVALID')=>{throw Object.assign(new Error(message),{code});};
const check=(yes,message,code)=>{if(!yes)fail(message,code);};
const one=(node,ns,name)=>{const found=children(node,ns,name);check(found.length===1,`차트에 필요한 ${name} 항목이 없거나 중복됩니다.`);return found[0];};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');

function parseXml(bytes){
 check(bytes instanceof Uint8Array&&bytes.length>0,'차트 XML이 없습니다.');
 let value;try{value=new TextDecoder('utf-8',{fatal:true}).decode(bytes);}catch{fail('차트 XML의 인코딩이 잘못되었습니다.');}
 check(!/<!DOCTYPE|<!ENTITY/i.test(value),'차트 DTD와 엔터티는 지원하지 않습니다.');
 check(!/<\?(?!xml\s)[\s\S]*?\?>/i.test(value),'차트 처리 명령은 지원하지 않습니다.');
 const encoding=/^\s*<\?xml\b[^?]*\bencoding\s*=\s*['"]([^'"]+)/i.exec(value)?.[1];
 check(!encoding||/^utf-8$/i.test(encoding),'차트 XML은 UTF-8이어야 합니다.');
 try{return new DOMParser({onError:()=>fail('차트 XML이 잘못되었습니다.')}).parseFromString(value,'application/xml');}
 catch{fail('차트 XML이 잘못되었습니다.');}
}

// Links and relationship-bearing markup cannot be passed on solely on the
// strength of a hash or a successful chart value parse.
function inspectChart(bytes,{requireWorkbook=true}={}){
 check(bytes.length<=chartLimit,'차트 XML 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');
 const doc=parseXml(bytes),root=doc.documentElement;
 check(root?.namespaceURI===C&&root.localName==='chartSpace','차트 루트가 잘못되었습니다.');
 const direct=children(root,C,'externalData'),every=all(root,C,'externalData');
 check(direct.length===every.length&&direct.length<2&&(!requireWorkbook||direct.length===1),'차트 데이터 관계가 없거나 중복됩니다.');
 const ext=direct[0]??null,id=ext?.getAttributeNS(R,'id')??null;
 if(ext)check(/^[A-Za-z_][A-Za-z0-9_.-]{0,63}$/.test(id??''),'차트 데이터 관계 ID가 잘못되었습니다.');
 for(const node of [root,...all(root,'*','*')]){
  check(!/^(?:hlinkClick|hlinkMouseOver|hyperlink|userShapes|oleObject|control|macro|blip)$/i.test(node.localName),'차트의 연결·활성 요소는 보존할 수 없습니다.');
  for(const attr of [...node.attributes]){
   if(attr.namespaceURI===XMLNS)continue;
   if(attr.namespaceURI===R){check(node===ext&&attr.localName==='id','차트의 추가 관계는 지원하지 않습니다.');continue;}
   check(!attr.namespaceURI||attr.namespaceURI==='http://www.w3.org/XML/1998/namespace','차트 속성의 네임스페이스가 지원되지 않습니다.');
   check(!/^(?:macro|action|href|src|link|embed|target|targetMode)$/i.test(attr.localName),'차트의 연결·활성 속성은 지원하지 않습니다.');
  }
 }
 return {id,doc,root};
}

function decodeBase64(value,limit){
 check(typeof value==='string'&&value.length>0&&value.length<=Math.ceil(limit/3)*4&&/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value),'차트 데이터가 올바른 Base64가 아니거나 크기 제한을 초과했습니다.');
 const bytes=Buffer.from(value,'base64');check(bytes.length>0&&bytes.length<=limit&&bytes.toString('base64')===value,'차트 데이터 인코딩이 잘못되었습니다.');return bytes;
}
function ensureResult(result,{requireWorkbook=true}={}){
 check((!requireWorkbook||!!result.verifiedWorkbookPath)&&(!!result.content||result.imageFallbackEligible===true),'원본 차트와 내부 데이터의 관계 또는 값 검증에 실패했습니다.',result.diagnostics?.[0]?.code);
}
function preservedParts(chartBytes,workbookBytes,id){
 const parts=Object.create(null),chartPath='ppt/charts/chart1.xml',workbookPath='ppt/embeddings/preserved.xlsx';
 parts[chartPath]=chartBytes;parts[workbookPath]=workbookBytes;
 parts['ppt/charts/_rels/chart1.xml.rels']=strToU8(`<Relationships xmlns="${REL}"><Relationship Id="${id}" Type="${R}/package" Target="../embeddings/preserved.xlsx"/></Relationships>`);
 return {parts,chartPath,workbookPath};
}

const escapeText=value=>value.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
function columnName(index){let out='';for(let n=index;n;n=Math.floor((n-1)/26))out=String.fromCharCode(65+(n-1)%26)+out;return out;}

// Convert validated direct literals into fixed internal cells and references.
// Numeric XML strings are copied verbatim; no number-to-string conversion occurs.
function workbookFromLiterals(doc){
 const root=doc.documentElement,datasets=[];
 check(!all(root,C,'externalData').length&&!all(root,C,'f').length,'기존 차트 참조를 임의로 바꿀 수 없습니다.');
 const create=name=>doc.createElementNS(C,`c:${name}`);
 for(const literal of [...all(root,C,'strLit'),...all(root,C,'numLit')]){
  const numeric=literal.localName==='numLit',points=children(literal,C,'pt'),values=new Array(points.length);
  for(const point of points){const i=Number(point.getAttribute('idx')),value=one(point,C,'v').textContent;
   check(Number.isSafeInteger(i)&&i>=0&&i<points.length&&values[i]===undefined,'차트 데이터 인덱스가 잘못되었습니다.');
   if(numeric)check(Number(value)!==0||!/[1-9]/.test(value.split(/[eE]/)[0]),'너무 작은 차트 값은 워크북에서 0이 되므로 보존할 수 없습니다.');
   values[i]=value;
  }
  check(values.length>0&&!values.includes(undefined),'차트 데이터가 비어 있거나 중복됩니다.');
  const col=columnName(datasets.length+1);datasets.push({col,numeric,values});
  const ref=create(numeric?'numRef':'strRef'),formula=create('f'),cache=create(numeric?'numCache':'strCache');
  formula.appendChild(doc.createTextNode(`ChartData!$${col}$1:$${col}$${values.length}`));ref.appendChild(formula);
  for(const child of [...literal.childNodes])cache.appendChild(child.cloneNode(true));
  if(!children(cache,C,'ptCount').length){const count=create('ptCount');count.setAttribute('val',String(values.length));const first=children(cache,C,'pt')[0]??null;cache.insertBefore(count,first);}
  ref.appendChild(cache);literal.parentNode.replaceChild(ref,literal);
 }
 for(const series of all(root,C,'ser'))for(const tx of children(series,C,'tx')){
  const direct=children(tx,C,'v');if(!direct.length)continue;
  check(direct.length===1&&elements(tx).length===1,'차트 계열 이름이 중복됩니다.');
  const col=columnName(datasets.length+1);datasets.push({col,numeric:false,values:[direct[0].textContent]});
  const ref=create('strRef'),formula=create('f'),cache=create('strCache'),count=create('ptCount'),point=create('pt');
  formula.appendChild(doc.createTextNode(`ChartData!$${col}$1`));count.setAttribute('val','1');point.setAttribute('idx','0');point.appendChild(direct[0].cloneNode(true));cache.appendChild(count);cache.appendChild(point);ref.appendChild(formula);ref.appendChild(cache);tx.replaceChild(ref,direct[0]);
 }
 check(datasets.length>0&&datasets.length<=16384,'워크북으로 만들 차트 데이터가 없거나 너무 많습니다.');
 const ext=create('externalData');ext.setAttributeNS(R,'r:id','rId1');const update=create('autoUpdate');update.setAttribute('val','0');ext.appendChild(update);
 const next=elements(root).find(n=>n.namespaceURI===C&&['printSettings','userShapes','extLst'].includes(n.localName))??null;root.insertBefore(ext,next);
 const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main',rows=[];
 const length=Math.max(...datasets.map(item=>item.values.length));
 for(let row=1;row<=length;row++){
  const cells=[];for(const item of datasets)if(row<=item.values.length){const ref=`${item.col}${row}`,value=escapeText(item.values[row-1]);cells.push(item.numeric?`<c r="${ref}"><v>${value}</v></c>`:`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${value}</t></is></c>`);}
  rows.push(`<row r="${row}">${cells.join('')}</row>`);
 }
 const parts={
  '[Content_Types].xml':strToU8(`<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`),
  '_rels/.rels':strToU8(`<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
  'xl/workbook.xml':strToU8(`<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="ChartData" sheetId="1" r:id="rId1"/></sheets></workbook>`),
  'xl/_rels/workbook.xml.rels':strToU8(`<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
  'xl/worksheets/sheet1.xml':strToU8(`<worksheet xmlns="${S}"><sheetData>${rows.join('')}</sheetData></worksheet>`)
 };
 return zipSync(parts,{level:6});
}

// Call only after the source PPTX package has passed the ordinary import checks.
export function capturePreservedChart(parts,chartPath,previewPngBytes,{budget,contentTypeFor,workbooks=new Map()}={}){
 check(parts&&typeof chartPath==='string'&&budget?.charge&&typeof contentTypeFor==='function','차트 원본 검증 정보가 없습니다.');
 check(parts[chartPath] instanceof Uint8Array,'원본 차트가 없습니다.');
 const inspected=inspectChart(parts[chartPath],{requireWorkbook:false});
 const result=readChartPackage(parts,chartPath,{budget,contentTypeFor,workbooks,allowImageFallback:true});ensureResult(result,{requireWorkbook:false});
 let chart=parts[chartPath],workbook,generatedWorkbook=false,risk=chartPrecisionRisk(inspected.root);
 if(inspected.id){check(result.verifiedWorkbookPath,'차트 내부 데이터가 검증되지 않았습니다.');workbook=parts[result.verifiedWorkbookPath];const verified=workbooks.get(result.verifiedWorkbookPath);check(typeof verified?.numericPrecisionRisk==='boolean','차트 숫자의 정밀도를 확인할 수 없습니다.');risk||=verified.numericPrecisionRisk;}
 else{
  check(!result.verifiedWorkbookPath&&!result.referencedWorkbookPath,'차트 데이터 연결이 일치하지 않습니다.');
  workbook=workbookFromLiterals(inspected.doc);chart=strToU8(new XMLSerializer().serializeToString(inspected.doc));generatedWorkbook=true;
 }
 check(workbook instanceof Uint8Array&&workbook.length>0&&workbook.length<=workbookLimit,'차트 워크북 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');
 check(previewPngBytes instanceof Uint8Array,'차트 미리보기 그림이 없습니다.');validatePngStructure(previewPngBytes);
 const payload={version:1,chartXml:Buffer.from(chart).toString('base64'),workbook:Buffer.from(workbook).toString('base64'),previewSha256:hash(previewPngBytes),...(generatedWorkbook?{generatedWorkbook:true}:{}),precisionRisk:risk};
 if(generatedWorkbook)validatePreservedChart(payload,{budget});
 return payload;
}

// HTML is untrusted. Rebuild only a canonical internal relationship and validate
// the chart, all references/caches, and every part of the nested workbook.
export function validatePreservedChart(payload,{budget=createPackageBudget()}={}){
 const keys=payload&&typeof payload==='object'&&!Array.isArray(payload)?Object.keys(payload):[];
 check(payload?.version===1&&keys.every(key=>['version','chartXml','workbook','previewSha256','generatedWorkbook','precisionRisk'].includes(key))&&['chartXml','workbook','previewSha256'].every(key=>Object.hasOwn(payload,key))&&(!Object.hasOwn(payload,'generatedWorkbook')||payload.generatedWorkbook===true)&&(!Object.hasOwn(payload,'precisionRisk')||typeof payload.precisionRisk==='boolean'),'차트 보존 정보 형식이 잘못되었습니다.');
 check(typeof payload.previewSha256==='string'&&/^[0-9a-f]{64}$/.test(payload.previewSha256),'차트 미리보기 확인값이 잘못되었습니다.');
 check(budget?.charge,'차트 검사 예산이 없습니다.');
 const chartBytes=decodeBase64(payload.chartXml,chartLimit),workbookBytes=decodeBase64(payload.workbook,workbookLimit),inspected=inspectChart(chartBytes),id=inspected.id;
 budget.charge({bytes:chartBytes.length,entries:1});
 const {parts,chartPath,workbookPath}=preservedParts(chartBytes,workbookBytes,id);
 const workbooks=new Map(),result=readChartPackage(parts,chartPath,{budget,workbooks,allowImageFallback:true,contentTypeFor:p=>p===chartPath?CHART:p===workbookPath?XLSX:null});
 ensureResult(result);check(result.verifiedWorkbookPath===workbookPath,'차트 내부 데이터 경로가 다릅니다.');
 const verified=workbooks.get(workbookPath);check(typeof verified?.numericPrecisionRisk==='boolean','차트 숫자의 정밀도를 확인할 수 없습니다.');
 const precisionRisk=chartPrecisionRisk(inspected.root)||verified.numericPrecisionRisk;
 if(Object.hasOwn(payload,'precisionRisk'))check(payload.precisionRisk===precisionRisk,'차트 숫자 정밀도 경고가 실제 데이터와 다릅니다.');
 return {chartBytes,workbookBytes,relationshipId:id,previewSha256:payload.previewSha256,precisionRisk};
}

function relationshipMap(doc){
 const root=doc.documentElement;check(root?.namespaceURI===REL&&root.localName==='Relationships','PPT 관계 형식이 잘못되었습니다.');
 const map=new Map();for(const item of elements(root)){
  check(item.namespaceURI===REL&&item.localName==='Relationship','PPT 관계 항목이 잘못되었습니다.');
  const id=item.getAttribute('Id');check(id&&!map.has(id),'PPT 관계 ID가 중복됩니다.');map.set(id,item);
 }
 return map;
}
function pictureGeometry(doc,id,rels,parts){
 const matches=all(doc,P,'cNvPr').filter(n=>n.getAttribute('id')===String(id));
 check(matches.length===1&&matches[0].parentNode?.localName==='nvPicPr'&&matches[0].parentNode.parentNode?.namespaceURI===P&&matches[0].parentNode.parentNode.localName==='pic','차트 미리보기 그림의 ID가 없거나 중복됩니다.');
 const nv=matches[0],pic=nv.parentNode.parentNode;
 check(!elements(nv).length,'차트 미리보기의 연결은 지원하지 않습니다.');
 const fill=one(pic,P,'blipFill'),blip=one(fill,A,'blip'),stretch=one(fill,A,'stretch');
 check(elements(pic).length===3&&children(pic,P,'nvPicPr').length===1&&children(pic,P,'spPr').length===1,'차트 미리보기의 추가 서식은 보존할 수 없습니다.');
 check(elements(fill).length===2&&elements(blip).length===0&&elements(stretch).length===1&&children(stretch,A,'fillRect').length===1,'차트 미리보기에 자르기 또는 효과가 있어 원본 차트로 바꿀 수 없습니다.');
 check(!blip.hasAttributeNS(R,'link'),'차트 미리보기의 외부 연결은 지원하지 않습니다.');
 const link=rels.get(blip.getAttributeNS(R,'embed'));
 check(link&&link.getAttribute('Type')===R+'/image'&&!link.hasAttribute('TargetMode'),'차트 미리보기의 그림 관계가 잘못되었습니다.');
 const target=link.getAttribute('Target');check(target&&!/[:\\%?#]/.test(target),'차트 미리보기 경로가 잘못되었습니다.');
 const imagePath=path.posix.normalize(path.posix.join('ppt/slides',target));
 check(/^ppt\/media\/[^/]+\.png$/i.test(imagePath)&&parts[imagePath] instanceof Uint8Array,'차트 미리보기 그림이 없습니다.');
 const pr=one(pic,P,'spPr'),xfrm=one(pr,A,'xfrm'),geometry=one(pr,A,'prstGeom');
 check(elements(pr).length===2&&geometry.getAttribute('prst')==='rect'&&elements(geometry).length===1&&children(geometry,A,'avLst').length===1&&!elements(children(geometry,A,'avLst')[0]).length,'차트 미리보기 도형이 변형되어 원본 차트로 바꿀 수 없습니다.');
 check(['rot','flipH','flipV'].every(k=>!xfrm.hasAttribute(k)||['0','false'].includes(xfrm.getAttribute(k))),'차트 미리보기가 회전하거나 뒤집혀 원본 차트로 바꿀 수 없습니다.');
 const off=one(xfrm,A,'off'),ext=one(xfrm,A,'ext');check(elements(xfrm).length===2,'차트 미리보기의 위치가 잘못되었습니다.');
 for(const [node,keys] of [[off,['x','y']],[ext,['cx','cy']]])for(const key of keys){const val=node.getAttribute(key);check(/^-?\d+$/.test(val)&&Number.isSafeInteger(Number(val))&&(keys[0]==='x'||Number(val)>0),'차트 미리보기 크기 또는 위치가 잘못되었습니다.');}
 return {pic,nv,off,ext,image:parts[imagePath]};
}

// Replace only verified unmodified previews. Every part and relationship name
// below is generated locally; no paths from the HTML payload are used.
export function applyPreservedCharts(bytes,transfers){
 check(Array.isArray(transfers)&&transfers.length<=maxCharts,'보존할 차트 개수 제한을 초과했습니다.','LIMIT_EXCEEDED');
 if(!transfers.length)return bytes;
 let total=0;for(const transfer of transfers){
  check(transfer?.payload&&typeof transfer.payload.chartXml==='string'&&typeof transfer.payload.workbook==='string','차트 보존 정보가 없습니다.');
  total+=transfer.payload.chartXml.length+transfer.payload.workbook.length;
 }
 check(total<=Math.ceil(totalLimit/3)*4+8*transfers.length,'보존할 차트 전체 크기 제한을 초과했습니다.','LIMIT_EXCEEDED');
 const budget=createPackageBudget(),parts=unzipBudgeted(bytes,{budget}),ser=new XMLSerializer(),used=new Set(),docs=new Map();
 const packageNames=new Set(Object.keys(parts).map(name=>name.toLowerCase()));
 const types=parseXml(parts['[Content_Types].xml']),typesRoot=types.documentElement;
 check(typesRoot?.namespaceURI===CT&&typesRoot.localName==='Types','PPT 콘텐츠 형식이 잘못되었습니다.');
 const typeNames=new Set();for(const item of elements(typesRoot)){const key=(item.getAttribute('PartName')||'.'+item.getAttribute('Extension')).toLowerCase();check(!typeNames.has(key),'PPT 콘텐츠 형식이 중복됩니다.');typeNames.add(key);}
 for(const transfer of transfers){
  const {slideNumber,objectId,payload}=transfer;
  check(Number.isSafeInteger(slideNumber)&&slideNumber>0&&Number.isSafeInteger(objectId)&&objectId>0,'차트 미리보기 식별자가 잘못되었습니다.');
  const key=`${slideNumber}:${objectId}`;check(!used.has(key),'같은 차트 미리보기를 중복하여 지정했습니다.');used.add(key);
  const value=validatePreservedChart(payload,{budget});
  if(!docs.has(slideNumber)){
   const slidePath=`ppt/slides/slide${slideNumber}.xml`,relsPath=`ppt/slides/_rels/slide${slideNumber}.xml.rels`;
   const slide=parseXml(parts[slidePath]),relations=parseXml(parts[relsPath]);docs.set(slideNumber,{slidePath,relsPath,slide,relations,relMap:relationshipMap(relations)});
  }
  const item=docs.get(slideNumber),found=pictureGeometry(item.slide,objectId,item.relMap,parts);
  check(hash(found.image)===value.previewSha256,'차트 미리보기 그림이 변경되어 원본 차트로 바꿀 수 없습니다.');
  let n=1,chartPath,workbookPath,chartRelPath;
  do{chartPath=`ppt/charts/chart${n}.xml`;chartRelPath=`ppt/charts/_rels/chart${n}.xml.rels`;workbookPath=`ppt/embeddings/preserved-chart-${n}.xlsx`;n++;}while(packageNames.has(chartPath.toLowerCase())||packageNames.has(chartRelPath.toLowerCase())||packageNames.has(workbookPath.toLowerCase())||typeNames.has('/'+chartPath.toLowerCase())||typeNames.has('/'+workbookPath.toLowerCase()));
  let j=1,rid;do{rid=`rIdPreservedChart${j++}`;}while(item.relMap.has(rid));
  const doc=item.slide,el=(ns,name)=>doc.createElementNS(ns,name),frame=el(P,'p:graphicFrame'),nvPr=el(P,'p:nvGraphicFramePr');
  nvPr.appendChild(found.nv.cloneNode(true));nvPr.appendChild(el(P,'p:cNvGraphicFramePr'));nvPr.appendChild(el(P,'p:nvPr'));frame.appendChild(nvPr);
  const xfrm=el(P,'p:xfrm');xfrm.appendChild(found.off.cloneNode(true));xfrm.appendChild(found.ext.cloneNode(true));frame.appendChild(xfrm);
  const graphic=el(A,'a:graphic'),data=el(A,'a:graphicData'),chart=el(C,'c:chart');data.setAttribute('uri',C);chart.setAttributeNS(R,'r:id',rid);data.appendChild(chart);graphic.appendChild(data);frame.appendChild(graphic);
  found.pic.parentNode.replaceChild(frame,found.pic);
  const relation=item.relations.createElementNS(REL,'Relationship');relation.setAttribute('Id',rid);relation.setAttribute('Type',R+'/chart');relation.setAttribute('Target',`../charts/chart${n-1}.xml`);item.relations.documentElement.appendChild(relation);item.relMap.set(rid,relation);
  parts[chartPath]=value.chartBytes;parts[workbookPath]=value.workbookBytes;
  parts[chartRelPath]=strToU8(`<Relationships xmlns="${REL}"><Relationship Id="${value.relationshipId}" Type="${R}/package" Target="../embeddings/preserved-chart-${n-1}.xlsx"/></Relationships>`);
  for(const name of [chartPath,chartRelPath,workbookPath])packageNames.add(name.toLowerCase());
  for(const [name,type] of [[chartPath,CHART],[workbookPath,XLSX]]){const override=types.createElementNS(CT,'Override');override.setAttribute('PartName','/'+name);override.setAttribute('ContentType',type);typesRoot.appendChild(override);typeNames.add(('/'+name).toLowerCase());}
 }
 for(const item of docs.values()){parts[item.slidePath]=strToU8(ser.serializeToString(item.slide));parts[item.relsPath]=strToU8(ser.serializeToString(item.relations));}
 parts['[Content_Types].xml']=strToU8(ser.serializeToString(types));return zipSync(parts,{level:6});
}
