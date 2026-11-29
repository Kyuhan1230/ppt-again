import {createHash} from 'node:crypto';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {strToU8,zipSync} from 'fflate';
import {createPackageBudget,unzipBudgeted} from './package-budget.mjs';
import {readChartWorkbook} from './chart-workbook.mjs';
import {validatePreservedChart} from './preserved-chart.mjs';
import {validatePngStructure} from './png-duotone.mjs';

const C='http://schemas.openxmlformats.org/drawingml/2006/chart';
const S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const drafts=new WeakMap();
const elements=node=>[...(node?.childNodes??[])].filter(item=>item.nodeType===1);
const children=(node,ns,name)=>elements(node).filter(item=>item.namespaceURI===ns&&item.localName===name);
const all=(node,ns,name)=>[...node.getElementsByTagNameNS(ns,name)];
const fail=(message,code='INPUT_INVALID')=>{throw Object.assign(new Error(message),{code});};
const check=(condition,message,code)=>{if(!condition)fail(message,code);};
const one=(node,ns,name)=>{const matches=children(node,ns,name);check(matches.length===1,`차트 ${name} 항목이 없거나 중복됩니다.`);return matches[0];};
const key=(sheet,cell)=>JSON.stringify([sheet,cell]);
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
function parseXml(bytes){
 check(bytes instanceof Uint8Array&&bytes.length>0,'필수 차트 데이터가 없습니다.');
 let value;try{value=new TextDecoder('utf-8',{fatal:true}).decode(bytes);}catch{fail('차트 데이터 인코딩이 잘못되었습니다.');}
 check(!/<!DOCTYPE|<!ENTITY/i.test(value),'차트 DTD와 엔터티는 지원하지 않습니다.');
 try{return new DOMParser({onError:()=>fail('차트 XML이 잘못되었습니다.')}).parseFromString(value,'application/xml');}catch{fail('차트 XML이 잘못되었습니다.');}
}
const colNumber=value=>[...value].reduce((sum,letter)=>sum*26+letter.charCodeAt(0)-64,0);
function colName(value){let out='';for(let n=value;n;n=Math.floor((n-1)/26))out=String.fromCharCode(65+(n-1)%26)+out;return out;}
function parseRange(formula){
 const match=/^(?:'((?:[^']|'')+)'|([^'!:]+))!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?$/.exec(formula);
 check(!!match,'차트 참조는 내부 단일 시트 A1 범위여야 합니다.');
 const sheet=match[1]?.replaceAll("''","'")??match[2],x1=colNumber(match[3]),y1=Number(match[4]),x2=colNumber(match[5]??match[3]),y2=Number(match[6]??match[4]);
 check(x2>=x1&&y2>=y1&&x2<=16384&&y2<=1048576&&(x1===x2||y1===y2)&&(x2-x1+1)*(y2-y1+1)<=1000,'차트 셀 범위가 올바르지 않습니다.');
 return {sheet,x1,y1,x2,y2,count:(x2-x1+1)*(y2-y1+1)};
}
// Compare the exact decimal value without first converting it to binary64.
// Very large exponents are conservatively treated as different.
function decimalKey(raw){
 const match=/^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/.exec(raw.trim());if(!match)return null;
 const fraction=match[3]??'';let digits=(match[2]+fraction).replace(/^0+/,'');if(!digits)return '0';
 const zeros=/0+$/.exec(digits)?.[0].length??0;if(zeros)digits=digits.slice(0,-zeros);
 const exponent=Number(match[4]??0)-fraction.length+zeros;if(!Number.isSafeInteger(exponent))return null;
 return `${match[1]==='-'?'-':''}${digits}e${exponent}`;
}
function fingerprint(validated){
 const digest=createHash('sha256');for(const bytes of [validated.chartBytes,validated.workbookBytes,Buffer.from(validated.previewSha256)]){const length=Buffer.alloc(8);length.writeBigUInt64BE(BigInt(bytes.length));digest.update(length);digest.update(bytes);}return digest.digest('hex');
}
function scan(payload){
 const budget=createPackageBudget(),validated=validatePreservedChart(payload,{budget}),workbook=readChartWorkbook(validated.workbookBytes,{budget});
 check(!workbook.diagnostics.some(item=>item.severity==='error'),'차트 통합 문서를 검증할 수 없습니다.');
 const parts=unzipBudgeted(validated.workbookBytes,{budget}),sheets=new Map();
 for(const info of workbook.sheets){
  const doc=parseXml(parts[info.path]),numericCells=new Map();
  for(const cell of all(doc,S,'c')){
   const address=cell.getAttribute('r'),kind=cell.hasAttribute('t')?cell.getAttribute('t'):'n';
   if(kind==='n')numericCells.set(address,one(cell,S,'v'));
  }
  sheets.set(info.name,{path:info.path,doc,numericCells});
 }
 const chart=parseXml(validated.chartBytes),series=all(chart,C,'ser'),rows=new Map();let points=0;
 for(const ref of all(chart,C,'numRef')){
  const parent=ref.parentNode;check(parent?.namespaceURI===C&&['cat','val','xVal','yVal','bubbleSize'].includes(parent.localName),'편집할 수 없는 차트 숫자 참조입니다.');
  let ancestor=parent;while(ancestor&&!(ancestor.namespaceURI===C&&ancestor.localName==='ser'))ancestor=ancestor.parentNode;
  const seriesIndex=series.indexOf(ancestor);check(seriesIndex>=0,'차트 계열을 확인할 수 없습니다.');
  const range=parseRange(one(ref,C,'f').textContent),sheet=sheets.get(range.sheet);check(!!sheet,'차트가 참조하는 시트가 없습니다.');
  const cache=one(ref,C,'numCache'),items=children(cache,C,'pt');check(items.length===range.count,'차트 값 개수가 맞지 않습니다.');
  for(const point of items){
   check(++points<=10000,'차트 값 개수 제한을 초과했습니다.','LIMIT_EXCEEDED');
   const idx=Number(point.getAttribute('idx'));check(Number.isSafeInteger(idx)&&idx>=0&&idx<range.count,'차트 점 인덱스가 잘못되었습니다.');
   const address=colName(range.x1+(range.x1===range.x2?0:idx))+String(range.y1+(range.y1===range.y2?0:idx)),cell=sheet.numericCells.get(address);
   check(!!cell,'차트의 숫자 셀을 확인할 수 없습니다.');const value=one(point,C,'v'),id=key(range.sheet,address);
   let row=rows.get(id);if(!row){row={sheet:range.sheet,cell:address,workbookValue:cell.textContent,chartValues:[],cellNode:cell,sheetInfo:sheet};rows.set(id,row);}
   row.chartValues.push({series:seriesIndex+1,field:parent.localName,point:idx+1,value:value.textContent,valueNode:value});
  }
 }
 check(rows.size>0,'편집 가능한 차트 숫자가 없습니다.');
 return {payload,validated,parts,chart,rows,fingerprint:fingerprint(validated)};
}
function publicRows(rows){return [...rows.values()].map(row=>{
 const canonical=decimalKey(row.workbookValue),values=row.chartValues.map(({series,field,point,value})=>({series,field,point,value}));
 return {sheet:row.sheet,cell:row.cell,workbookValue:row.workbookValue,chartValues:values,differs:!canonical||values.some(item=>decimalKey(item.value)!==canonical)};
});}

// Values are strings: neither the source workbook nor its chart caches is
// selected as authoritative when their exact decimal values differ.
export function inspectExactChartValues(payload){
 const data=scan(payload),rows=publicRows(data.rows);
 return {fingerprint:data.fingerprint,precisionRisk:data.validated.precisionRisk,rows,differingCells:rows.filter(row=>row.differs).length};
}

function validateNewNumber(value){
 check(typeof value==='string'&&value.length>0&&value.length<=1024&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value),'새 값은 공백 없는 십진수 문자열이어야 합니다.');
 const number=Number(value),mantissa=value.split(/[eE]/)[0];
 check(Number.isFinite(number)&&(number!==0||!/[1-9]/.test(mantissa)),'차트가 표현할 수 없는 숫자 범위입니다.');
}

// Each explicit cell edit updates that numeric workbook cell and every cache
// point referring to it. All other cells and cached decimal strings stay intact.
export function prepareExactChartEdits(payload,{expectedFingerprint,edits}={}){
 const data=scan(payload);check(typeof expectedFingerprint==='string'&&expectedFingerprint===data.fingerprint,'차트가 편집을 시작한 뒤 변경되었습니다. 다시 확인해 주세요.','CHART_EDIT_CONFLICT');
 check(Array.isArray(edits)&&edits.length<=10000,'차트 편집 목록이 잘못되었습니다.');
 const seen=new Set(),changedSheets=new Set();let changedCells=0,changedPoints=0;
 for(const edit of edits){
  check(edit&&typeof edit==='object'&&!Array.isArray(edit)&&Object.keys(edit).every(k=>['sheet','cell','value'].includes(k))&&typeof edit.sheet==='string'&&typeof edit.cell==='string','차트 편집 항목이 잘못되었습니다.');
  const id=key(edit.sheet,edit.cell);check(!seen.has(id),'같은 차트 셀을 중복 편집할 수 없습니다.');seen.add(id);const row=data.rows.get(id);check(!!row,'이 차트가 참조하지 않는 셀입니다.');validateNewNumber(edit.value);
  if(row.workbookValue===edit.value&&row.chartValues.every(item=>item.value===edit.value))continue;
  row.cellNode.textContent=edit.value;changedSheets.add(row.sheetInfo);
  for(const item of row.chartValues)item.valueNode.textContent=edit.value;
  changedCells++;changedPoints+=row.chartValues.length;
 }
 let previewPayload=payload;
 if(changedCells){
  const serializer=new XMLSerializer();for(const sheet of changedSheets)data.parts[sheet.path]=strToU8(serializer.serializeToString(sheet.doc));
  const candidate={...payload,chartXml:Buffer.from(strToU8(serializer.serializeToString(data.chart))).toString('base64'),workbook:Buffer.from(zipSync(data.parts,{level:6})).toString('base64')};
  delete candidate.precisionRisk;const verified=validatePreservedChart(candidate);candidate.precisionRisk=verified.precisionRisk;previewPayload=candidate;
 }
 // A draft is deliberately not a chart payload. Only the trusted preview
 // callback receives the changed data; callers cannot accidentally save it
 // alongside the old image.
 const draft={requiresPreviewRefresh:changedCells>0,changedCells,changedPoints};
 drafts.set(draft,{payload:structuredClone(previewPayload),requiresPreviewRefresh:changedCells>0});return draft;
}

// The trusted caller must render a preview of this edited chart before it can
// install the updated payload in HTML. A stale thumbnail is never silently used.
export async function finalizeExactChartEdits(draft,{renderPreview}={}){
 const state=drafts.get(draft);check(!!state,'유효하지 않거나 만료된 차트 편집입니다.');check(!state.busy,'같은 차트 편집을 이미 처리 중입니다.','CHART_EDIT_BUSY');state.busy=true;
 try{
  validatePreservedChart(state.payload);
  if(!state.requiresPreviewRefresh){drafts.delete(draft);return {payload:structuredClone(state.payload),previewBytes:null};}
  check(typeof renderPreview==='function','수정한 차트의 새 미리보기가 필요합니다.');
  const previewBytes=await renderPreview(structuredClone(state.payload));check(previewBytes instanceof Uint8Array,'수정한 차트의 새 미리보기가 없습니다.');validatePngStructure(previewBytes);
  const payload={...state.payload,previewSha256:hash(previewBytes)};validatePreservedChart(payload);drafts.delete(draft);
  return {payload,previewBytes:new Uint8Array(previewBytes)};
 }catch(error){state.busy=false;throw error;}
}
