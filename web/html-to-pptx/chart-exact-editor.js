// Mount outside the slide canvas. Values stay as strings throughout the UI.
// The host loads the selected chart and commits through the verified server API.
export function mountChartExactEditor(container,{load,commit,draft,onDirtyChange}={}){
 if(!container?.ownerDocument||typeof load!=='function'||typeof commit!=='function')throw new TypeError('차트 원문 편집기를 열 수 없습니다.');
 const doc=container.ownerDocument,el=(tag,text)=>{const node=doc.createElement(tag);if(text!==undefined)node.textContent=text;return node;};
 const section=el('section');section.className='chart-exact-editor';section.setAttribute('aria-label','차트 숫자 원문 편집');
 const heading=el('h3','차트 숫자 원문'),notice=el('p','엑셀 숫자 셀은 유효 숫자 15자리까지만 보장합니다. 차트의 그래프는 숫자를 근사해 표시하며, Excel에서 숫자 셀을 직접 수정하거나 저장하면 긴 원문이 달라질 수 있습니다.');
 const explanation=el('p','워크북 원문과 차트 원문이 달라도 자동으로 통일하지 않습니다. 새 값을 입력한 셀만 바뀌며, 그 셀을 참조하는 차트 점에도 같은 값이 적용됩니다. 적용할 때 미리보기를 새로 만듭니다.');
 const open=el('button','차트 숫자 원문 열기');open.type='button';
 const status=el('p');status.setAttribute('role','status');status.setAttribute('aria-live','polite');
 const controls=el('div'),tableWrap=el('div'),nav=el('nav'),save=el('button','수정하고 미리보기 새로 만들기');save.type='button';save.disabled=true;controls.hidden=true;tableWrap.hidden=true;nav.hidden=true;save.hidden=true;
 const review=el('button','현재 원문 기준으로 입력 검토');review.type='button';review.hidden=true;
 const searchLabel=el('label','시트 또는 셀 검색 '),search=el('input');search.type='search';searchLabel.append(search);
 const diffLabel=el('label'),diff=el('input');diff.type='checkbox';diffLabel.append(diff,doc.createTextNode(' 원문이 다른 항목만 보기'));controls.append(searchLabel,diffLabel);
 const previous=el('button','이전'),next=el('button','다음'),pageInfo=el('span');previous.type=next.type='button';nav.setAttribute('aria-label','숫자 원문 페이지');nav.append(previous,pageInfo,next);
 section.append(heading,notice,explanation,open,status,controls,tableWrap,nav,review,save);container.replaceChildren(section);
 const pending=new Map(),pageSize=30;let view=null,page=0,busy=false,needsRefresh=false,conflictPending=false;
 const id=row=>JSON.stringify([row.sheet,row.cell]);
 const locked=()=>Number(view?.linkedChartCopies??0)>0;
 function setBusy(value){busy=value;open.disabled=value;search.disabled=value;diff.disabled=value;previous.disabled=value||page<=0;next.disabled=value||page>=Math.max(1,Math.ceil(filtered().length/pageSize))-1;save.disabled=value||locked()||needsRefresh||pending.size===0;for(const control of tableWrap.querySelectorAll('input,button'))control.disabled=value||locked()||needsRefresh;}
 function filtered(){const query=search.value.trim().toLocaleLowerCase();return (view?.rows??[]).filter(row=>(!diff.checked||row.differs)&&(!query||`${row.sheet} ${row.cell}`.toLocaleLowerCase().includes(query)));}
 function render(){
  const items=filtered(),pages=Math.max(1,Math.ceil(items.length/pageSize));page=Math.min(page,pages-1);
  const table=el('table'),caption=el('caption',`차트 숫자 ${items.length}개`),thead=el('thead'),header=el('tr');
  for(const title of ['위치','워크북 원문','차트 원문','새 값']){const th=el('th',title);th.scope='col';header.append(th);}thead.append(header);table.append(caption,thead);
  const body=el('tbody');for(const row of items.slice(page*pageSize,(page+1)*pageSize)){
   const tr=el('tr');if(row.differs)tr.className='chart-exact-difference';
   const where=el('th',`${row.sheet} ${row.cell}`);where.scope='row';tr.append(where);
   const workbook=el('td'),workbookText=el('code',row.workbookValue),chooseWorkbook=el('button','워크북 원문 선택');chooseWorkbook.type='button';workbook.append(workbookText,chooseWorkbook);tr.append(workbook);
   const cached=el('td'),cacheButtons=[];for(const item of row.chartValues){
    const entry=el('div'),label=el('span',`계열 ${item.series}, 점 ${item.point} (${item.field}): `),value=el('code',item.value),choose=el('button','차트 원문 선택');choose.type='button';entry.append(label,value,choose);cached.append(entry);cacheButtons.push([choose,item.value]);
   }tr.append(cached);
   const editable=el('td'),input=el('input');input.type='text';input.inputMode='decimal';input.autocomplete='off';input.spellcheck=false;input.placeholder='변경하지 않음';input.setAttribute('aria-label',`${row.sheet} ${row.cell} 새 값`);input.value=pending.get(id(row))?.value??'';editable.append(input);tr.append(editable);body.append(tr);
   const change=value=>{input.value=value;if(value==='')pending.delete(id(row));else pending.set(id(row),{sheet:row.sheet,cell:row.cell,value});save.disabled=busy||locked()||needsRefresh||pending.size===0;onDirtyChange?.(pending.size);};
   input.addEventListener('input',()=>change(input.value));chooseWorkbook.addEventListener('click',()=>change(row.workbookValue));for(const [button,value] of cacheButtons)button.addEventListener('click',()=>change(value));
  }
  table.append(body);tableWrap.replaceChildren(table);pageInfo.textContent=` ${page+1} / ${pages} `;previous.disabled=busy||page===0;next.disabled=busy||page>=pages-1;save.disabled=busy||locked()||needsRefresh||pending.size===0;for(const control of tableWrap.querySelectorAll('input,button'))control.disabled=busy||locked()||needsRefresh;onDirtyChange?.(pending.size);
 }
 function validView(value){return value&&typeof value.fingerprint==='string'&&/^[a-f\d]{64}$/.test(value.fingerprint)&&Array.isArray(value.rows)&&value.rows.length<=10000&&value.rows.every(row=>typeof row.sheet==='string'&&typeof row.cell==='string'&&typeof row.workbookValue==='string'&&Array.isArray(row.chartValues)&&row.chartValues.every(item=>typeof item.value==='string'));}
 async function refresh(){
  const previous=view?.fingerprint,retain=pending.size>0,result=await load();if(!validView(result))throw new Error('차트 원문을 확인할 수 없습니다.');view=result;
  const changed=retain&&(conflictPending||previous!==result.fingerprint);
  if(!retain)pending.clear();needsRefresh=changed;conflictPending=changed;review.hidden=!changed;page=0;controls.hidden=tableWrap.hidden=nav.hidden=save.hidden=false;render();
  return changed?'conflict':retain?'retained':'loaded';
 }
 open.addEventListener('click',async()=>{if(busy)return;setBusy(true);status.textContent='차트 원문을 확인하고 있습니다.';try{const state=await refresh();status.textContent=locked()?'같은 통합 문서 데이터가 다른 차트에도 있어 원문을 확인만 할 수 있습니다.':state==='conflict'?'차트 원문이 바뀌었습니다. 입력값은 보존했습니다. 현재 원문을 확인한 뒤 입력을 검토해 주세요.':state==='retained'?'차트 원문이 바뀌지 않아 이전 입력을 유지했습니다.':'수정할 셀에만 새 값을 입력하세요.';}catch(error){status.textContent=error.message||'차트 원문을 불러오지 못했습니다.';}finally{setBusy(false);render();}});
 review.addEventListener('click',()=>{if(busy||locked())return;needsRefresh=false;conflictPending=false;review.hidden=true;status.textContent='현재 원문과 입력값을 비교한 뒤 수정 내용을 적용해 주세요.';render();});
 search.addEventListener('input',()=>{page=0;render();});diff.addEventListener('change',()=>{page=0;render();});previous.addEventListener('click',()=>{if(page>0){page--;render();}});next.addEventListener('click',()=>{page++;render();});
 save.addEventListener('click',async()=>{if(busy||!view||locked()||needsRefresh||!pending.size)return;setBusy(true);status.textContent='수정한 차트의 미리보기를 만들고 있습니다.';
  try{
   await commit({expectedFingerprint:view.fingerprint,edits:[...pending.values()]});pending.clear();onDirtyChange?.(0);needsRefresh=true;conflictPending=false;
   try{await refresh();status.textContent='수정한 숫자와 새 미리보기를 반영했습니다.';}
   catch{status.textContent='수정은 반영됐지만 목록을 다시 불러오지 못했습니다. 차트 숫자 원문을 다시 열어 확인해 주세요.';}
  }catch(error){needsRefresh=true;conflictPending=false;review.hidden=true;status.textContent=`${error.message||'수정 결과를 확인하지 못했습니다.'} 차트 숫자 원문을 다시 열어 확인해 주세요.`;}
  finally{setBusy(false);render();}
 });
 if(draft&&validView(draft.view)&&Array.isArray(draft.pending)){
  view=draft.view;needsRefresh=draft.needsRefresh===true;conflictPending=draft.conflictPending===true;review.hidden=!conflictPending;page=Number.isSafeInteger(draft.page)&&draft.page>=0?draft.page:0;
  for(const item of draft.pending)if(item&&typeof item.sheet==='string'&&typeof item.cell==='string'&&typeof item.value==='string')pending.set(id(item),item);
  search.value=typeof draft.query==='string'?draft.query:'';diff.checked=draft.diff===true;controls.hidden=tableWrap.hidden=nav.hidden=save.hidden=false;
  status.textContent=needsRefresh?'차트 숫자 원문을 다시 열어 현재 상태를 확인해 주세요.':'적용하지 않은 입력을 복원했습니다.';render();
 }
 return {snapshot(){return view?{view,pending:[...pending.values()],page,query:search.value,diff:diff.checked,needsRefresh,conflictPending}:null;},destroy(){container.replaceChildren();}};
}
