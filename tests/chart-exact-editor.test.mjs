import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import {chromium} from 'playwright-core';

test('the exact-value editor shows both sources and submits the typed string unchanged',async()=>{
 const browser=await chromium.launch({channel:'msedge',headless:true});
 try{
  const page=await browser.newPage();await page.setContent('<main id="root"></main>');
  const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
  await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
  await page.evaluate(()=>{
   window.sent=null;
   window.mountExact(document.querySelector('#root'),{
    load:async()=>({fingerprint:'a'.repeat(64),rows:[{sheet:'Sheet1',cell:'B2',workbookValue:'1.2345678901234567',chartValues:[{series:1,field:'val',point:1,value:'1.234567890123456789'}],differs:true}]}),
    commit:async change=>{window.sent=change;return {ok:true};}
   });
  });
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  assert.equal(await page.getByText('1.2345678901234567',{exact:true}).count(),1);
  assert.equal(await page.getByText('1.234567890123456789',{exact:true}).count(),1);
  await page.getByLabel('Sheet1 B2 새 값').fill('2.9876543210987654321');
  await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
  const sent=await page.evaluate(()=>window.sent);
  assert.equal(sent.expectedFingerprint,'a'.repeat(64));assert.deepEqual(sent.edits,[{sheet:'Sheet1',cell:'B2',value:'2.9876543210987654321'}]);
  assert.match(await page.locator('#root').innerText(),/15자리/);
 }finally{await browser.close();}
});

test('values with markup are rendered as text and unchanged rows are not submitted',async()=>{
 const browser=await chromium.launch({channel:'msedge',headless:true});
 try{
  const page=await browser.newPage();await page.setContent('<main id="root"></main>');
  const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
  await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
  await page.evaluate(()=>window.mountExact(document.querySelector('#root'),{load:async()=>({fingerprint:'b'.repeat(64),rows:[{sheet:'<img src=x>',cell:'A1',workbookValue:'5',chartValues:[{series:1,field:'val',point:1,value:'5'}],differs:false}]}),commit:async()=>({ok:true})}));
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  assert.equal(await page.locator('#root img').count(),0);assert.equal(await page.getByText('<img src=x> A1',{exact:true}).count(),1);
  assert.equal(await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).isDisabled(),true);
 }finally{await browser.close();}
});

test('edits on different pages are retained until the user applies them',async()=>{
 const browser=await chromium.launch({channel:'msedge',headless:true});
 try{
  const page=await browser.newPage();await page.setContent('<main id="root"></main>');
  const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
  await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
  await page.evaluate(()=>{window.sent=null;const rows=Array.from({length:31},(_,i)=>({sheet:'Sheet1',cell:`A${i+1}`,workbookValue:'1',chartValues:[{series:1,field:'val',point:i+1,value:'1'}],differs:false}));window.mountExact(document.querySelector('#root'),{load:async()=>({fingerprint:'c'.repeat(64),rows}),commit:async value=>{window.sent=value;}});});
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();await page.getByLabel('Sheet1 A1 새 값').fill('1.234567890123456789');
  await page.getByRole('button',{name:'다음'}).click();await page.getByLabel('Sheet1 A31 새 값').fill('9.876543210987654321');
  await page.getByRole('button',{name:'이전'}).click();assert.equal(await page.getByLabel('Sheet1 A1 새 값').inputValue(),'1.234567890123456789');
  await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();const edits=await page.evaluate(()=>window.sent.edits);
  assert.deepEqual(edits.map(item=>item.value),['1.234567890123456789','9.876543210987654321']);
 }finally{await browser.close();}
});

test('duplicated chart workbooks remain viewable but cannot be changed independently',async()=>{
 const browser=await chromium.launch({channel:'msedge',headless:true});
 try{
  const page=await browser.newPage();await page.setContent('<main id="root"></main>');
  const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
  await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
  await page.evaluate(()=>window.mountExact(document.querySelector('#root'),{load:async()=>({fingerprint:'d'.repeat(64),linkedChartCopies:1,rows:[{sheet:'Sheet1',cell:'A1',workbookValue:'5',chartValues:[{series:1,field:'val',point:1,value:'5'}],differs:false}]}),commit:async()=>{throw new Error('must not run');}}));
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();assert.equal(await page.getByLabel('Sheet1 A1 새 값').isDisabled(),true);
  assert.equal(await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).isDisabled(),true);assert.match(await page.locator('#root').innerText(),/다른 차트/);
 }finally{await browser.close();}
});
