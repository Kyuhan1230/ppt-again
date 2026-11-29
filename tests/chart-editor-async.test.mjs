import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import {chromium} from 'playwright-core';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';

const firstJob={
  id:'11111111-1111-4111-8111-111111111111',fileName:'first.html',
  sourceType:'html',targetType:'pptx',status:'analyzed',slideCount:1,objectCount:1,
  diagnostics:[],exportAvailable:true,partialExportAvailable:false,
  editableCharts:[{index:0,slideNumber:1,number:1}],
  slides:[{id:'slide-1',number:1,previewUrl:null}]
};
const view={fingerprint:'a'.repeat(64),rows:[{
  sheet:'Sheet1',cell:'B2',workbookValue:'1',
  chartValues:[{series:1,field:'val',point:1,value:'1'}],differs:false
}]};

test('ending an old chart edit cannot unlock a newer analysis or disable its cancel button',async()=>{
  const app=await createHtmlServer({port:0,errorLogger:async()=>{},conversionLogger:async()=>{}});
  const browser=await chromium.launch({channel:'msedge',headless:true});
  const page=await browser.newPage();
  let releaseEdit,releaseAnalysis,editStarted,analysisStarted,analysisCount=0;
  const editGate=new Promise(resolve=>{releaseEdit=resolve;});
  const analysisGate=new Promise(resolve=>{releaseAnalysis=resolve;});
  const editRequested=new Promise(resolve=>{editStarted=resolve;});
  const analysisRequested=new Promise(resolve=>{analysisStarted=resolve;});
  try{
    await page.addInitScript(()=>{
      const original=window.fetch;
      window.chartEditSettled=0;
      window.fetch=(...args)=>{
        const pending=original(...args);
        return String(args[0]).endsWith('/api/chart-edit')
          ?pending.finally(()=>{window.chartEditSettled++;}):pending;
      };
    });
    await page.route('**/api/**',async route=>{
      const routePath=new URL(route.request().url()).pathname;
      const json=(data,status=200)=>route.fulfill({status,contentType:'application/json',body:JSON.stringify(data)}).catch(()=>{});
      if(routePath==='/api/session')return json({csrfToken:'test'});
      if(routePath==='/api/analyze'){
        analysisCount++;
        if(analysisCount===2){analysisStarted();await analysisGate;}
        return json(firstJob);
      }
      if(routePath==='/api/chart-inspect')return json(view);
      if(routePath==='/api/chart-edit'){
        editStarted();await editGate;
        return json({error:'이전 작업이 취소되었습니다.'},409);
      }
      if(routePath.startsWith('/api/jobs/')&&route.request().method()==='DELETE')
        return route.fulfill({status:204,body:''}).catch(()=>{});
      return json({error:`Unexpected route ${routePath}`},404);
    });
    await page.goto(app.url);
    await page.locator('#html-file').setInputFiles({name:'first.html',mimeType:'text/html',buffer:Buffer.from('<html>first</html>')});
    await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
    await page.locator('#chart-exact-area > summary').click();
    await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    await page.getByLabel('Sheet1 B2 새 값').fill('2');
    await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
    await editRequested;
    page.once('dialog',dialog=>dialog.accept());
    await page.locator('#html-file').setInputFiles({name:'second.html',mimeType:'text/html',buffer:Buffer.from('<html>second</html>')});
    await analysisRequested;
    releaseEdit();
    await page.waitForFunction(()=>window.chartEditSettled===1);
    await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(resolve)));
    assert.equal(await page.locator('#status-badge').getAttribute('data-state'),'analyzing');
    assert.equal(await page.locator('#analyze-button').isDisabled(),true);
    assert.equal(await page.locator('#cancel-button').isDisabled(),false);
    releaseAnalysis();
    await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
    assert.equal(await page.locator('#chart-exact-select').isDisabled(),false);
  }finally{
    releaseEdit();releaseAnalysis();
    await browser.close();await app.close();
  }
});

test('an applied edit is identified as saved and cannot be reapplied when refresh fails',async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true});
  try{
    const page=await browser.newPage();
    await page.setContent('<main id="root"></main>');
    const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
    await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
    await page.evaluate(initialView=>{
      window.chartLoads=0;window.chartCommits=[];
      window.mountExact(document.querySelector('#root'),{
        load:async()=>{if(++window.chartLoads>1)throw new Error('차트 재조회 실패');return initialView;},
        commit:async value=>{window.chartCommits.push(value);return {changedCells:1};}
      });
    },view);
    await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    await page.getByLabel('Sheet1 B2 새 값').fill('2');
    const save=page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'});
    await save.click();
    await page.waitForFunction(()=>window.chartLoads===2);
    await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(resolve)));
    assert.equal(await page.evaluate(()=>window.chartCommits.length),1);
    const message=await page.locator('[role=status]').innerText();
    assert.match(message,/반영/);
    assert.match(message,/조회|갱신|불러/);
    assert.equal(await save.isDisabled(),true);
  }finally{await browser.close();}
});

test('unapplied chart values survive switching to another chart and back',async()=>{
  const app=await createHtmlServer({port:0,errorLogger:async()=>{},conversionLogger:async()=>{}});
  const browser=await chromium.launch({channel:'msedge',headless:true});
  try{
    const page=await browser.newPage();
    const job={...firstJob,objectCount:2,editableCharts:[
      {index:0,slideNumber:1,number:1},{index:1,slideNumber:1,number:2}
    ]};
    await page.route('**/api/**',async route=>{
      const routePath=new URL(route.request().url()).pathname;
      const json=(data,status=200)=>route.fulfill({status,contentType:'application/json',body:JSON.stringify(data)});
      if(routePath==='/api/session')return json({csrfToken:'test'});
      if(routePath==='/api/analyze')return json(job);
      if(routePath==='/api/chart-inspect'){
        const {chartIndex}=route.request().postDataJSON();
        return json({...view,rows:[{...view.rows[0],cell:chartIndex===0?'B2':'B3'}]});
      }
      return json({error:`Unexpected route ${routePath}`},404);
    });
    await page.goto(app.url);
    await page.locator('#html-file').setInputFiles({name:'first.html',mimeType:'text/html',buffer:Buffer.from('<html>first</html>')});
    await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
    await page.locator('#chart-exact-area > summary').click();
    await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    await page.getByLabel('Sheet1 B2 새 값').fill('2');
    await page.locator('#chart-exact-select').selectOption('1');
    await page.locator('#chart-exact-select').selectOption('0');
    const field=page.getByLabel('Sheet1 B2 새 값');
    if(!await field.isVisible())await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    assert.equal(await field.inputValue(),'2');
    assert.equal(await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).isEnabled(),true);
  }finally{await browser.close();await app.close();}
});

test('downloads remain blocked until drafts on every chart are applied',async()=>{
  const app=await createHtmlServer({port:0,errorLogger:async()=>{},conversionLogger:async()=>{}});
  const browser=await chromium.launch({channel:'msedge',headless:true});
  let releaseFirstEdit,signalFirstEdit,editCount=0;
  const firstEditGate=new Promise(resolve=>{releaseFirstEdit=resolve;});
  const firstEditStarted=new Promise(resolve=>{signalFirstEdit=resolve;});
  try{
    const page=await browser.newPage();
    const job={...firstJob,objectCount:2,editedHtmlUrl:`/api/jobs/${firstJob.id}/edited-html`,editableCharts:[
      {index:0,slideNumber:1,number:1},{index:1,slideNumber:1,number:2}
    ]};
    await page.route('**/api/**',async route=>{
      const routePath=new URL(route.request().url()).pathname;
      const json=(data,status=200)=>route.fulfill({status,contentType:'application/json',body:JSON.stringify(data)});
      if(routePath==='/api/session')return json({csrfToken:'test'});
      if(routePath==='/api/analyze')return json(job);
      if(routePath==='/api/chart-inspect'){
        const {chartIndex}=route.request().postDataJSON();
        return json({...view,rows:[{...view.rows[0],cell:chartIndex===0?'B2':'B3'}]});
      }
      if(routePath==='/api/chart-edit'){
        if(++editCount===1){signalFirstEdit();await firstEditGate;}
        return json({changedCells:1,changedPoints:1,job});
      }
      return json({error:`Unexpected route ${routePath}`},404);
    });
    await page.goto(app.url);
    await page.locator('#html-file').setInputFiles({name:'first.html',mimeType:'text/html',buffer:Buffer.from('<html>first</html>')});
    await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
    await page.locator('#chart-exact-area > summary').click();
    const ppt=page.locator('#download-button'),html=page.locator('#save-edited-html');
    assert.equal(await ppt.isEnabled(),true);assert.equal(await html.isEnabled(),true);
    await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    await page.getByLabel('Sheet1 B2 새 값').fill('2');
    assert.equal(await ppt.isDisabled(),true);assert.equal(await html.isDisabled(),true);
    assert.match(await page.locator('body').innerText(),/미적용|적용하지 않은|적용한 뒤|적용 후/);
    await page.locator('#chart-exact-select').selectOption('1');
    assert.equal(await ppt.isDisabled(),true);assert.equal(await html.isDisabled(),true);
    await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    await page.getByLabel('Sheet1 B3 새 값').fill('3');
    await page.locator('#chart-exact-select').selectOption('0');
    assert.equal(await page.getByLabel('Sheet1 B2 새 값').inputValue(),'2');
    await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
    await firstEditStarted;
    assert.equal(await ppt.isDisabled(),true);assert.equal(await html.isDisabled(),true);
    releaseFirstEdit();
    await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor();
    assert.equal(await ppt.isDisabled(),true);assert.equal(await html.isDisabled(),true);
    await page.locator('#chart-exact-select').selectOption('1');
    assert.equal(await page.getByLabel('Sheet1 B3 새 값').inputValue(),'3');
    await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
    await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor();
    await page.waitForFunction(()=>!document.querySelector('#download-button').disabled&&!document.querySelector('#save-edited-html').disabled);
  }finally{releaseFirstEdit();await browser.close();await app.close();}
});

test('unapplied values survive a failed edit and reload of the unchanged chart',async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true});
  try{
    const page=await browser.newPage();
    await page.setContent('<main id="root"></main>');
    const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
    await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
    await page.evaluate(initialView=>window.mountExact(document.querySelector('#root'),{
      load:async()=>initialView,
      commit:async()=>{throw new Error('다른 PowerPoint 작업이 진행 중입니다.');}
    }),view);
    const open=page.getByRole('button',{name:'차트 숫자 원문 열기'});
    await open.click();
    const field=page.getByLabel('Sheet1 B2 새 값');
    await field.fill('2');
    await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
    await page.getByText(/다른 PowerPoint 작업이 진행 중입니다/).waitFor();
    await open.click();
    assert.equal(await field.inputValue(),'2');
    assert.equal(await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).isEnabled(),true);
  }finally{await browser.close();}
});

test('reopening an unchanged chart keeps values that have not yet been applied',async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true});
  try{
    const page=await browser.newPage();
    await page.setContent('<main id="root"></main>');
    const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
    await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
    await page.evaluate(initialView=>window.mountExact(document.querySelector('#root'),{
      load:async()=>initialView,commit:async()=>({changedCells:1})
    }),view);
    const open=page.getByRole('button',{name:'차트 숫자 원문 열기'});
    const field=page.getByLabel('Sheet1 B2 새 값');
    await open.click();await field.fill('2');await open.click();
    assert.equal(await field.inputValue(),'2');
    assert.equal(await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).isEnabled(),true);
  }finally{await browser.close();}
});

test('unapplied values survive a conflicting reload and require review before reapplying',async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true});
  try{
    const page=await browser.newPage();
    await page.setContent('<main id="root"></main>');
    const source=await fs.readFile(new URL('../web/html-to-pptx/chart-exact-editor.js',import.meta.url),'utf8');
    await page.addScriptTag({type:'module',content:source+'\nwindow.mountExact=mountChartExactEditor;'});
    await page.evaluate(initialView=>{
      let count=0;window.attempts=[];
      const changed={...initialView,fingerprint:'b'.repeat(64),rows:[{...initialView.rows[0],workbookValue:'3',chartValues:[{...initialView.rows[0].chartValues[0],value:'3'}]}]};
      window.mountExact(document.querySelector('#root'),{
        load:async()=>++count===1?initialView:changed,
        commit:async value=>{window.attempts.push(value);if(window.attempts.length===1)throw new Error('차트가 바뀌었습니다.');return {changedCells:1};}
      });
    },view);
    const open=page.getByRole('button',{name:'차트 숫자 원문 열기'});
    const save=page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'});
    await open.click();
    const field=page.getByLabel('Sheet1 B2 새 값');
    await field.fill('2');
    await save.click();
    await page.getByText(/차트가 바뀌었습니다/).waitFor();
    await open.click();
    assert.equal(await field.inputValue(),'2');
    assert.match(await page.locator('[role=status]').innerText(),/충돌|변경|바뀌/);
    assert.equal(await save.isDisabled(),true);
    await page.getByRole('button',{name:/검토/}).click();
    assert.equal(await save.isEnabled(),true);
    await save.click();
    await page.waitForFunction(()=>window.attempts.length===2);
    const retried=await page.evaluate(()=>window.attempts[1]);
    assert.equal(retried.expectedFingerprint,'b'.repeat(64));
    assert.deepEqual(retried.edits,[{sheet:'Sheet1',cell:'B2',value:'2'}]);
  }finally{await browser.close();}
});
