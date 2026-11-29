import test,{before,after} from 'node:test';
import assert from 'node:assert/strict';
import {chromium} from 'playwright-core';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';

const id='11111111-1111-4111-8111-111111111111';
const job={id,fileName:'first.html',sourceType:'html',targetType:'pptx',status:'analyzed',slideCount:1,objectCount:1,
  diagnostics:[],exportAvailable:true,partialExportAvailable:false,editedHtmlUrl:`/api/jobs/${id}/edited-html`,
  editableCharts:[{index:0,slideNumber:1,number:1}],slides:[{id:'slide-1',number:1,previewUrl:null}]};
const view={fingerprint:'a'.repeat(64),rows:[{sheet:'Sheet1',cell:'B2',workbookValue:'1',
  chartValues:[{series:1,field:'val',point:1,value:'1'}],differs:false}]};
const edited='<html>applied chart value 2</html>';
const editedView={...view,rows:[{...view.rows[0],workbookValue:'2',chartValues:[{series:1,field:'val',point:1,value:'2'}]}]};
let app,browser;

before(async()=>{
  app=await createHtmlServer({port:0,errorLogger:async()=>true,conversionLogger:async()=>true});
  browser=await chromium.launch({channel:'msedge',headless:true});
});
after(async()=>{await browser?.close();await app?.close();});

async function freshPage(t,timeout){
  const context=await browser.newContext();
  t.after(()=>context.close());
  const page=await context.newPage();page.setDefaultTimeout(timeout);return page;
}

async function harness(t,handler){
  const page=await freshPage(t,5000);
  await page.route('**/api/**',async route=>{
    const path=new URL(route.request().url()).pathname;
    const json=(data,status=200)=>route.fulfill({status,contentType:'application/json',body:JSON.stringify(data)}).catch(()=>{});
    if(path==='/api/session')return json({csrfToken:'test'});
    if(await handler({route,path,json}))return;
    if(route.request().method()==='DELETE')return route.fulfill({status:204,body:''}).catch(()=>{});
    return json({error:`Unexpected route ${path}`},404);
  });
  await page.goto(app.url);
  return page;
}
async function chooseFile(page){
  await page.locator('#html-file').setInputFiles({name:'first.html',mimeType:'text/html',buffer:Buffer.from('<html>original</html>')});
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
}
function gate(){let release,started;return {start:new Promise(resolve=>{started=resolve;}),wait:new Promise(resolve=>{release=resolve;}),started:()=>started(),release:()=>release()};}

for(const phase of ['export','download'])test(`changing settings while ${phase} is pending prevents a stale download`,async t=>{
  const hold=gate();t.after(()=>hold.release());let downloads=0,actualDownloads=0;
  const page=await harness(t,async({route,path,json})=>{
    if(path==='/api/analyze'){await json(job);return true;}
    if(path==='/api/export'){
      if(phase==='export'){hold.started();await hold.wait;}
      await json({...job,exportStatus:'generated',downloadUrl:`/api/jobs/${id}/download`,downloadFileName:'old.pptx'});return true;
    }
    if(path.endsWith('/download')){downloads++;if(phase==='download'){hold.started();await hold.wait;}await route.fulfill({status:200,body:'synthetic'}).catch(()=>{});return true;}
    return false;
  });
  page.on('download',()=>actualDownloads++);
  await chooseFile(page);await page.locator('#html-options > summary').click();
  await page.locator('#download-button').click();await hold.start;
  await page.locator('#slide-size-policy').selectOption('standard');hold.release();
  await page.waitForFunction(()=>!document.querySelector('#analyze-button').disabled);
  assert.match(await page.locator('#status-message').innerText(),/설정|다시 분석/);
  assert.notEqual(await page.locator('#status-badge').getAttribute('data-state'),'generated');
  assert.equal(await page.locator('#download-button').isDisabled(),true);
  if(phase==='export')assert.equal(downloads,0);
  else assert.equal(downloads,1);
  assert.equal(actualDownloads,0);
});

test('a rejected cancellation does not discard a chart edit already applied by the server',async t=>{
  const hold=gate();t.after(()=>hold.release());let applied=false,loads=0;
  const original={...job,editedHtmlUrl:null};
  const page=await harness(t,async({path,json})=>{
    if(path==='/api/analyze'){await json(original);return true;}
    if(path==='/api/chart-inspect'){loads++;await json(view);return true;}
    if(path==='/api/chart-edit'){applied=true;hold.started();await hold.wait;await json({changedCells:1,changedPoints:1,job});return true;}
    if(path.endsWith('/cancel')){await json({error:'작업이 이미 끝났거나 다른 작업으로 바뀌어 취소하지 않았습니다.'},409);return true;}
    return false;
  });
  await chooseFile(page);await page.locator('#chart-exact-area > summary').click();
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  await page.getByLabel('Sheet1 B2 새 값').fill('2');
  await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();await hold.start;
  await page.locator('#cancel-button').click();
  assert.equal(applied,true);
  assert.equal(await page.locator('#analyze-button').isDisabled(),true);
  hold.release();await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor();
  assert.equal(await page.locator('#save-edited-html').evaluate(node=>!node.hidden),true);
  assert.equal(await page.getByLabel('Sheet1 B2 새 값').inputValue(),'');
  assert.equal(loads,2);
});

test('a late rejected cancellation does not overwrite an already received edit result',async t=>{
  const edit=gate(),cancel=gate();t.after(()=>{edit.release();cancel.release();});
  const original={...job,editedHtmlUrl:null};
  const page=await harness(t,async({path,json})=>{
    if(path==='/api/analyze'){await json(original);return true;}
    if(path==='/api/chart-inspect'){await json(view);return true;}
    if(path==='/api/chart-edit'){edit.started();await edit.wait;await json({changedCells:1,changedPoints:1,job});return true;}
    if(path.endsWith('/cancel')){cancel.started();await cancel.wait;await json({error:'이미 끝난 작업입니다.'},409);return true;}
    return false;
  });
  await chooseFile(page);await page.locator('#chart-exact-area > summary').click();
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();await page.getByLabel('Sheet1 B2 새 값').fill('2');
  await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();await edit.start;
  await page.locator('#cancel-button').click();await cancel.start;edit.release();
  await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor();
  const rejected=page.waitForResponse(response=>new URL(response.url()).pathname.endsWith('/cancel'));cancel.release();await rejected;
  await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(resolve)));
  assert.equal(await page.locator('#status-badge').getAttribute('data-state'),'analyzed');
  assert.equal(await page.locator('#save-edited-html').evaluate(node=>!node.hidden),true);
  assert.equal(await page.getByLabel('Sheet1 B2 새 값').inputValue(),'');
});

test('a lost edit response does not discard a change already applied on the server',async t=>{
  let applied=false,analyses=0,secondInput,deleted=false;
  const original={...job,editedHtmlUrl:null},after={...job,editedHtmlUrl:`/api/jobs/${id}/edited-html`};
  const page=await harness(t,async({route,path,json})=>{
    if(path==='/api/analyze'){
      analyses++;if(analyses===2)secondInput=route.request().postDataJSON();
      await json(analyses===1?original:{...job,id:'22222222-2222-4222-8222-222222222222',editedHtmlUrl:null});return true;
    }
    if(path==='/api/chart-inspect'){
      await json(applied?{...view,fingerprint:'b'.repeat(64),rows:[{...view.rows[0],workbookValue:'2'}]}:view);return true;
    }
    if(path==='/api/chart-edit'){applied=true;await route.abort('failed');return true;}
    if(path===`/api/jobs/${id}`&&route.request().method()==='GET'){await json(after);return true;}
    if(path===`/api/jobs/${id}/edited-html`){await route.fulfill({status:200,body:'<html>applied value 2</html>'}).catch(()=>{});return true;}
    if(path===`/api/jobs/${id}`&&route.request().method()==='DELETE'){deleted=true;await route.fulfill({status:204,body:''}).catch(()=>{});return true;}
    return false;
  });
  await chooseFile(page);await page.locator('#chart-exact-area > summary').click();
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  await page.getByLabel('Sheet1 B2 새 값').fill('2');await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
  await page.getByText(/차트 숫자 원문을 다시 열어 확인해 주세요/).waitFor();assert.equal(applied,true);
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();await page.getByRole('button',{name:'현재 원문 기준으로 입력 검토'}).click();
  await page.getByLabel('Sheet1 B2 새 값').fill('');
  await page.locator('#html-options > summary').click();await page.locator('#slide-size-policy').selectOption('standard');
  assert.equal(deleted,false);
  await page.locator('#analyze-button').click();await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.equal(secondInput.html,'<html>applied value 2</html>');
});

test('an uncertain edit keeps its draft and job until server state can be checked',async t=>{
  let applied=false,available=false,deleted=false;
  const original={...job,editedHtmlUrl:null};
  const page=await harness(t,async({route,path,json})=>{
    if(path==='/api/analyze'){await json(original);return true;}
    if(path==='/api/chart-inspect'){await json(applied?{...view,fingerprint:'b'.repeat(64)}:view);return true;}
    if(path==='/api/chart-edit'){applied=true;await route.abort('failed');return true;}
    if(path===`/api/jobs/${id}`&&route.request().method()==='GET'){await json(available?job:{error:'unavailable'},available?200:503);return true;}
    if(path===`/api/jobs/${id}`&&route.request().method()==='DELETE'){deleted=true;await route.fulfill({status:204,body:''}).catch(()=>{});return true;}
    return false;
  });
  await chooseFile(page);await page.locator('#chart-exact-area > summary').click();
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  const field=page.getByLabel('Sheet1 B2 새 값');await field.fill('2');await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
  await page.getByText(/차트 숫자 원문을 다시 열어 확인해 주세요/).waitFor();
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  assert.match(await page.locator('.chart-exact-editor [role=status]').innerText(),/확인/);
  assert.equal(await field.inputValue(),'2');assert.equal(await field.isDisabled(),true);
  await page.locator('#html-options > summary').click();await page.locator('#slide-size-policy').selectOption('standard');await page.locator('#analyze-button').click();
  assert.equal(deleted,false);assert.equal(await page.locator('#download-button').isDisabled(),true);
  available=true;await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  await page.locator('#save-edited-html').waitFor({state:'visible'});
});

for(const edited of [true,false])test(`reanalysis retains history and earlier log failure for an ${edited?'edited':'unedited'} input`,async t=>{
  let analyses=0;
  const page=await harness(t,async({route,path,json})=>{
    if(path==='/api/analyze'){
      analyses++;await json(analyses===1?{...job,editedHtmlUrl:edited?job.editedHtmlUrl:null,logSaved:false}:{...job,id:'22222222-2222-4222-8222-222222222222',editedHtmlUrl:null,logSaved:true});return true;
    }
    if(path.endsWith('/edited-html')){await route.fulfill({status:200,contentType:'text/html',body:'<html>applied</html>'}).catch(()=>{});return true;}
    return false;
  });
  await chooseFile(page);
  assert.match(await page.locator('#status-message').innerText(),/자동 기록을 저장하지 못했습니다/);
  await page.locator('#html-options > summary').click();await page.locator('#slide-size-policy').selectOption('standard');
  assert.match(await page.locator('#status-message').innerText(),/자동 기록을 저장하지 못했습니다/);
  assert.equal(await page.locator('#conversion-log-button').isVisible(),true);
  await page.locator('#analyze-button').click();await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.match(await page.locator('#status-message').innerText(),/자동 기록을 저장하지 못했습니다/);
  const [download]=await Promise.all([page.waitForEvent('download'),page.locator('#conversion-log-button').click()]);
  const stream=await download.createReadStream();let text='';for await(const chunk of stream)text+=chunk;
  assert.equal((text.match(/분석: 완료/g)??[]).length,2);
  assert.match(text,/자동 기록을 저장하지 못했습니다/);
});

async function setup(t){
  const page=await freshPage(t,4000);
  const state={requests:[],deleted:[],mode:'success',release:null,started:null,reanalysisCharts:undefined};
  await page.route('**/api/**',async route=>{
    const routePath=new URL(route.request().url()).pathname,method=route.request().method();
    const json=(data,status=200)=>route.fulfill({status,contentType:'application/json',body:JSON.stringify(data)}).catch(()=>{});
    if(routePath==='/api/session')return json({csrfToken:'test'});
    if(routePath==='/api/analyze'){
      state.requests.push(route.request().postDataJSON());
      if(state.requests.length===1)return json(job);
      if(state.mode==='fail')return json({error:'synthetic reanalysis failure'},422);
      if(state.mode==='hold'){state.started?.();await new Promise(resolve=>{state.release=resolve;});}
      return json({...job,id:`22222222-2222-4222-8222-${String(state.requests.length).padStart(12,'0')}`,editedHtmlUrl:null,...(state.reanalysisCharts===undefined?{}:{editableCharts:state.reanalysisCharts})});
    }
    if(routePath.endsWith('/edited-html'))return route.fulfill({status:200,contentType:'text/html',body:edited}).catch(()=>{});
    if(routePath==='/api/chart-inspect')return json(editedView);
    if(method==='DELETE'&&(routePath.startsWith('/api/jobs/')||routePath.startsWith('/api/requests/'))){state.deleted.push(routePath);return route.fulfill({status:204,body:''}).catch(()=>{});}
    return json({error:`Unexpected route ${routePath}`},404);
  });
  await page.goto(app.url);
  await page.locator('#assets').setInputFiles({name:'asset.png',mimeType:'image/png',buffer:Buffer.from('synthetic asset')});
  await page.locator('#html-file').setInputFiles({name:'first.html',mimeType:'text/html',buffer:Buffer.from('<html>original</html>')});
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  await page.locator('#html-options > summary').click();
  return {page,state};
}

test('two consecutive settings changes reuse applied HTML and assets on each analysis',async t=>{
  const {page,state}=await setup(t);
  await page.locator('#slide-size-policy').selectOption('wide');
  await page.locator('#slide-size-policy').selectOption('standard');
  assert.ok(!state.deleted.includes(`/api/jobs/${id}`));
  await page.locator('#analyze-button').click();
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.equal(state.requests[1].html,edited);
  assert.equal(state.requests[1].assets[0].path,'asset.png');
  assert.equal(state.requests[1].sizePolicy.targetWidthEmu,9144000);
  assert.equal(await page.locator('#save-edited-html').evaluate(el=>!el.hidden),true);
  await page.locator('#slide-size-policy').selectOption('wide');
  await page.locator('#analyze-button').click();
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.equal(state.requests[2].html,edited);
  assert.equal(state.requests[2].assets[0].path,'asset.png');
});

test('failed and cancelled reanalysis keep the last applied HTML available',async t=>{
  const {page,state}=await setup(t);
  state.mode='fail';await page.locator('#slide-size-policy').selectOption('wide');
  await page.locator('#analyze-button').click();
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='failed');
  assert.ok(!state.deleted.includes(`/api/jobs/${id}`));
  assert.equal(await page.locator('#save-edited-html').evaluate(el=>!el.hidden),true);
  state.mode='hold';const started=new Promise(resolve=>{state.started=resolve;});
  await page.locator('#analyze-button').click();await started;
  await page.locator('#cancel-button').click();
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='cancelled');
  state.release?.();
  assert.ok(!state.deleted.includes(`/api/jobs/${id}`));
  assert.equal(await page.locator('#save-edited-html').evaluate(el=>!el.hidden),true);
  assert.equal(state.requests[1].html,edited);assert.equal(state.requests[2].html,edited);
});

test('draft values survive settings changes and a declined file replacement',async t=>{
  const {page,state}=await setup(t);
  await page.locator('#chart-exact-area > summary').click();
  await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  const field=page.getByLabel('Sheet1 B2 새 값');await field.fill('3.75');
  await page.locator('#slide-size-policy').selectOption('wide');
  assert.equal(await field.inputValue(),'3.75');
  await page.locator('#analyze-button').click();
  assert.equal(state.requests.length,1);
  assert.match(await page.locator('#status-message').innerText(),/적용|입력/);
  let prompt='';page.once('dialog',async dialog=>{prompt=dialog.message();await dialog.dismiss();});
  await page.locator('#html-file').setInputFiles({name:'second.html',mimeType:'text/html',buffer:Buffer.from('<html>second</html>')});
  assert.match(prompt,/차트|수정|입력/);
  assert.equal(await field.inputValue(),'3.75');
  assert.equal(await page.locator('#html-file').evaluate(input=>input.files[0]?.name),'first.html');
  assert.ok(!state.deleted.includes(`/api/jobs/${id}`));
});

test('edited HTML remains downloadable when the new result has no editable charts',async t=>{
  const {page,state}=await setup(t);state.reanalysisCharts=[];
  await page.locator('#slide-size-policy').selectOption('standard');await page.locator('#analyze-button').click();
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.equal(await page.locator('#chart-exact-area').isHidden(),true);
  const button=page.locator('#save-edited-html');assert.equal(await button.isVisible(),true);assert.equal(await button.isEnabled(),true);
  const [download]=await Promise.all([page.waitForEvent('download'),button.click()]);
  const stream=await download.createReadStream();let text='';for await(const chunk of stream)text+=chunk;
  assert.equal(text,edited);
});
