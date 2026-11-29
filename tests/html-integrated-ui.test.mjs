import test,{before,after} from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import {readFile} from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {join,basename} from 'node:path';
import {chromium} from 'playwright-core';

const root=fileURLToPath(new URL('../web/html-to-pptx/',import.meta.url));
let server,browser,base;
before(async()=>{
  server=http.createServer(async(req,res)=>{
    const file=req.url==='/'?'index.html':basename(new URL(req.url,'http://localhost').pathname);
    try{const bytes=await readFile(join(root,file));res.writeHead(200,{'content-type':file.endsWith('.js')?'text/javascript':file.endsWith('.css')?'text/css':'text/html'});res.end(bytes);}
    catch{res.writeHead(404);res.end();}
  });
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  base=`http://127.0.0.1:${server.address().port}`;
  browser=await chromium.launch({channel:'msedge',headless:true});
});
after(async()=>{await browser?.close();if(server)await new Promise(resolve=>server.close(resolve));});

const summary={id:'chosen',fileName:'sample.html',sourceType:'html',targetType:'pptx',status:'analyzed',slideCount:1,slides:[],exportAvailable:true,partialExportAvailable:false,diagnostics:[]};
const sizePolicy={source:'custom',mode:'contain',targetWidthEmu:12192000,targetHeightEmu:6858000,marginColor:'#FFFFFF',slides:[{physicalScale:1,offsetXEmu:914400,offsetYEmu:0}]};
const inspection={snapshotId:'snapshot',regions:[{id:'one',bounds:{x:0,y:0,width:400,height:300},visibility:'visible',overlaps:[]}],choices:[{id:'choice',scope:'elements',regionIds:['one'],convertible:true},{id:'whole',scope:'document',regionIds:[],bounds:{x:0,y:0,width:800,height:600},convertible:false}],uncertainties:[]};
const chartView={fingerprint:'a'.repeat(64),rows:[{sheet:'<img src=x onerror="window.xss=1">',cell:'B2',workbookValue:'12',chartValues:[{series:0,point:0,field:'val',value:'12'}]}]};
const json=(route,data,status=200)=>route.fulfill({status,json:data});
async function upload(page){await page.locator('#html-file').setInputFiles({name:'sample.html',mimeType:'text/html',buffer:Buffer.from('<section>Example</section>')});}

test('selecting a candidate retains slide settings, chart editing, logging, and safe text rendering',async()=>{
 const page=await browser.newPage({acceptDownloads:true});page.setDefaultTimeout(4000);let selected,edited;
 try{
  await page.route('**/api/**',route=>{
    const p=new URL(route.request().url()).pathname;
    if(p==='/api/session')return json(route,{csrfToken:'token'});
    if(p==='/api/analyze')return json(route,{...summary,id:'initial',status:'failed',exportAvailable:false,diagnostics:[{code:'SELECTION_REQUIRED',severity:'error',message:'Choose a region'}]});
    if(p==='/api/jobs/initial'&&route.request().method()==='DELETE')return route.fulfill({status:204});
    if(p==='/api/inspect')return json(route,{id:'chosen',status:'selection-required',inspection,previewUrl:null});
    if(p==='/api/jobs/chosen/select'){selected=route.request().postDataJSON();return json(route,{...summary,fileName:'<img src=x onerror="window.xss=1">',sizePolicy,logSaved:false,editableCharts:[{index:0,slideNumber:1,number:1}]});}
    if(p==='/api/chart-inspect')return json(route,chartView);
    if(p==='/api/chart-edit'){edited=route.request().postDataJSON();return json(route,{changedCells:1,job:{...summary,sizePolicy,editableCharts:[{index:0,slideNumber:1,number:1}]}});}
    if(p==='/api/export')return json(route,{...summary,sizePolicy,exportStatus:'generated',downloadUrl:'/api/jobs/chosen/result.pptx',downloadFileName:'result.pptx',logSaved:true});
    if(p==='/api/jobs/chosen/result.pptx')return route.fulfill({status:200,body:'synthetic'});
    return json(route,{error:`unexpected ${p}`},404);
  });
  await page.goto(base);await upload(page);await page.locator('#region-area').waitFor({state:'visible'});
  await page.locator('[data-choice-id="choice"]').click();await page.locator('#region-select-button').click();
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.deepEqual(selected,{snapshotId:'snapshot',choiceId:'choice'});
  assert.match(await page.locator('#slide-size-report').textContent(),/여백/);
  assert.match(await page.locator('#status-message').textContent(),/기록.*저장하지 못했습니다/);
  assert.equal(await page.locator('#download-button').isEnabled(),true);
  await page.locator('#chart-exact-area > summary').click();await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  const field=page.getByRole('textbox',{name:'<img src=x onerror="window.xss=1"> B2 새 값'});await field.waitFor();
  assert.match(await page.locator('#chart-exact-editor').textContent(),/<img src=x/);
  assert.equal(await page.locator('#chart-exact-editor img').count(),0);
  assert.equal(await page.evaluate(()=>window.xss),undefined);
  await field.fill('2.5');
  assert.equal(await page.locator('#download-button').isDisabled(),true);
  await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
  await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor();
  assert.equal(edited.edits[0].value,'2.5');
  const converted=page.waitForEvent('download');await page.locator('#download-button').click();await converted;
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='generated');
  assert.match(await page.locator('#status-message').textContent(),/기록.*저장하지 못했습니다/);
  const downloaded=page.waitForEvent('download');await page.locator('#conversion-log-button').click();
  const log=await readFile(await (await downloaded).path(),'utf8');assert.match(log,/분석|영역/);assert.match(log,/차트 숫자 수정/);
 }finally{await page.close();}
});

test('document pagination sends the requested size and reports per-slide margins',async()=>{
 const page=await browser.newPage();page.setDefaultTimeout(4000);let submitted;
 try{
  await page.route('**/api/**',route=>{
    const p=new URL(route.request().url()).pathname;
    if(p==='/api/session')return json(route,{csrfToken:'token'});
    if(p==='/api/analyze'){submitted=route.request().postDataJSON();return json(route,{...summary,sizePolicy,pagination:{pages:[{fromY:0,toY:500},{fromY:500,toY:1000}],editableTableCount:0,imageCount:0}});}
    return json(route,{error:`unexpected ${p}`},404);
  });
  await page.goto(base);await page.locator('#html-options').evaluate(el=>el.open=true);
  await page.locator('#html-page-mode').selectOption('paginate');await page.locator('#slide-size-policy').selectOption('wide');
  assert.equal(await page.locator('#selector').isDisabled(),true);await upload(page);
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.equal(submitted.pageMode,'paginate');assert.equal(Object.hasOwn(submitted,'slideSelector'),false);
  assert.deepEqual(submitted.sizePolicy,{mode:'contain',targetWidthEmu:12192000,targetHeightEmu:6858000});
  assert.match(await page.locator('#html-pagination-report').textContent(),/2장/);
  assert.match(await page.locator('#slide-size-report').textContent(),/여백/);
  assert.equal(await page.locator('#download-button').isEnabled(),true);
 }finally{await page.close();}
});

test('cancelling analysis before a response removes the pending request and never enables stale downloads',async()=>{
 const page=await browser.newPage();page.setDefaultTimeout(4000);let release,started,deleted;
 const gate=new Promise(resolve=>{release=resolve;}),waiting=new Promise(resolve=>{started=resolve;});
 try{
  await page.route('**/api/**',async route=>{
    const p=new URL(route.request().url()).pathname;
    if(p==='/api/session')return json(route,{csrfToken:'token'});
    if(p==='/api/analyze'){started();await gate;return json(route,summary).catch(()=>{});}
    if(p.startsWith('/api/requests/')&&route.request().method()==='DELETE'){deleted=p;return route.fulfill({status:204});}
    return json(route,{error:`unexpected ${p}`},404);
  });
  await page.goto(base);await upload(page);await waiting;await page.locator('#cancel-button').click();
  await page.waitForFunction(()=>['deleted','cancelled'].includes(document.querySelector('#status-badge').dataset.state));
  assert.match(deleted,/^\/api\/requests\/[a-f\d]{32}$/);
  release();assert.equal(await page.locator('#download-button').isDisabled(),true);
 }finally{release();await page.close();}
});

test('cancelling a chart edit keeps the job and unapplied value',async()=>{
 const page=await browser.newPage();page.setDefaultTimeout(4000);let release,started,cancelled,deleted=false;
 const gate=new Promise(resolve=>{release=resolve;}),waiting=new Promise(resolve=>{started=resolve;});
 const chartJob={...summary,editableCharts:[{index:0,slideNumber:1,number:1}],editedHtmlUrl:'/api/jobs/chosen/edited-html'};
 try{
  await page.route('**/api/**',async route=>{
    const p=new URL(route.request().url()).pathname;
    if(p==='/api/session')return json(route,{csrfToken:'token'});
    if(p==='/api/analyze')return json(route,chartJob);
    if(p==='/api/chart-inspect')return json(route,chartView);
    if(p==='/api/chart-edit'){started();await gate;return json(route,{error:'cancelled'},409).catch(()=>{});}
    if(p==='/api/jobs/chosen/cancel'){cancelled=route.request().postDataJSON();return json(route,{...chartJob,logSaved:false});}
    if(p==='/api/jobs/chosen'&&route.request().method()==='DELETE'){deleted=true;return route.fulfill({status:204});}
    return json(route,{error:`unexpected ${p}`},404);
  });
  await page.goto(base);await upload(page);await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  await page.locator('#chart-exact-area > summary').click();await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
  const field=page.getByRole('textbox',{name:'<img src=x onerror="window.xss=1"> B2 새 값'});await field.fill('3.75');
  await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();await waiting;
  await page.locator('#cancel-button').click();await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='cancelled');
  assert.match(cancelled.operationId,/^[a-f\d-]{36}$/);assert.equal(deleted,false);
  assert.match(await page.locator('#status-message').textContent(),/기록.*저장하지 못했습니다/);
  assert.equal(await field.inputValue(),'3.75');assert.equal(await page.locator('#download-button').isDisabled(),true);
 }finally{release();await page.close();}
});

test('an inspection failure still reports a failure to save the automatic log',async()=>{
 const page=await browser.newPage();page.setDefaultTimeout(4000);
 try{
  await page.route('**/api/**',route=>{
    const p=new URL(route.request().url()).pathname;
    if(p==='/api/session')return json(route,{csrfToken:'token'});
    if(p==='/api/analyze')return json(route,{...summary,id:'initial',status:'failed',exportAvailable:false,diagnostics:[{code:'SELECTION_REQUIRED',severity:'error',message:'Choose a region'}]});
    if(p==='/api/jobs/initial'&&route.request().method()==='DELETE')return route.fulfill({status:204});
    if(p==='/api/inspect')return json(route,{error:'영역을 조사할 수 없습니다.',logSaved:false},500);
    if(p.startsWith('/api/requests/')&&route.request().method()==='DELETE')return route.fulfill({status:204});
    return json(route,{error:`unexpected ${p}`},404);
  });
  await page.goto(base);await upload(page);await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='failed');
  const message=await page.locator('#status-message').textContent();assert.match(message,/영역을 조사/);assert.match(message,/기록.*저장하지 못했습니다/);
 }finally{await page.close();}
});

test('a failed old-job deletion blocks new analysis and download until retry',async()=>{
 const page=await browser.newPage();page.setDefaultTimeout(4000);let analyses=0,deletes=0;
 try{
  await page.route('**/api/**',route=>{
    const p=new URL(route.request().url()).pathname;
    if(p==='/api/session')return json(route,{csrfToken:'token'});
    if(p==='/api/analyze'){analyses++;return json(route,{...summary,id:analyses===1?'old':'new'});}
    if(p==='/api/jobs/old'&&route.request().method()==='DELETE'){deletes++;return deletes===1?json(route,{error:'delete failed'},500):route.fulfill({status:204});}
    return json(route,{error:`unexpected ${p}`},404);
  });
  await page.goto(base);await upload(page);await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  await page.locator('#html-file').setInputFiles({name:'next.html',mimeType:'text/html',buffer:Buffer.from('<section>Next</section>')});
  await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='failed');
  assert.equal(analyses,1);assert.equal(await page.locator('#download-button').isDisabled(),true);assert.equal(await page.locator('#delete-button').isEnabled(),true);
  await page.locator('#analyze-button').click();await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='analyzed');
  assert.equal(deletes,2);assert.equal(analyses,2);assert.equal(await page.locator('#download-button').isEnabled(),true);
 }finally{await page.close();}
});
