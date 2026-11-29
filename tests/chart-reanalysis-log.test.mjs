import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';
import {createConversionLogger,createErrorLogger} from '../src/html-to-pptx/error-log.mjs';

test('a failed chart reanalysis keeps safe diagnostics in both logs and preserves the applied job',async t=>{
  const directory=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-chart-reanalysis-log-'));
  t.after(()=>fs.rm(directory,{recursive:true,force:true}));
  const now=()=>new Date('2026-11-09T01:02:03.000Z');
  const chartActionRunner=async()=>({html:'<html>PRIVATE_NEW_CONTENT</html>',changedCells:1,changedPoints:1});
  const conversionRunner=async()=>({measured:{
    diagnostics:[{code:'PRESERVED_PREVIEW_CHANGED',severity:'error',slideId:'PRIVATE_SLIDE',nodeId:'PRIVATE_NODE',message:'PRIVATE_DIAGNOSTIC'}],
    model:{slides:[{id:'slide-1'},{id:'PRIVATE_SLIDE'}]}
  }});
  const app=await createHtmlServer({port:0,chartActionRunner,conversionRunner,
    errorLogger:createErrorLogger({directory,now}),conversionLogger:createConversionLogger({directory,now})});
  t.after(()=>app.close());
  const session=await fetch(app.url+'/api/session'),cookie=session.headers.get('set-cookie').split(';')[0],{csrfToken}=await session.json();
  const ownerId=cookie.split('=')[1].split('.')[0],before='<html>PRIVATE_APPLIED_CONTENT</html>';
  const id=app.jobs.create(ownerId,{
    sourceType:'html',targetType:'pptx',fileName:'PRIVATE_FILENAME.html',chartEdited:true,
    sourceInput:{html:before,assets:[],slideSelector:null,allowTableOverlay:true},
    input:{profile:'test',source:{html:before,sha256:'test'},assets:[]},
    measured:{model:{assets:[],slides:[{id:'slide-1',nodes:[]},{id:'PRIVATE_SLIDE',widthCssPx:960,heightCssPx:540,nodes:[{
      id:'PRIVATE_NODE',kind:'image',boxCssPx:{x:0,y:0,w:100,h:100},content:{preservedNative:{kind:'chart'}}
    }]}]},previews:[],diagnostics:[]},exportResult:null
  });
  const headers={cookie,'x-csrf-token':csrfToken,'content-type':'application/json'};
  const response=await fetch(app.url+'/api/chart-edit',{method:'POST',headers,body:JSON.stringify({jobId:id,chartIndex:0,expectedFingerprint:'a'.repeat(64),edits:[]})});
  const body=await response.json();
  assert.equal(response.status,400);
  assert.equal(body.logId,id);
  assert.equal(body.diagnostics?.[0]?.code,'PRESERVED_PREVIEW_CHANGED');
  assert.equal(body.diagnostics?.[0]?.slideNumber,2);
  const retained=await fetch(`${app.url}/api/jobs/${id}/edited-html`,{headers:{cookie}});
  assert.equal(retained.status,200);
  assert.equal(await retained.text(),before);
  for(const name of ['errors-2026-11-09.log','conversions-2026-11-09.log']){
    const raw=await fs.readFile(path.join(directory,name),'utf8'),record=JSON.parse(raw.trim());
    assert.equal(record.jobId,id);
    assert.equal(record.diagnosticCount,1);
    assert.equal(record.diagnostics[0].code,'PRESERVED_PREVIEW_CHANGED');
    assert.equal(record.diagnostics[0].slideNumber,2);
    assert.doesNotMatch(raw,/PRIVATE_/);
  }
  assert.doesNotMatch(JSON.stringify(body),/PRIVATE_/);
});

for(const outcome of ['clean','diagnostic','reject'])test(`cancelling a chart reanalysis records cancellation when the runner returns ${outcome} after abort`,async t=>{
  const records=[];let notifyStarted;
  const started=new Promise(resolve=>{notifyStarted=resolve;});
  const before='<html>applied</html>',after='<html>candidate</html>',payload={version:1};
  const chartActionRunner=async()=>({html:after,changedCells:1,changedPoints:1});
  const conversionRunner=async({signal})=>{
    notifyStarted();
    await new Promise(resolve=>{if(signal.aborted)resolve();else signal.addEventListener('abort',resolve,{once:true});});
    if(outcome==='reject')throw Object.assign(new Error('worker stopped after cancellation'),{code:'CHART_PREVIEW_BACKGROUND_UNSUPPORTED'});
    return {input:{source:{html:after},preservedNative:[{slideId:'slide-1',nodeId:'chart',kind:'chart',payload}]},
      measured:{diagnostics:outcome==='diagnostic'?[{code:'PRESERVED_PREVIEW_CHANGED',severity:'error',slideId:'slide-1'}]:[],model:{slides:[{id:'slide-1',nodes:[{id:'chart',kind:'image',content:{preservedNative:{kind:'chart',payload}}}]}]}}};
  };
  const app=await createHtmlServer({port:0,chartActionRunner,conversionRunner,errorLogger:async()=>true,conversionLogger:async record=>{records.push(record);return true;}});
  t.after(()=>app.close());
  const session=await fetch(app.url+'/api/session'),cookie=session.headers.get('set-cookie').split(';')[0],{csrfToken}=await session.json();
  const ownerId=cookie.split('=')[1].split('.')[0];
  const id=app.jobs.create(ownerId,{
    sourceType:'html',targetType:'pptx',fileName:'test.html',chartEdited:true,
    sourceInput:{html:before,assets:[]},input:{profile:'test',source:{html:before,sha256:'test'},assets:[]},
    measured:{model:{assets:[],slides:[{id:'slide-1',widthCssPx:960,heightCssPx:540,nodes:[{
      id:'chart',kind:'image',boxCssPx:{x:0,y:0,w:100,h:100},content:{preservedNative:{kind:'chart'}}
    }]}]},previews:[],diagnostics:[]},exportResult:null
  });
  const operationId='aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa',headers={cookie,'x-csrf-token':csrfToken,'content-type':'application/json'};
  const pending=fetch(app.url+'/api/chart-edit',{method:'POST',headers,body:JSON.stringify({jobId:id,chartIndex:0,operationId,expectedFingerprint:'a'.repeat(64),edits:[]})});
  await started;
  const cancelled=await fetch(`${app.url}/api/jobs/${id}/cancel`,{method:'POST',headers,body:JSON.stringify({operationId})});
  assert.equal(cancelled.status,200);
  const response=await pending,body=await response.json();
  assert.equal(response.status,409);
  assert.equal(body.code,'JOB_CANCELLED');
  const record=records.find(record=>record.operation==='edit-chart');
  assert.equal(record?.outcome,'cancelled');
  if(outcome==='reject')assert.equal(record.error.cause.code,'CHART_PREVIEW_BACKGROUND_UNSUPPORTED');
  const retained=await fetch(`${app.url}/api/jobs/${id}/edited-html`,{headers:{cookie}});
  assert.equal(await retained.text(),before);
});
