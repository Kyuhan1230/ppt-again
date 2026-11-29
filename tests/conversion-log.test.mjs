import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {randomUUID} from 'node:crypto';
import {createConversionLogger,safeError} from '../src/html-to-pptx/error-log.mjs';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';

test('conversion records keep useful outcomes and omit document content and paths',async t=>{
  const directory=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-conversion-log-'));
  t.after(()=>fs.rm(directory,{recursive:true,force:true}));
  const logger=createConversionLogger({directory,now:()=>new Date('2026-11-22T01:02:03Z')});
  const jobId=randomUUID();
  assert.equal(await logger({jobId,operation:'export-pptx',outcome:'generated',sourceType:'html',targetType:'pptx',
    elapsedMs:1234,inputBytes:300,outputBytes:500,slideCount:2,fileName:'private-name',html:'private-content',
    diagnostics:[{code:'PPTX_CHART_PRECISION_RISK',severity:'warning',slideId:'hidden-slide',message:'private-warning'}],
    slides:[{id:'first'},{id:'hidden-slide'}]}),true);
  const text=await fs.readFile(path.join(directory,'conversions-2026-11-22.log'),'utf8');
  assert.doesNotMatch(text,/private-|hidden-slide/);
  const record=JSON.parse(text);
  assert.equal(record.jobId,jobId);assert.equal(record.outcome,'generated');
  assert.equal(record.elapsedMs,1234);assert.equal(record.outputBytes,500);assert.equal(record.slideCount,2);
  assert.equal(record.diagnostics[0].slideNumber,2);
  assert.match(record.diagnostics[0].message,/정밀도/);
});

test('large reports summarize every cause even when detailed entries are capped',async t=>{
  const directory=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-conversion-summary-'));t.after(()=>fs.rm(directory,{recursive:true,force:true}));
  const logger=createConversionLogger({directory,now:()=>new Date('2026-11-22T01:02:03Z')});
  const warnings=Array.from({length:210},(_,index)=>({code:'PPTX_HAIRLINE_APPROXIMATED',severity:'warning',slideNumber:index+1}));
  assert.equal(await logger({operation:'analyze-pptx',outcome:'failed',diagnostics:[...warnings,{code:'INPUT_INVALID',severity:'error',slideNumber:3}]}),true);
  const record=JSON.parse(await fs.readFile(path.join(directory,'conversions-2026-11-22.log'),'utf8'));
  assert.equal(record.diagnosticCount,211);assert.equal(record.omittedDiagnosticCount,11);
  assert.ok(record.diagnosticSummary.some(item=>item.code==='INPUT_INVALID'&&item.count===1&&item.slideNumbers.includes(3)));
  assert.ok(record.diagnosticSummary.some(item=>item.code==='PPTX_HAIRLINE_APPROXIMATED'&&item.count===210));
});

test('chart editing and PowerPoint failure causes remain identifiable in safe logs',()=>{
  for(const code of ['CHART_SHARED_DATA_UNSUPPORTED','POWERPOINT_EXPORT_FAILED','POWERPOINT_OPEN_FAILED','POWERPOINT_SECURITY_FAILED','POWERPOINT_CHART_NOT_FOUND','ABORTED']){
    assert.equal(safeError({code}).code,code);
  }
});

test('web conversion records successful analysis and export and failed requests',async t=>{
  const events=[];
  const app=await createHtmlServer({port:0,errorLogger:async()=>true,conversionLogger:async event=>{events.push(event);return true;}});
  t.after(()=>app.close());
  const session=await fetch(app.url+'/api/session'),cookie=session.headers.get('set-cookie').split(';')[0],csrf=(await session.json()).csrfToken;
  const post=(route,body)=>fetch(app.url+route,{method:'POST',headers:{cookie,'content-type':'application/json','x-csrf-token':csrf},body:JSON.stringify(body)});
  const bad=await post('/api/analyze',{sourceType:'pptx',pptxBase64:Buffer.from('invalid').toString('base64')});assert.equal(bad.status,400);await bad.json();
  const analyzed=await post('/api/analyze',{html:'<section data-slide style="width:800px;height:600px"><p>Example</p></section>',fileName:'example.html'});
  const job=await analyzed.json();assert.equal(analyzed.status,200);
  const exported=await post('/api/export',{jobId:job.id});assert.equal(exported.status,200);await exported.json();
  await new Promise(resolve=>setImmediate(resolve));
  const failed=events.find(event=>event.outcome==='failed');
  const analysis=events.find(event=>event.jobId===job.id&&event.operation==='analyze-html');
  const output=events.find(event=>event.jobId===job.id&&event.operation==='export-pptx');
  assert.ok(failed);assert.equal(analysis.outcome,'analyzed');assert.equal(output.outcome,'generated');
  assert.equal(analysis.slideCount,1);assert.ok(output.outputBytes>0);
});

test('web analysis and export report when their automatic conversion log cannot be saved',async t=>{
  let attempts=0;
  const app=await createHtmlServer({port:0,errorLogger:async()=>true,conversionLogger:async()=>{attempts++;return false;}});
  t.after(()=>app.close());
  const session=await fetch(app.url+'/api/session'),cookie=session.headers.get('set-cookie').split(';')[0],csrf=(await session.json()).csrfToken;
  const post=(route,body)=>fetch(app.url+route,{method:'POST',headers:{cookie,'content-type':'application/json','x-csrf-token':csrf},body:JSON.stringify(body)});
  const analyzed=await post('/api/analyze',{html:'<section data-slide style="width:800px;height:600px"><p>Example</p></section>',fileName:'example.html'});
  const job=await analyzed.json();assert.equal(analyzed.status,200);assert.equal(job.logSaved,false);
  const exported=await post('/api/export',{jobId:job.id});const result=await exported.json();
  assert.equal(exported.status,200);assert.equal(result.exportStatus,'generated');assert.equal(result.logSaved,false);assert.equal(attempts,2);
});
