import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {spawn,spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';

const script=path.resolve('scripts/verify-pptx-corpus.mjs');
const {runCorpus,hasCorpusFailures}=await import(pathToFileURL(script));
const environment={node:'test-node',platform:'test',edge:'test-edge',office:'test-office',fonts:{status:'recorded',hash:'test-fonts'}};
const baseAdapters={environment,codeHash:'test-code',git:{commit:'test',dirty:false,dirtyHash:'test'},compare:async()=>({status:'success',findings:[]})};
async function sandbox(t){
  const temp=await fs.mkdtemp(path.join(os.tmpdir(),'pptx-corpus-'));
  t.after(()=>fs.rm(temp,{recursive:true,force:true}));
  const root=path.join(temp,'input'),out=path.join(temp,'output');await fs.mkdir(root);
  return {temp,root,out};
}
async function put(root,name,contents){const file=path.join(root,...name.split('/'));await fs.mkdir(path.dirname(file),{recursive:true});await fs.writeFile(file,contents);}
function fakeConverter(onCall=()=>{}){
  return async(input,output,options)=>{
    const bytes=await fs.readFile(input);await onCall({input,output,options,bytes});
    await fs.writeFile(output,bytes);
    return {exitCode:0,signal:null,report:{status:'generated',output,sourceType:input.endsWith('.pptx')?'pptx':'html',targetType:output.endsWith('.pptx')?'pptx':'html',diagnostics:[]},stdout:'',stderr:''};
  };
}
const byPath=(report,name)=>report.files.find(file=>file.relativePath===name);

test('CLI records a corrupt input and continues to the next file',async t=>{
  const temp=await fs.mkdtemp(path.join(os.tmpdir(),'pptx-corpus-'));
  t.after(()=>fs.rm(temp,{recursive:true,force:true}));
  const root=path.join(temp,'input'),out=path.join(temp,'output');
  await fs.mkdir(root);
  await fs.writeFile(path.join(root,'a.pptx'),'not a PPTX');
  await fs.writeFile(path.join(root,'b.pptx'),'also not a PPTX');
  const result=spawnSync(process.execPath,[script,'--root',root,'--out',out,'--mode','all'],{encoding:'utf8',timeout:120000});
  assert.equal(result.status,0,result.stderr);
  const report=JSON.parse(await fs.readFile(path.join(out,'results.json'),'utf8'));
  assert.deepEqual(report.files.map(item=>item.relativePath),['a.pptx','b.pptx']);
  for(const item of report.files){
    assert.equal(item.stages.pptxToHtml.status,'execution_error');
    assert.equal(item.stages.htmlToPptx.status,'not_run');
    assert.equal(item.stages.visual.status,'not_run');
  }
  if(process.platform==='win32'&&process.env['ProgramFiles(x86)']){
    const edge=path.join(process.env['ProgramFiles(x86)'],'Microsoft','Edge','Application','msedge.exe');
    try{await fs.access(edge);assert.ok(report.environment.edge,'installed Edge version must be recorded');}catch(error){if(error.code!=='ENOENT')throw error;}
  }
  assert.match(await fs.readFile(path.join(out,'summary.md'),'utf8'),/a\.pptx/);
  const strictOut=path.join(temp,'strict-output');
  const strict=spawnSync(process.execPath,[script,'--root',root,'--out',strictOut,'--mode','all','--fail-on-error'],{encoding:'utf8',timeout:120000});
  assert.equal(strict.status,1,strict.stderr);
  const strictReport=JSON.parse(await fs.readFile(path.join(strictOut,'results.json'),'utf8'));
  assert.equal(strictReport.files.length,2);assert.ok(strictReport.files.every(item=>item.status==='execution_error'));
});

test('automation failure status distinguishes warnings from incomplete or failed files',()=>{
  const report={executionStopped:false,scanErrors:[],missingSelections:[],files:[{status:'success'},{status:'warning'}]};
  assert.equal(hasCorpusFailures(report),false);
  for(const status of ['execution_error','quality_failure','support_limit'])assert.equal(hasCorpusFailures({...report,files:[{status}]}),true,status);
  assert.equal(hasCorpusFailures({...report,scanErrors:[{}]}),true);
  assert.equal(hasCorpusFailures({...report,missingSelections:['missing.pptx']}),true);
  assert.equal(hasCorpusFailures({...report,executionStopped:true}),true);
});

test('recursively snapshots each file and persists completed records before starting the next',async t=>{
  const {root,out}=await sandbox(t);
  await put(root,'a.pptx','first');await put(root,'nested/b.PPTX','second');await put(root,'nested/~$office.pptx','temporary');
  let checked=false;
  const convert=fakeConverter(async({output})=>{
    if(output.includes(`${path.sep}0002${path.sep}`)&&!checked){
      const saved=JSON.parse(await fs.readFile(path.join(out,'results.json'),'utf8'));
      assert.equal(saved.files.length,1);assert.equal(saved.files[0].relativePath,'a.pptx');checked=true;
    }
  });
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(checked,true);assert.deepEqual(report.files.map(item=>item.relativePath),['a.pptx','nested/b.PPTX']);
  assert.equal(report.files[0].sha256,createHash('sha256').update('first').digest('hex'));
  assert.equal(await fs.readFile(report.files[0].artifacts.source,'utf8'),'first');
  assert.equal(report.files[0].status,'success');
  assert.equal(report.files[0].stages.pptxToHtml.attempts[0].inputBytes,5);
  assert.ok(report.files[0].stages.pptxToHtml.attempts[0].durationMs>=0);
});

test('hash and conversion read the same snapshot even when the original changes during the run',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','before');let changed=false,converted;
  const convert=fakeConverter(async({output,bytes})=>{
    if(path.basename(output)==='converted.html'&&!changed){changed=true;converted=bytes.toString();await put(root,'input.pptx','after');}
  });
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(converted,'before');assert.equal(report.files[0].sha256,createHash('sha256').update('before').digest('hex'));
  assert.equal(await fs.readFile(report.files[0].artifacts.source,'utf8'),'before');assert.equal(await fs.readFile(path.join(root,'input.pptx'),'utf8'),'after');
});

test('records a file that becomes unreadable after discovery and continues with the next',async t=>{
  const {root,out}=await sandbox(t);await put(root,'a.pptx','a');await put(root,'b.pptx','b');await put(root,'c.pptx','c');let removed=false;
  const convert=fakeConverter(async({output})=>{
    if(path.basename(output)==='converted.html'&&!removed){removed=true;await fs.unlink(path.join(root,'b.pptx'));}
  });
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(byPath(report,'b.pptx').inputError.code,'ENOENT');assert.equal(byPath(report,'b.pptx').stages.pptxToHtml.status,'not_run');
  assert.equal(byPath(report,'c.pptx').status,'success');
});

test('changed reuses verified content across renames, but retries changed and unverified inputs',async t=>{
  const {root,out}=await sandbox(t);await put(root,'original.pptx','stable');await put(root,'replace.pptx','old');await put(root,'fail.pptx','bad');
  const calls=[];
  const convert=async(input,output,options)=>{
    const bytes=await fs.readFile(input);if(path.basename(output)==='converted.html')calls.push(bytes.toString());
    if(bytes.toString()==='bad')return {exitCode:1,signal:null,report:{status:'failed',code:'INPUT_INVALID',diagnostics:[]},stdout:'',stderr:''};
    return fakeConverter()(input,output,options);
  };
  const args={root,out,mode:'all'},adapters={...baseAdapters,convert};
  await runCorpus(args,adapters);calls.length=0;
  await fs.rename(path.join(root,'original.pptx'),path.join(root,'renamed.pptx'));await put(root,'replace.pptx','new');
  const second=await runCorpus({...args,mode:'changed'},adapters);
  assert.equal(byPath(second,'renamed.pptx').disposition,'reused');
  assert.equal(byPath(second,'renamed.pptx').reusedFrom.relativePath,'original.pptx');
  assert.equal(byPath(second,'replace.pptx').disposition,'executed');assert.equal(byPath(second,'fail.pptx').disposition,'executed');
  assert.deepEqual(calls.sort(),['bad','new']);
  calls.length=0;
  const third=await runCorpus({...args,mode:'changed'},{...adapters,environment:{...environment,edge:'new-version'}});
  assert.equal(byPath(third,'renamed.pptx').disposition,'executed');
  assert.ok(calls.includes('stable'));
});

test('changed retries the latest failed execution instead of reusing an older success',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','unchanged');
  await runCorpus({root,out,mode:'all'},{...baseAdapters,convert:fakeConverter()});
  const failed=async()=>({exitCode:1,report:{status:'failed',code:'INPUT_INVALID',diagnostics:[]}});
  const previous=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert:failed});assert.equal(previous.files[0].status,'execution_error');
  let calls=0;
  const report=await runCorpus({root,out,mode:'changed'},{...baseAdapters,convert:fakeConverter(({output})=>{if(path.basename(output)==='converted.html')calls++;})});
  assert.equal(calls,1);assert.equal(report.files[0].disposition,'executed');assert.equal(report.files[0].status,'success');
});

test('first-run summary explains the missing baseline and shows the blocking diagnostic',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  const convert=async()=>({exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{severity:'error',code:'UNSUPPORTED_OBJECT',blocking:true,reasonKey:'PPTX_CHART_STRUCTURE_INVALID',reason:'차트 구조를 확인하지 못했습니다.'}]}});
  await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const summary=await fs.readFile(path.join(out,'summary.md'),'utf8');
  assert.match(summary,/이전 결과가 없어.*비교/);
  assert.match(summary,/UNSUPPORTED_OBJECT/);assert.match(summary,/PPTX_CHART_STRUCTURE_INVALID/);assert.match(summary,/차트 구조를 확인하지 못했습니다/);
});

test('summary retains distinct blocking safety diagnostics after unsupported-object errors',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  const convert=async()=>({exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[
    {severity:'error',code:'UNSUPPORTED_OBJECT',blocking:true,reasonKey:'PPTX_CHART_UNSUPPORTED',reason:'차트 서식을 지원하지 않습니다.'},
    {severity:'error',code:'UNSUPPORTED_OBJECT',blocking:true,reasonKey:'PPTX_CHART_UNSUPPORTED',reason:'차트 서식을 지원하지 않습니다.'},
    {severity:'error',code:'INPUT_INVALID',blocking:true,reasonKey:'PPTX_UNVERIFIED_CHART_PART',reason:'검증하지 못한 차트가 있습니다.'}
  ]}});
  await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const summary=await fs.readFile(path.join(out,'summary.md'),'utf8');
  assert.match(summary,/PPTX_CHART_UNSUPPORTED/);assert.match(summary,/PPTX_UNVERIFIED_CHART_PART/);assert.match(summary,/INPUT_INVALID/);
});

test('summary explains the underlying limitation when chart rendering was deferred',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  const convert=async()=>({exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[
    {severity:'error',code:'UNSUPPORTED_OBJECT',blocking:true,reasonKey:'PPTX_CHART_IMAGE_BLOCKED',reason:'다른 제한 때문에 차트 그림 추출을 미뤘습니다.'},
    {severity:'error',code:'UNSUPPORTED_OBJECT',reasonKey:'PPTX_SHAPE_GRADIENT_UNSUPPORTED',reason:'도형의 그라데이션을 옮기지 못했습니다.'},
    {severity:'error',code:'UNSUPPORTED_OBJECT',reasonKey:'PPTX_OBJECT_UNSUPPORTED',reason:'일부 개체를 옮기지 못했습니다.'}
  ]}});
  await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const summary=await fs.readFile(path.join(out,'summary.md'),'utf8');
  assert.match(summary,/PPTX_SHAPE_GRADIENT_UNSUPPORTED/);
  assert.match(summary,/PPTX_OBJECT_UNSUPPORTED/);
  assert.match(summary,/PPTX_CHART_IMAGE_BLOCKED/);
});

test('smoke executes new, representative and included files, and dates omitted results',async t=>{
  const {root,out}=await sandbox(t);
  for(const name of ['rep.pptx','nested/include.pptx','skip.pptx'])await put(root,name,name);
  const calls=[],convert=fakeConverter(({output,bytes})=>{if(path.basename(output)==='converted.html')calls.push(bytes.toString());});
  const adapters={...baseAdapters,convert};await runCorpus({root,out,mode:'all'},adapters);
  await fs.writeFile(path.join(out,'representatives.json'),JSON.stringify({files:['./rep.pptx']}));
  await put(root,'new.pptx','new');calls.length=0;
  const report=await runCorpus({root,out,mode:'smoke',include:['nested\\include.pptx']},adapters);
  assert.deepEqual(calls.sort(),['nested/include.pptx','new','rep.pptx']);
  assert.equal(byPath(report,'skip.pptx').disposition,'skipped');
  assert.ok(byPath(report,'skip.pptx').previousTestedAt);
  assert.equal(byPath(report,'skip.pptx').stages.comparison.status,'not_run');
});

test('reports a newly observed failure even when the prior run already had a different failure',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','unchanged');
  const first=async()=>({exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{severity:'error',code:'UNSUPPORTED_OBJECT',reasonKey:'PPTX_SHAPE_GRADIENT_UNSUPPORTED'}]}});
  await runCorpus({root,out,mode:'all'},{...baseAdapters,convert:first});
  const second=async()=>({exitCode:1,report:{status:'failed',code:'INPUT_INVALID',diagnostics:[{severity:'error',code:'INPUT_INVALID',reasonKey:'PPTX_XML_INVALID'}]}});
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert:second});
  assert.equal(report.files[0].status,'execution_error');assert.ok(report.files[0].changes.some(item=>item.includes('support_limit')&&item.includes('execution_error')));
});

test('partial conversion requires exclusively nonblocking unsupported-object diagnostics',async t=>{
  const {root,out}=await sandbox(t);await put(root,'partial.pptx','partial');await put(root,'unsafe.pptx','unsafe');
  const partialCalls=[];
  const convert=async(input,output,options)=>{
    const name=(await fs.readFile(input)).toString();
    if(options.allowPartial){partialCalls.push(name);await fs.writeFile(output,'<div data-placeholder-marker=""></div>');return {exitCode:0,report:{status:'generated',diagnostics:[{code:'PPTX_OBJECT_PLACEHOLDER',severity:'warning',slideNumber:1,objectName:'x'},{code:'PPTX_OBJECT_PLACEHOLDER',severity:'warning',slideNumber:1,objectName:'x'}]}};}
    return {exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{code:'UNSUPPORTED_OBJECT',severity:'error',reasonKey:'PPTX_SHAPE_GRADIENT_UNSUPPORTED'},...(name==='unsafe'?[{code:'UNSUPPORTED_OBJECT',severity:'error',blocking:true,reasonKey:'PPTX_CHART_STRUCTURE_INVALID'}]:[])]}};
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.deepEqual(partialCalls,['partial']);
  assert.equal(byPath(report,'partial.pptx').status,'support_limit');
  assert.equal(byPath(report,'partial.pptx').stages.partial.placeholderCount,1);
  assert.equal(byPath(report,'unsafe.pptx').stages.partial.status,'not_run');
  assert.equal(byPath(report,'unsafe.pptx').status,'execution_error');
});

test('partial verification may retry a chart blocked only by ordinary unsupported objects',async t=>{
  const {root,out}=await sandbox(t);
  for(const name of ['eligible','unsafe','blocked-only'])await put(root,`${name}.pptx`,name);
  const partialCalls=[];
  const convert=async(input,output,options)=>{
    const name=(await fs.readFile(input)).toString();
    if(options.allowPartial){partialCalls.push(name);await fs.writeFile(output,'<div data-placeholder-marker=""></div>');return {exitCode:0,report:{status:'generated',diagnostics:[]}};}
    const blocked={code:'UNSUPPORTED_OBJECT',severity:'error',blocking:true,reasonKey:'PPTX_CHART_IMAGE_BLOCKED'};
    const unsupported={code:'UNSUPPORTED_OBJECT',severity:'error',reasonKey:'PPTX_SHAPE_GRADIENT_UNSUPPORTED'};
    const invalid={code:'INPUT_INVALID',severity:'error',blocking:true,reasonKey:'PPTX_UNVERIFIED_CHART_PART'};
    return {exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[blocked,...(name==='blocked-only'?[]:[unsupported]),...(name==='unsafe'?[invalid]:[])]}};
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.deepEqual(partialCalls,['eligible']);
  assert.equal(byPath(report,'eligible.pptx').status,'support_limit');
  assert.equal(byPath(report,'eligible.pptx').stages.partial.status,'success');
  assert.equal(byPath(report,'unsafe.pptx').stages.partial.status,'not_run');
  assert.equal(byPath(report,'blocked-only.pptx').stages.partial.status,'not_run');
});

test('partial summary separately reports placeholders and chart or formula image substitutions',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  const convert=async(input,output,options)=>{
    if(!options.allowPartial)return {exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{code:'UNSUPPORTED_OBJECT',severity:'error',reasonKey:'PPTX_OBJECT_UNSUPPORTED'}]}};
    await fs.writeFile(output,'<div data-placeholder-marker=""></div>');
    return {exitCode:0,report:{status:'generated',diagnostics:[
      {code:'PPTX_OBJECT_PLACEHOLDER',severity:'warning'},
      {code:'PPTX_CHART_IMAGE_FALLBACK',severity:'warning'},
      {code:'PPTX_CHART_IMAGE_FALLBACK',severity:'warning'},
        {code:'PPTX_MATH_IMAGE_FALLBACK',severity:'warning'},
        {code:'PPTX_GRADIENT_IMAGE_FALLBACK',severity:'warning'}
    ]}};
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert}),partial=report.files[0].stages.partial;
  assert.equal(partial.placeholderCount,1);assert.deepEqual(partial.imageFallbackDiagnostics,{chart:2,math:1,gradient:1});
  const summary=await fs.readFile(path.join(out,'summary.md'),'utf8');
  assert.match(summary,/표시 상자 1/);assert.match(summary,/차트 그림 대체 진단 2/);assert.match(summary,/수식 그림 대체 진단 1/);assert.match(summary,/그라데이션 도형 그림 대체 진단 1/);
});

test('reports partial losses, recoveries and new diagnostics while strict conversion remains limited',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  let round=0;
  const convert=async(input,output,options)=>{
    if(!options.allowPartial)return {exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{code:'UNSUPPORTED_OBJECT',severity:'error',reasonKey:'PPTX_OBJECT_UNSUPPORTED'}]}};
    const older={code:'PPTX_OBJECT_PLACEHOLDER',severity:'warning',slideNumber:1,objectName:'old'};
    const newer={code:'PPTX_OBJECT_PLACEHOLDER',severity:'warning',slideNumber:2,objectName:'new'};
    const chart={code:'PPTX_CHART_IMAGE_FALLBACK',severity:'warning'};
    const math={code:'PPTX_MATH_IMAGE_FALLBACK',severity:'warning'},gradient={code:'PPTX_GRADIENT_IMAGE_FALLBACK',severity:'warning'};
    await fs.writeFile(output,'<div data-placeholder-marker=""></div>'.repeat(round===0?1:2));
    return {exitCode:0,report:{status:'generated',diagnostics:round===0?[older,chart,math,gradient]:[newer,chart,chart]}};
  };
  const before=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  round=1;
  const after=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(before.files[0].status,'support_limit');assert.equal(after.files[0].status,'support_limit');
  const changes=after.files[0].changes.join('\n');
  assert.match(changes,/부분 변환 표시 상자: 1개 → 2개/);
  assert.match(changes,/부분 변환 차트 그림 대체 진단: 1건 → 2건/);
  assert.match(changes,/부분 변환 수식 그림 대체 진단: 1건 → 0건/);
  assert.match(changes,/부분 변환 그라데이션 도형 그림 대체 진단: 1건 → 0건/);
  assert.match(changes,/새 진단.*"stage":"partial".*"object":"new"/);
  assert.match(changes,/부분 변환에서 더 이상 보고되지 않는 진단.*"object":"old"/);
  const summary=await fs.readFile(path.join(out,'summary.md'),'utf8');
  assert.match(summary,/부분 변환 표시 상자: 1개 → 2개/);assert.doesNotMatch(summary,/확인된 변경 없음/);
});

test('reports partial failure and recovery without treating unavailable loss counts as zero',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  let partialFails=true;
  const convert=async(input,output,options)=>{
    if(!options.allowPartial)return {exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{code:'UNSUPPORTED_OBJECT',severity:'error',reasonKey:'PPTX_OBJECT_UNSUPPORTED'}]}};
    if(partialFails)return {exitCode:1,report:{status:'failed',code:'INPUT_INVALID',diagnostics:[{code:'INPUT_INVALID',severity:'error',reasonKey:'PPTX_XML_INVALID'}]}};
    await fs.writeFile(output,'<div data-placeholder-marker=""></div>');
    return {exitCode:0,report:{status:'generated',diagnostics:[{code:'PPTX_OBJECT_PLACEHOLDER',severity:'warning'}]}};
  };
  await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});partialFails=false;
  const recovered=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const recovery=recovered.files[0].changes.join('\n');
  assert.match(recovery,/부분 변환 상태: execution_error → warning/);
  assert.match(recovery,/부분 변환 표시 상자: 이전 실행에서 측정하지 않아 비교 불가/);
  assert.doesNotMatch(recovery,/표시 상자: 0개 → 1개/);
  partialFails=true;
  const failed=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const failure=failed.files[0].changes.join('\n');
  assert.match(failure,/부분 변환 상태: warning → execution_error/);
  assert.match(failure,/부분 변환 표시 상자: 이번 실행에서 측정하지 않아 비교 불가/);
  assert.match(failure,/새 진단.*"stage":"partial".*"code":"INPUT_INVALID"/);
  assert.doesNotMatch(failure,/표시 상자: 1개 → 0개/);
  assert.doesNotMatch(failure,/더 이상 보고되지 않는 진단/);
});

test('marks missing measurements in older partial reports as unknown',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','fixture');
  const convert=async(input,output,options)=>{
    if(!options.allowPartial)return {exitCode:1,report:{status:'failed',code:'UNSUPPORTED_OBJECT',diagnostics:[{code:'UNSUPPORTED_OBJECT',severity:'error',reasonKey:'PPTX_OBJECT_UNSUPPORTED'}]}};
    await fs.writeFile(output,'<div data-placeholder-marker=""></div>');
    return {exitCode:0,report:{status:'generated',diagnostics:[{code:'PPTX_CHART_IMAGE_FALLBACK',severity:'warning'}]}};
  };
  const first=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const historyFile=path.join(out,'history',`${first.runId}.json`),history=JSON.parse(await fs.readFile(historyFile,'utf8'));
  delete history.files[0].stages.partial.placeholderCount;
  delete history.files[0].stages.partial.imageFallbackDiagnostics;
  await fs.writeFile(historyFile,JSON.stringify(history));
  const after=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  const changes=after.files[0].changes.join('\n');
  assert.match(changes,/부분 변환 표시 상자: 이전 실행에서 측정하지 않아 비교 불가/);
  assert.match(changes,/부분 변환 차트 그림 대체 진단: 이전 실행에서 측정하지 않아 비교 불가/);
  assert.match(changes,/부분 변환 수식 그림 대체 진단: 이전 실행에서 측정하지 않아 비교 불가/);
  assert.match(changes,/부분 변환 그라데이션 도형 그림 대체 진단: 이전 실행에서 측정하지 않아 비교 불가/);
  assert.doesNotMatch(changes,/0(?:개|건) →/);
});

test('timeout retry preserves both attempts and a comparison error does not stop the next file',async t=>{
  const {root,out}=await sandbox(t);await put(root,'a.pptx','first');await put(root,'b.pptx','second');
  let attempts=0;
  const convert=async(input,output,options)=>{
    if(path.basename(output)==='converted.html'&&(await fs.readFile(input,'utf8'))==='first'&&attempts++===0)return {exitCode:1,report:{status:'failed',code:'JOB_TIMEOUT',diagnostics:[]}};
    return fakeConverter()(input,output,options);
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert,compare:async(source)=>{if((await fs.readFile(source,'utf8'))==='first')throw new Error('comparison broke');return {status:'success',findings:[]};}});
  assert.equal(byPath(report,'a.pptx').stages.pptxToHtml.attempts.length,2);
  assert.equal(byPath(report,'a.pptx').stages.pptxToHtml.attempts[0].report.code,'JOB_TIMEOUT');
  assert.equal(byPath(report,'a.pptx').stages.comparison.status,'not_run');
  assert.equal(byPath(report,'b.pptx').status,'success');
});

test('retries a job observer failure after confirmed cleanup',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','content');let attempts=0;
  const convert=async(input,output,options)=>{
    if(path.basename(output)==='converted.html'&&attempts++===0)return {exitCode:1,report:{status:'failed',code:'JOB_OBSERVER_FAILED',diagnostics:[]}};
    return fakeConverter()(input,output,options);
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(report.files[0].stages.pptxToHtml.attempts.length,2);assert.equal(report.files[0].status,'success');
});

for(const changed of ['code','environment'])test(`does not cache results when ${changed} changes during conversion`,async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','content');
  let codeHash='code-before',edge='edge-before',calls=0;
  const adapters={...baseAdapters,getCodeHash:async()=>codeHash,getEnvironment:async()=>({...environment,edge})};
  const convert=fakeConverter(({output})=>{if(path.basename(output)==='converted.html'){calls++;if(changed==='code')codeHash='code-after';else edge='edge-after';}});
  const first=await runCorpus({root,out,mode:'all'},{...adapters,convert});
  assert.equal(first.fingerprintStable,false);assert.equal(first.files[0].cacheEligible,false);
  assert.match(await fs.readFile(path.join(out,'summary.md'),'utf8'),/코드 또는 환경.*변경/);
  codeHash='code-before';edge='edge-before';calls=0;
  const second=await runCorpus({root,out,mode:'changed'},{...adapters,convert:fakeConverter(({output})=>{if(path.basename(output)==='converted.html')calls++;})});
  assert.equal(second.files[0].disposition,'executed');assert.equal(calls,1);
});

test('unconfirmed worker cleanup stops retries and later conversions',async t=>{
  const {root,out}=await sandbox(t);await put(root,'a.pptx','first');await put(root,'b.pptx','second');let calls=0;
  const convert=async()=>{calls++;return {exitCode:1,report:{status:'failed',code:'JOB_CLEANUP_FAILED',diagnostics:[]}};};
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(calls,1);assert.equal(byPath(report,'a.pptx').stages.pptxToHtml.attempts.length,1);
  assert.equal(byPath(report,'b.pptx').status,'not_run');assert.equal(report.executionStopped.reason,'CLEANUP_UNCONFIRMED');
  await assert.rejects(runCorpus({root,out,mode:'changed'},{...baseAdapters,convert:fakeConverter()}),/cleanup/i);
  await fs.unlink(path.join(out,'CLEANUP_REQUIRED.json'));
  const resumed=await runCorpus({root,out,mode:'changed'},{...baseAdapters,convert:fakeConverter()});assert.equal(resumed.files[0].status,'success');
});

test('two runners cannot convert the same corpus output at once',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','data');
  let release,ready;const entered=new Promise(resolve=>{ready=resolve;}),wait=new Promise(resolve=>{release=resolve;});let firstCall=true;
  const convert=fakeConverter(async()=>{if(firstCall){firstCall=false;ready();await wait;}});
  const first=runCorpus({root,out,mode:'all'},{...baseAdapters,convert});await entered;
  try{await assert.rejects(runCorpus({root,out,mode:'all'},{...baseAdapters,convert:fakeConverter()}),/already running/i);}
  finally{release();await first;}
});

test('refuses overlapping, tracked, and escaping paths while allowing an empty corpus',async t=>{
  const {root,out}=await sandbox(t);
  await assert.rejects(runCorpus({root,out:path.join(root,'results')}),/overlap/);
  await assert.rejects(runCorpus({root,out,include:['../outside.pptx']}),/Invalid relative/);
  await assert.rejects(runCorpus({root,out:path.join(path.dirname(script),'unsafe-local-results')}),/ignored directory/);
  const report=await runCorpus({root,out,mode:'all'},baseAdapters);
  assert.equal(report.files.length,0);assert.ok(report.completedAt);
});

test('a crashed conversion blocks resumption until cleanup is confirmed and retains prior results',async t=>{
  const {temp,root,out}=await sandbox(t);await put(root,'a.pptx','first');await put(root,'b.pptx','second');
  const child=path.join(temp,'interrupt.mjs');
  await fs.writeFile(child,`import fs from 'node:fs/promises';import path from 'node:path';import {runCorpus} from ${JSON.stringify(pathToFileURL(script).href)};
const convert=async(input,output)=>{const bytes=await fs.readFile(input);if(bytes.toString()==='second'&&path.basename(output)==='converted.html')process.exit(42);await fs.writeFile(output,bytes);return {exitCode:0,report:{status:'generated',diagnostics:[]}};};
await runCorpus(${JSON.stringify({root,out,mode:'all'})},{environment:${JSON.stringify(environment)},codeHash:'test-code',git:{commit:'test',dirty:false,dirtyHash:'test'},convert,compare:async()=>({status:'success',findings:[]})});`);
  const interrupted=spawnSync(process.execPath,[child],{encoding:'utf8',timeout:120000});assert.equal(interrupted.status,42,interrupted.stderr);
  const saved=JSON.parse(await fs.readFile(path.join(out,'results.json'),'utf8'));
  assert.equal(saved.completedAt,null);assert.deepEqual(saved.files.map(file=>file.relativePath),['a.pptx']);
  await assert.rejects(runCorpus({root,out,mode:'changed'},{...baseAdapters,convert:fakeConverter()}),/cleanup/i);
  // This adapter exited without spawning a child, so there is nothing to clean up.
  await fs.unlink(path.join(out,'CLEANUP_REQUIRED.json'));
  const report=await runCorpus({root,out,mode:'changed'},{...baseAdapters,convert:fakeConverter()});
  assert.equal(byPath(report,'a.pptx').disposition,'reused');assert.equal(byPath(report,'b.pptx').disposition,'executed');
});

test('a killed runner leaves an active-child record that blocks a concurrent restart',async t=>{
  const {temp,root,out}=await sandbox(t);await put(root,'input.pptx','data');
  const childFile=path.join(temp,'active-child.mjs'),readyFile=path.join(temp,'ready.json');
  await fs.writeFile(childFile,`import fs from 'node:fs/promises';import {spawn} from 'node:child_process';import {runCorpus} from ${JSON.stringify(pathToFileURL(script).href)};
const convert=async(input,output,{onSpawn})=>{const before=JSON.parse(await fs.readFile(${JSON.stringify(path.join(out,'CLEANUP_REQUIRED.json'))},'utf8')).state;const worker=spawn(process.execPath,['-e','setInterval(()=>{},1000)'],{detached:true,stdio:'ignore'});worker.unref();await onSpawn(worker.pid);await fs.writeFile(${JSON.stringify(readyFile)},JSON.stringify({pid:worker.pid,before}));await new Promise(()=>setInterval(()=>{},1000));};
await runCorpus(${JSON.stringify({root,out,mode:'all'})},{environment:${JSON.stringify(environment)},codeHash:'test-code',git:{commit:'test',dirty:false,dirtyHash:'test'},convert,compare:async()=>({status:'success',findings:[]})});`);
  const runner=spawn(process.execPath,[childFile],{stdio:'ignore'});let workerPid=null;
  t.after(()=>{try{runner.kill();}catch{}if(workerPid)try{process.kill(workerPid);}catch{}});
  let ready;const deadline=Date.now()+15000;
  while(Date.now()<deadline){
    try{ready=JSON.parse(await fs.readFile(readyFile,'utf8'));break;}catch(error){if(error.code!=='ENOENT')throw error;}
    if(runner.exitCode!==null)throw new Error('Runner exited before recording its active child.');
    await new Promise(resolve=>setTimeout(resolve,50));
  }
  assert.ok(ready,'runner did not start its child in time');workerPid=ready.pid;assert.equal(ready.before,'starting');
  const exited=new Promise(resolve=>runner.once('exit',resolve));runner.kill();await exited;
  assert.doesNotThrow(()=>process.kill(workerPid,0));
  const marker=JSON.parse(await fs.readFile(path.join(out,'CLEANUP_REQUIRED.json'),'utf8'));
  assert.equal(marker.state,'running');assert.equal(marker.processId,workerPid);
  await assert.rejects(runCorpus({root,out,mode:'all'},{...baseAdapters,convert:fakeConverter()}),/cleanup/i);
});

test('records both size-limit stages using the snapshot and generated HTML sizes',async t=>{
  const {root,out}=await sandbox(t);const big=await fs.open(path.join(root,'large.pptx'),'w');await big.truncate(64*1024*1024+1);await big.close();
  await put(root,'small.pptx','small');
  const convert=async(input,output)=>{
    const size=(await fs.stat(input)).size;
    if(size>64*1024*1024)return {exitCode:1,report:{status:'failed',code:'INPUT_LIMIT',diagnostics:[]}};
    if(input.endsWith('.html'))return {exitCode:1,report:{status:'failed',code:'INPUT_LIMIT',diagnostics:[]}};
    const handle=await fs.open(output,'w');await handle.truncate(16*1024*1024+1);await handle.close();
    return {exitCode:0,report:{status:'generated',diagnostics:[]}};
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert});
  assert.equal(byPath(report,'large.pptx').stages.pptxToHtml.limitation,'PPTX_INPUT_SIZE_LIMIT');
  assert.equal(byPath(report,'large.pptx').stages.htmlToPptx.status,'not_run');
  assert.equal(byPath(report,'small.pptx').stages.htmlToPptx.limitation,'HTML_INPUT_SIZE_LIMIT');
  assert.equal(byPath(report,'small.pptx').stages.pptxToHtml.status,'success');
});

test('will not compare a generated PPTX that fails the separate safety conversion',async t=>{
  const {root,out}=await sandbox(t);await put(root,'input.pptx','content');let compared=false;
  const convert=async(input,output,options)=>{
    if(path.basename(output)==='roundtrip-validation.html')return {exitCode:1,report:{status:'failed',code:'INPUT_INVALID',diagnostics:[{severity:'error',code:'INPUT_INVALID',reasonKey:'PPTX_XML_UNSAFE'}]}};
    return fakeConverter()(input,output,options);
  };
  const report=await runCorpus({root,out,mode:'all'},{...baseAdapters,convert,compare:async()=>{compared=true;return {status:'success',findings:[]};}});
  const file=report.files[0];assert.equal(file.stages.pptxToHtml.status,'success');assert.equal(file.stages.htmlToPptx.status,'success');
  assert.equal(file.stages.resultSafety.status,'execution_error');assert.equal(file.stages.comparison.status,'not_run');assert.equal(compared,false);
});

test('the code fingerprint changes for an untracked converter source file',async t=>{
  const {root,out}=await sandbox(t);
  const adapters={...baseAdapters};delete adapters.codeHash;
  const before=await runCorpus({root,out,mode:'all'},adapters);
  const untracked=path.resolve('src',`__corpus_fingerprint_${process.pid}.mjs`);
  t.after(()=>fs.rm(untracked,{force:true}));await fs.writeFile(untracked,'export const synthetic = 1;\n',{flag:'wx'});
  const after=await runCorpus({root,out,mode:'all'},adapters);
  assert.notEqual(before.codeHash,after.codeHash);
});
