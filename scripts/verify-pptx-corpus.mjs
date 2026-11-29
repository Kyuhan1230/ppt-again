#!/usr/bin/env node
import fs from 'node:fs/promises';
import {createReadStream, createWriteStream} from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import {createHash, randomUUID} from 'node:crypto';
import {spawn, spawnSync} from 'node:child_process';
import {Transform} from 'node:stream';
import {pipeline} from 'node:stream/promises';
import {fileURLToPath, pathToFileURL} from 'node:url';
import {parseArgs} from 'node:util';
import {parseHtml} from '../src/html-to-pptx/html-parser.mjs';

const repo=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const converter=path.join(repo,'src','html-to-pptx','cli.mjs');
const MiB=1024*1024;
const completedComparisons=new Set(['success','warning','quality_failure']);
const notRun=reason=>({status:'not_run',reason});
const slash=value=>value.split(path.sep).join('/');
const errorInfo=error=>({code:error?.code??'ERROR',message:String(error?.message??error)});
const stable=value=>JSON.stringify(value);
const digest=value=>createHash('sha256').update(value).digest('hex');

function inside(parent,child){
  const rel=path.relative(parent,child);
  return rel===''||(!path.isAbsolute(rel)&&rel!=='..'&&!rel.startsWith(`..${path.sep}`));
}
async function realDestination(destination){
  let current=path.resolve(destination),suffix=[];
  while(true){
    try{return path.join(await fs.realpath(current),...suffix.reverse());}
    catch(error){if(error.code!=='ENOENT')throw error;const next=path.dirname(current);if(next===current)throw error;suffix.push(path.basename(current));current=next;}
  }
}
function git(args,cwd=repo){
  return spawnSync('git',['-C',cwd,...args],{encoding:'buffer',maxBuffer:64*MiB,windowsHide:true});
}
async function safeLocations(root,out){
  const realRoot=await fs.realpath(root),realOut=await realDestination(out);
  if(!(await fs.stat(realRoot)).isDirectory())throw new Error('The corpus root must be a directory.');
  if(inside(realRoot,realOut)||inside(realOut,realRoot))throw new Error('The corpus root and output directory must not overlap.');
  let existing=realOut;
  while(true){try{if((await fs.stat(existing)).isDirectory())break;}catch(error){if(error.code!=='ENOENT')throw error;}existing=path.dirname(existing);}
  const top=git(['rev-parse','--show-toplevel'],existing);
  if(top.status===0){
    const worktree=await fs.realpath(top.stdout.toString().trim());
    if(inside(worktree,realOut)){
      const rel=path.relative(worktree,realOut);
      const ignored=git(['check-ignore','-q','--',rel],worktree);
      const tracked=git(['ls-files','-z','--',rel],worktree);
      if(ignored.status!==0||tracked.status!==0||tracked.stdout.length)throw new Error('Output inside a Git worktree must be an ignored directory with no tracked files.');
    }
  }
  return {root:realRoot,out:realOut};
}
function normalizeRelative(value){
  if(typeof value!=='string'||!value||path.posix.isAbsolute(value.replaceAll('\\','/'))||path.win32.isAbsolute(value)||/^[a-z]:/i.test(value))throw new Error(`Invalid relative PPTX path: ${value}`);
  const pieces=value.replaceAll('\\','/').split('/');
  if(pieces.some(part=>part==='..'))throw new Error(`Invalid relative PPTX path: ${value}`);
  const result=pieces.filter(part=>part&&part!=='.').join('/');
  if(!result||!result.toLowerCase().endsWith('.pptx'))throw new Error(`Invalid relative PPTX path: ${value}`);
  return result;
}
const pathKey=value=>process.platform==='win32'?value.toLowerCase():value;

async function discover(root){
  const files=[],errors=[];
  async function visit(folder,relative=''){
    let entries;
    try{entries=await fs.readdir(folder,{withFileTypes:true});}
    catch(error){errors.push({relativePath:relative||'.',...errorInfo(error)});return;}
    entries.sort((a,b)=>a.name.localeCompare(b.name,'en'));
    for(const entry of entries){
      const rel=relative?`${relative}/${entry.name}`:entry.name;
      if(entry.isSymbolicLink()){errors.push({relativePath:rel,code:'SYMLINK_SKIPPED',message:'Symbolic links are not followed.'});continue;}
      if(entry.isDirectory())await visit(path.join(folder,entry.name),rel);
      else if(entry.isFile()&&/\.pptx$/i.test(entry.name)&&!entry.name.startsWith('~$'))files.push(rel);
    }
  }
  await visit(root);
  return {files,errors};
}
async function snapshot(input,output){
  const hash=createHash('sha256');let size=0;
  const meter=new Transform({transform(chunk,encoding,callback){hash.update(chunk);size+=chunk.length;callback(null,chunk);}});
  try{await pipeline(createReadStream(input),meter,createWriteStream(output,{flags:'wx'}));}
  catch(error){await fs.unlink(output).catch(()=>{});throw error;}
  return {sha256:hash.digest('hex'),sizeBytes:size};
}
async function walkFiles(base,relative=''){
  let entries;try{entries=await fs.readdir(path.join(base,relative),{withFileTypes:true});}catch(error){if(error.code==='ENOENT')return [];throw error;}
  const result=[];
  for(const entry of entries.sort((a,b)=>a.name.localeCompare(b.name,'en'))){
    const rel=relative?`${relative}/${entry.name}`:entry.name;
    if(entry.isDirectory())result.push(...await walkFiles(base,rel));else if(entry.isFile())result.push(rel);
  }
  return result;
}
async function codeFingerprint(){
  const names=['package.json','package-lock.json','tests/inspect-pptx.mjs','scripts/verify-pptx-corpus.mjs','scripts/pptx-corpus-compare.mjs'];
  for(const dir of ['src','web','assets'])for(const name of await walkFiles(path.join(repo,dir)))names.push(`${dir}/${name}`);
  const hash=createHash('sha256');
  for(const name of names.sort()){
    hash.update(name+'\0');
    try{hash.update(await fs.readFile(path.join(repo,...name.split('/'))));}catch(error){if(error.code!=='ENOENT')throw error;hash.update('<missing>');}
    hash.update('\0');
  }
  return hash.digest('hex');
}
async function gitState(){
  const commit=git(['rev-parse','HEAD']);
  const staged=git(['diff','--binary','--cached','--no-ext-diff']);
  const unstaged=git(['diff','--binary','--no-ext-diff']);
  const names=git(['ls-files','--others','--exclude-standard','-z']);
  const status=git(['status','--porcelain=v1','-z','--untracked-files=all']);
  if([commit,staged,unstaged,names,status].some(result=>result.status!==0))return {commit:null,dirty:null,dirtyHash:null,error:'Git state unavailable'};
  const hash=createHash('sha256').update(staged.stdout).update(unstaged.stdout).update(status.stdout);
  for(const name of names.stdout.toString('utf8').split('\0').filter(Boolean).sort()){
    hash.update(name+'\0');
    try{hash.update(await fs.readFile(path.join(repo,name)));}catch(error){hash.update(`<${error.code??'unreadable'}>`);}
  }
  return {commit:commit.stdout.toString().trim(),dirty:status.stdout.length>0,dirtyHash:hash.digest('hex')};
}
async function fontFingerprint(){
  const directories=process.platform==='win32'?[process.env.WINDIR&&path.join(process.env.WINDIR,'Fonts'),process.env.LOCALAPPDATA&&path.join(process.env.LOCALAPPDATA,'Microsoft','Windows','Fonts')].filter(Boolean):[];
  if(!directories.length)return {status:'not_checked',reason:'Font inventory is only collected on Windows.'};
  const hash=createHash('sha256'),errors=[];let count=0;
  for(const dir of directories){
    let entries;try{entries=await fs.readdir(dir,{withFileTypes:true});}catch(error){if(error.code!=='ENOENT')errors.push(errorInfo(error));continue;}
    for(const entry of entries.filter(item=>item.isFile()).sort((a,b)=>a.name.localeCompare(b.name,'en'))){
      try{const info=await fs.stat(path.join(dir,entry.name));hash.update(`${dir}\0${entry.name}\0${info.size}\0${info.mtimeMs}\0`);count++;}catch(error){errors.push(errorInfo(error));}
    }
  }
  return {status:errors.length?'incomplete':'recorded',hash:hash.digest('hex'),count,errors};
}
function windowsVersions(){
  if(process.platform!=='win32')return {edge:null,office:null,note:'Windows versions are unavailable on this platform.'};
  const script=`$ErrorActionPreference='SilentlyContinue'
$edge=@("\${env:ProgramFiles(x86)}\\Microsoft\\Edge\\Application\\msedge.exe","$env:ProgramFiles\\Microsoft\\Edge\\Application\\msedge.exe","$env:LOCALAPPDATA\\Microsoft\\Edge\\Application\\msedge.exe") | Where-Object {Test-Path -LiteralPath $_} | Select-Object -First 1
$office=@((Get-ItemProperty 'HKLM:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\POWERPNT.EXE').'(default)',(Get-ItemProperty 'HKCU:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\POWERPNT.EXE').'(default)',"$env:ProgramFiles\\Microsoft Office\\root\\Office16\\POWERPNT.EXE","\${env:ProgramFiles(x86)}\\Microsoft Office\\root\\Office16\\POWERPNT.EXE") | Where-Object {$_ -and (Test-Path -LiteralPath $_)} | Select-Object -First 1
@{edge=if($edge){(Get-Item -LiteralPath $edge).VersionInfo.ProductVersion}else{$null};office=if($office){(Get-Item -LiteralPath $office).VersionInfo.ProductVersion}else{$null}} | ConvertTo-Json -Compress`;
  const encoded=Buffer.from(script,'utf16le').toString('base64');
  const result=spawnSync('powershell.exe',['-NoProfile','-NonInteractive','-EncodedCommand',encoded],{encoding:'utf8',timeout:10000,windowsHide:true});
  try{return JSON.parse(result.stdout);}catch{return {edge:null,office:null,note:'Version detection failed.'};}
}
async function environment(){
  return {node:process.version,platform:process.platform,release:os.release(),arch:process.arch,...windowsVersions(),fonts:await fontFingerprint(),settings:{interface:'cli',fontPolicy:'original',allowPartial:false,selector:null}};
}
async function atomicWrite(file,data){
  const temp=`${file}.${randomUUID()}.tmp`;
  await fs.writeFile(temp,data,'utf8');
  try{await fs.rename(temp,file);}catch(error){await fs.unlink(temp).catch(()=>{});throw error;}
}
async function acquireRunLock(out){
  const file=path.join(out,'.verify.lock'),recovery=path.join(out,'.verify.recovery.lock'),token=randomUUID();
  for(let tries=0;tries<2;tries++){
    try{
      const handle=await fs.open(file,'wx');
      try{await handle.writeFile(JSON.stringify({pid:process.pid,host:os.hostname(),token}));}finally{await handle.close();}
      return async()=>{try{const held=JSON.parse(await fs.readFile(file,'utf8'));if(held.token===token)await fs.unlink(file);}catch(error){if(error.code!=='ENOENT')throw error;}};
    }catch(error){if(error.code!=='EEXIST')throw error;}
    let recoveryHandle;
    try{recoveryHandle=await fs.open(recovery,'wx');}catch(error){if(error.code==='EEXIST')throw new Error('Another corpus runner is already running or recovering its lock.');throw error;}
    try{
      let held;try{held=JSON.parse(await fs.readFile(file,'utf8'));}catch(error){if(error.code==='ENOENT')continue;throw new Error('The corpus run lock cannot be verified; inspect it before removing it.');}
      if(held.host!==os.hostname()||!Number.isInteger(held.pid)||held.pid<=0)throw new Error('The corpus run lock cannot be verified; inspect it before removing it.');
      let alive=true;try{process.kill(held.pid,0);}catch(error){if(error.code==='ESRCH')alive=false;else if(error.code!=='EPERM')throw error;}
      if(alive)throw new Error('Another corpus runner is already running for this output.');
      await fs.unlink(file);
    }finally{await recoveryHandle.close();await fs.unlink(recovery).catch(()=>{});}
  }
  throw new Error('Another corpus runner is already running for this output.');
}
function summary(report){
  const differences=report.files.flatMap(f=>(f.changes??[]).map(change=>`- ${f.relativePath}: ${change}`));
  const comparisonAvailable=report.files.some(f=>f.comparedToPrevious);
  const changeLines=[...(!comparisonAvailable?['- 비교할 수 있는 이전 결과가 없어 변경 여부를 비교하지 못했습니다.']:[]),...(differences.length?differences:comparisonAvailable?['- 비교 가능한 이전 결과에서 확인된 변경 없음.']:[])];
  const lines=[`# PPTX 코퍼스 검증`, ``, `- 실행: ${report.startedAt}`, `- 모드: ${report.mode}`, `- 완료: ${report.completedAt??'진행 중'}`, `- Git: ${report.git.commit??'확인 불가'} / 변경 해시: ${report.git.dirtyHash??'확인 불가'}`, `- 환경: Node ${report.environment.node??'확인 불가'}, Edge ${report.environment.edge??'확인 불가'}, Office ${report.environment.office??'확인 불가'}`,...(report.fingerprintStable===false?['- 코드 또는 환경 지문이 실행 중 변경되었거나 확인되지 않아 이 실행의 결과를 캐시하지 않습니다.']:[]),...(report.executionStopped?[`- 후속 변환 중단: ${report.executionStopped.reason} (${report.executionStopped.relativePath}, ${report.executionStopped.stage})`]:[]),``, `## 이전 결과와 달라진 항목`,``, ...changeLines, ``, `## 파일별 결과`,``, `| 파일 | 처리 | 결과 | PPTX → HTML | HTML → PPTX | 구조 비교 | 화면 확인 | 이전 검사 | 주요 진단 |`, `| --- | --- | --- | --- | --- | --- | --- | --- | --- |`];
  const cell=value=>String(value??'').replaceAll('|','\\|').replaceAll('\n',' ');
  for(const f of report.files){
    const failed=['pptxToHtml','htmlToPptx','resultSafety','partial'].map(stage=>f.stages[stage]?.attempts?.at(-1)?.report).find(item=>item?.status==='failed');
    const errors=(failed?.diagnostics??[]).filter(item=>item.severity==='error');
    const deferredChart=item=>item.reasonKey==='PPTX_CHART_IMAGE_BLOCKED',seen=new Set();
    // Report the actual cause along with a deferred chart-rendering result.
    // Keep independent blocking safety errors first.
    const ranked=[...errors.filter(item=>item.blocking&&!deferredChart(item)),...errors.filter(item=>!item.blocking&&!deferredChart(item)),...errors.filter(deferredChart)];
    const details=ranked.filter(item=>{const key=JSON.stringify([item.code,item.reasonKey,item.reason??item.message]);if(seen.has(key))return false;seen.add(key);return true;}).slice(0,3);
    const main=details.length?details.map(item=>[item.code,item.reasonKey,item.reason??item.message].filter(Boolean).join(' / ')).join(' ; '):(failed?.code??'');
    lines.push(`| ${cell(f.relativePath)} | ${cell(f.disposition)} | ${cell(f.status)} | ${cell(f.stages.pptxToHtml.status)} | ${cell(f.stages.htmlToPptx.status)} | ${cell(f.stages.comparison.status)} | ${cell(f.stages.visual.status)} | ${cell(f.previousTestedAt)} | ${cell(main)} |`);
  }
  const partials=report.files.filter(f=>f.stages.partial?.status!=='not_run');
  if(partials.length){
    lines.push('','## 부분 변환','');
    for(const f of partials){
      const p=f.stages.partial,counts=p.imageFallbackDiagnostics,native=p.nativePreservedDiagnostics;
      const detail=counts?`표시 상자 ${p.placeholderCount}개, 차트 그림 대체 진단 ${counts.chart}건, 수식 그림 대체 진단 ${counts.math}건, 그라데이션 도형 그림 대체 진단 ${Number.isSafeInteger(counts.gradient)?`${counts.gradient}건`:'미측정'}${native?`, 편집 정보 보존 차트 ${native.chart}건, 수식 ${native.math}건`:''}`:'결과와 진단을 확인해 주세요.';
      lines.push(`- ${cell(f.relativePath)}: ${cell(p.status)}. ${detail}`);
    }
    lines.push('','그림 대체 건수는 진단 횟수이며, 그림으로만 남은 객체는 개별 편집할 수 없습니다. 편집 정보 보존 항목은 HTML에서 그림으로 표시하고 PPT로 다시 저장할 때 복원합니다. 추가 손실은 별도 검토가 필요합니다.');
  }
  if(report.scanErrors.length){lines.push('','## 읽기 문제','');for(const error of report.scanErrors)lines.push(`- ${error.relativePath}: ${error.code} ${error.message}`);}
  if(report.missingSelections.length){lines.push('','## 찾을 수 없는 선택 파일','');for(const item of report.missingSelections)lines.push(`- ${item}`);}
  lines.push('','화면 비교와 Office 검토는 자동 실행하지 않았습니다. 첫 성공 결과를 승인된 기준으로 자동 채택하지 않습니다.','','로컬 대표 목록: output 폴더의 representatives.json에 {"files":["하위폴더/파일.pptx"]} 형식으로 등록합니다.','');
  return lines.join('\n');
}
async function persist(out,historyFile,report){
  const json=JSON.stringify(report,null,2)+'\n';
  await atomicWrite(historyFile,json);
  await atomicWrite(path.join(out,'results.json'),json);
  await atomicWrite(path.join(out,'summary.md'),summary(report));
}
async function histories(out){
  const dir=path.join(out,'history');let entries;
  try{entries=await fs.readdir(dir);}catch(error){if(error.code==='ENOENT')return [];throw error;}
  const result=[];
  for(const name of entries.filter(name=>name.endsWith('.json')).sort()){
    try{const data=JSON.parse(await fs.readFile(path.join(dir,name),'utf8'));if(Array.isArray(data.files))result.push(data);}catch{/* An incomplete or damaged history is not a reusable result. */}
  }
  return result.sort((a,b)=>String(a.startedAt).localeCompare(String(b.startedAt)));
}
async function representatives(out){
  let parsed;try{parsed=JSON.parse(await fs.readFile(path.join(out,'representatives.json'),'utf8'));}catch(error){if(error.code==='ENOENT')return [];throw new Error(`Cannot read representatives.json: ${error.message}`);}
  const list=Array.isArray(parsed)?parsed:parsed.files;
  if(!Array.isArray(list))throw new Error('representatives.json must contain a files array.');
  return list.map(normalizeRelative);
}
function diagnosticSet(item,stages=['pptxToHtml','htmlToPptx','resultSafety','partial']){
  const all=[];
  for(const stage of stages)for(const attempt of item?.stages?.[stage]?.attempts??[]){
    if(attempt.report?.status==='failed')all.push(JSON.stringify({stage,code:attempt.report.code??null,severity:'error'}));
    for(const d of attempt.report?.diagnostics??[])all.push(JSON.stringify({stage,code:d.code,severity:d.severity,reasonKey:d.reasonKey??null,slide:d.slideNumber??null,object:d.objectName??null,index:d.objectIndex??null,blocking:d.blocking??false}));
  }
  if(stages.includes('resultSafety'))for(const finding of item?.stages?.comparison?.findings??[])all.push(JSON.stringify({code:finding.code,slide:finding.slide??null,source:finding.source??null,result:finding.result??null,severity:finding.severity}));
  return [...new Set(all)];
}
function changes(previous,current){
  if(!previous)return [];
  const good=new Set(['success','warning']);const result=[];
  if(good.has(previous.status)&&!good.has(current.status))result.push(`기존 ${previous.status} → ${current.status}`);
  else if(!good.has(previous.status)&&good.has(current.status))result.push(`복구: ${previous.status} → ${current.status}`);
  else if(previous.status!==current.status)result.push(`결과 변경: ${previous.status} → ${current.status}`);
  const old=new Set(diagnosticSet(previous));for(const item of diagnosticSet(current))if(!old.has(item))result.push(`새 진단 또는 차이: ${item}`);
  const before=previous.stages?.partial,after=current.stages?.partial;
  if(before?.status&&after?.status&&before.status!==after.status)result.push(`부분 변환 상태: ${before.status} → ${after.status}`);
  else if(!before?.status&&after?.status&&after.status!=='not_run')result.push(`부분 변환 상태: 이전 실행에서 기록하지 않아 비교 불가 (이번: ${after.status})`);
  const counts=[
    ['표시 상자',before?.placeholderCount,after?.placeholderCount,'개'],
    ['차트 그림 대체 진단',before?.imageFallbackDiagnostics?.chart,after?.imageFallbackDiagnostics?.chart,'건'],
    ['수식 그림 대체 진단',before?.imageFallbackDiagnostics?.math,after?.imageFallbackDiagnostics?.math,'건'],
    ['편집 정보 보존 차트',before?.nativePreservedDiagnostics?.chart,after?.nativePreservedDiagnostics?.chart,'건'],
    ['편집 정보 보존 수식',before?.nativePreservedDiagnostics?.math,after?.nativePreservedDiagnostics?.math,'건'],
    ['그라데이션 도형 그림 대체 진단',before?.imageFallbackDiagnostics?.gradient,after?.imageFallbackDiagnostics?.gradient,'건'],
  ];
  const measured=value=>Number.isSafeInteger(value)&&value>=0;
  for(const [label,previousCount,currentCount,unit] of counts){
    if(measured(previousCount)&&measured(currentCount)){
      if(previousCount!==currentCount)result.push(`부분 변환 ${label}: ${previousCount}${unit} → ${currentCount}${unit}`);
    }else if(measured(currentCount))result.push(`부분 변환 ${label}: 이전 실행에서 측정하지 않아 비교 불가`);
    else if(measured(previousCount))result.push(`부분 변환 ${label}: 이번 실행에서 측정하지 않아 비교 불가`);
  }
  if(good.has(before?.status)&&good.has(after?.status)){
    const present=new Set(diagnosticSet(current,['partial']));
    for(const item of diagnosticSet(previous,['partial']))if(!present.has(item))result.push(`부분 변환에서 더 이상 보고되지 않는 진단: ${item}`);
  }
  return result;
}
function previousItems(history,sha){
  return history.flatMap(run=>(run.files??[]).filter(file=>file.sha256===sha&&file.disposition==='executed').map(file=>({file,run})));
}
function reusable(item,run){return item?.cacheEligible===true&&run?.fingerprintStable!==false&&completedComparisons.has(item?.stages?.comparison?.status)&&['success','warning','quality_failure'].includes(item.status)&&['success','warning'].includes(item.stages.pptxToHtml?.status)&&['success','warning'].includes(item.stages.htmlToPptx?.status)&&['success','warning'].includes(item.stages.resultSafety?.status);}
function unsupportedOnly(attempt){
  const errors=(attempt.report?.diagnostics??[]).filter(d=>d.severity==='error');
  // Strict mode postpones otherwise validated chart images when another
  // object is unsupported. A partial retry is safe only if every other
  // error is itself a nonblocking representation limitation; the actual
  // converter still performs its full package and chart checks on retry.
  const deferredChart=d=>d.code==='UNSUPPORTED_OBJECT'&&d.blocking===true&&d.reasonKey==='PPTX_CHART_IMAGE_BLOCKED';
  const underlying=errors.filter(d=>!deferredChart(d));
  return attempt.report?.code==='UNSUPPORTED_OBJECT'&&underlying.length>0&&underlying.every(d=>d.code==='UNSUPPORTED_OBJECT'&&!d.blocking&&typeof d.reasonKey==='string'&&!/(INVALID|UNSAFE|EXTERNAL|BLOCKED|VALIDATION|PARSE|LIMIT|MISMATCH|MISSING|TIMEOUT|UNVERIFIED|FAILED)/.test(d.reasonKey));
}
async function countPlaceholders(file){
  const document=parseHtml(await fs.readFile(file,'utf8'));let count=0;
  const visit=node=>{if(node.attrs?.some(attribute=>attribute.name==='data-placeholder-marker'))count++;for(const child of node.childNodes??[])visit(child);};
  visit(document);return count;
}
function classify(attempt,inputBytes,kind){
  if(attempt.exitCode===0&&attempt.report?.status==='generated')return (attempt.report.diagnostics??[]).some(d=>d.severity==='warning')?'warning':'success';
  const code=attempt.report?.code;
  if(code==='INPUT_LIMIT')return 'support_limit';
  if(unsupportedOnly(attempt))return 'support_limit';
  return 'execution_error';
}
function limitation(attempt,inputBytes,kind){
  if(attempt.report?.code==='INPUT_LIMIT')return inputBytes>(kind==='html'?16:64)*MiB?`${kind.toUpperCase()}_INPUT_SIZE_LIMIT`:'INPUT_LIMIT';
  if(unsupportedOnly(attempt))return 'UNSUPPORTED_OBJECT';
  return null;
}
function retryable(attempt){
  return !cleanupUnconfirmed(attempt)&&(['JOB_TIMEOUT','JOB_OBSERVER_FAILED','JOB_FAILED','IO_ERROR','EACCES','EBUSY','ENOENT'].includes(attempt.report?.code)||Boolean(attempt.spawnError));
}
function cleanupUnconfirmed(attempt){return attempt.cleanupUnconfirmed===true||attempt.timedOut===true||attempt.report?.code==='JOB_CLEANUP_FAILED'||Boolean(attempt.signal)||(!attempt.report&&!attempt.spawnError);}
async function executeConverter(input,output,{allowPartial=false,onSpawn=async()=>{}}={}){
  const args=[converter,'convert',input,'--output',output,'--json',...(allowPartial?['--allow-partial']:[])];
  const logBase=`${output}.${randomUUID()}`,stdoutPath=`${logBase}.stdout.log`,stderrPath=`${logBase}.stderr.log`;
  const stdoutHandle=await fs.open(stdoutPath,'wx'),stderrHandle=await fs.open(stderrPath,'wx');
  let child,outcomePromise,timer;
  try{
    child=spawn(process.execPath,args,{cwd:repo,windowsHide:true,detached:true,stdio:['ignore',stdoutHandle.fd,stderrHandle.fd]});
    outcomePromise=new Promise(resolve=>{
    let done=false,spawnError=null;
    const finish=value=>{if(done)return;done=true;clearTimeout(timer);resolve(value);};
    child.on('error',error=>{spawnError=errorInfo(error);});
    child.on('close',(exitCode,signal)=>finish({exitCode,signal,spawnError,timedOut:false}));
    // Each CLI invocation may perform two 180-second jobs. Do not kill only
    // the Windows parent: doing so could orphan its worker or browser.
    timer=setTimeout(()=>{child.unref();finish({exitCode:null,signal:null,spawnError,timedOut:true,cleanupUnconfirmed:true,processId:child.pid});},420000);
    });
    if(child.pid)await onSpawn(child.pid);
  }catch(error){
    if(child){child.unref();timer?.unref();error.cleanupUnconfirmed=true;error.processId=child.pid??null;}
    throw error;
  }finally{await stdoutHandle.close();await stderrHandle.close();}
  const outcome=await outcomePromise;
  const [stdout,stderr]=await Promise.all([fs.readFile(stdoutPath,'utf8'),fs.readFile(stderrPath,'utf8')]);
  let report;try{report=JSON.parse(stdout.trim());}catch{report=null;}
  return {...outcome,stdout,stderr,stdoutPath,stderrPath,report};
}
async function attemptStage(convert,input,output,kind,extra={}){
  const inputBytes=(await fs.stat(input)).size,attempts=[];
  for(let i=0;i<2;i++){
    const started=Date.now();let raw;
    try{raw=await convert(input,output,extra);}catch(error){raw={exitCode:null,signal:null,report:null,spawnError:errorInfo(error)};}
    let outputBytes=null;try{outputBytes=(await fs.stat(output)).size;}catch(error){if(error.code!=='ENOENT')throw error;}
    const attempt={...raw,durationMs:Date.now()-started,inputBytes,outputBytes};attempts.push(attempt);
    if(i===0&&retryable(attempt)){
      if(outputBytes!==null){await fs.rename(output,`${output}.attempt-1`);}
      continue;
    }
    break;
  }
  const last=attempts.at(-1),status=classify(last,inputBytes,kind);
  return {status,limitation:limitation(last,inputBytes,kind),attempts};
}
async function defaultCompare(source,result){
  const {comparePptx}=await import('./pptx-corpus-compare.mjs');
  return comparePptx(source,result);
}
function newStages(){return {pptxToHtml:notRun('입력 스냅샷을 기다리는 중'),htmlToPptx:notRun('1단계 미완료'),resultSafety:notRun('2단계 미완료'),comparison:notRun('안전 검증 미완료'),visual:notRun('Office 화면 검토를 자동 실행하지 않음'),partial:notRun('기본 변환 미완료')};}

export async function runCorpus(options,adapters={}){
  if(!options?.root||!options?.out)throw new Error('--root and --out are required.');
  const mode=options.mode??'changed';if(!['changed','smoke','all'].includes(mode))throw new Error('--mode must be changed, smoke, or all.');
  const include=(options.include??[]).map(normalizeRelative);
  const {root,out}=await safeLocations(options.root,options.out);
  await fs.mkdir(path.join(out,'runs'),{recursive:true});await fs.mkdir(path.join(out,'history'),{recursive:true});
  const release=await acquireRunLock(out);
  try{
  const cleanupMarker=path.join(out,'CLEANUP_REQUIRED.json');
  try{await fs.access(cleanupMarker);throw new Error(`A previous process cleanup is unconfirmed. Inspect it and remove ${cleanupMarker} only after cleanup is verified.`);}catch(error){if(error.code!=='ENOENT')throw error;}
  const selected=[...include,...await representatives(out)];
  const prior=await histories(out),runId=`${new Date().toISOString().replaceAll(':','-')}-${randomUUID()}`;
  const work=path.join(out,'runs',runId);await fs.mkdir(work,{recursive:true});
  const getEnvironment=adapters.getEnvironment??(adapters.environment===undefined?environment:async()=>adapters.environment);
  const getCodeHash=adapters.getCodeHash??(adapters.codeHash===undefined?codeFingerprint:async()=>adapters.codeHash);
  const env=await getEnvironment(),codeHash=await getCodeHash(),gitInfo=adapters.git??await gitState();
  const envHash=digest(stable(env)),historyFile=path.join(out,'history',`${runId}.json`),initialFingerprint={codeHash,environmentHash:envHash};
  const fingerprint=async()=>{try{return {codeHash:await getCodeHash(),environmentHash:digest(stable(await getEnvironment()))};}catch(error){return {codeHash:null,environmentHash:null,error:errorInfo(error)};}};
  const matchesInitial=current=>current.codeHash===codeHash&&current.environmentHash===envHash;
  const report={version:1,runId,startedAt:new Date().toISOString(),completedAt:null,root,out,mode,include,environment:env,environmentHash:envHash,codeHash,fingerprintStable:null,finalFingerprint:null,git:gitInfo,executionStopped:null,scanErrors:[],missingSelections:[],files:[]};
  const found=await discover(root);report.scanErrors=found.errors;
  const keys=new Set(found.files.map(pathKey));report.missingSelections=selected.filter(item=>!keys.has(pathKey(item)));
  await persist(out,historyFile,report);
  const selectedKeys=new Set(selected.map(pathKey)),baseConvert=adapters.convert??executeConverter,compare=adapters.compare??defaultCompare;
  const convert=async(input,output,extra)=>{
    const active={state:'starting',reason:'CONVERSION_IN_PROGRESS',runId,processId:null,input,output,recordedAt:new Date().toISOString(),instruction:'Verify all owned processes have ended before removing this marker and rerunning.'};
    await atomicWrite(cleanupMarker,JSON.stringify(active,null,2)+'\n');
    try{
      const raw=await baseConvert(input,output,{...extra,onSpawn:async pid=>{active.state='running';active.processId=pid;await atomicWrite(cleanupMarker,JSON.stringify(active,null,2)+'\n');}});
      if(!cleanupUnconfirmed(raw))await fs.unlink(cleanupMarker);
      return raw;
    }catch(error){return {exitCode:null,signal:null,report:null,spawnError:errorInfo(error),cleanupUnconfirmed:true,processId:error.processId??active.processId??null};}
  };
  for(let index=0;index<found.files.length;index++){
    const relativePath=found.files[index],folder=path.join(work,String(index+1).padStart(4,'0'));await fs.mkdir(folder);
    const source=path.join(folder,'source.pptx'),html=path.join(folder,'converted.html'),result=path.join(folder,'roundtrip.pptx'),validation=path.join(folder,'roundtrip-validation.html'),partial=path.join(folder,'partial.html');
    const file={relativePath,sizeBytes:null,sha256:null,disposition:'executed',status:'execution_error',testedAt:null,previousTestedAt:null,changes:[],artifacts:{source,html:null,pptx:null,partialHtml:null},stages:newStages()};
    try{
      Object.assign(file,await snapshot(path.join(root,...relativePath.split('/')),source));
      file.fingerprintBefore=await fingerprint();
      const matches=previousItems([...prior,report],file.sha256),latest=matches.at(-1),comparable=matches.filter(item=>item.run.environmentHash===envHash).at(-1),sameSetup=matches.filter(item=>item.run.environmentHash===envHash&&item.run.codeHash===codeHash).at(-1),cached=matchesInitial(file.fingerprintBefore)&&reusable(sameSetup?.file,sameSetup?.run)?sameSetup:null;
      file.comparedToPrevious=matches.some(item=>item.run.runId!==runId&&item.run.environmentHash===envHash);
      const selectedForSmoke=selectedKeys.has(pathKey(relativePath))||!reusable(latest?.file,latest?.run);
      if(report.executionStopped){
        file.disposition='not_run';file.status='not_run';file.previousTestedAt=latest?.file.testedAt??null;
        for(const stage of Object.keys(file.stages))file.stages[stage]=notRun('이전 변환의 프로세스 정리를 확인하지 못해 중단');
      }else if(mode==='smoke'&&!selectedForSmoke){
        file.disposition='skipped';file.status='not_run';file.previousTestedAt=latest?.file.testedAt??null;file.stages=newStages();
        for(const stage of Object.keys(file.stages))file.stages[stage]=notRun('이번 smoke 실행에서 생략');
      }else if(mode==='changed'&&cached){
        file.disposition='reused';file.status=cached.file.status;file.testedAt=cached.file.testedAt;file.previousTestedAt=cached.file.testedAt;
        file.reusedFrom={runId:cached.run.runId,relativePath:cached.file.relativePath};file.stages=cached.file.stages;file.artifacts=cached.file.artifacts;
      }else{
        file.testedAt=new Date().toISOString();file.previousTestedAt=comparable?.file.testedAt??latest?.file.testedAt??null;
        file.stages.pptxToHtml=await attemptStage(convert,source,html,'pptx');
        if(['success','warning'].includes(file.stages.pptxToHtml.status)){
          file.artifacts.html=html;file.stages.htmlToPptx=await attemptStage(convert,html,result,'html');
          if(['success','warning'].includes(file.stages.htmlToPptx.status)){
            file.artifacts.pptx=result;file.stages.resultSafety=await attemptStage(convert,result,validation,'pptx');
            if(['success','warning'].includes(file.stages.resultSafety.status)){
              try{const comparison=await compare(source,result);file.stages.comparison=completedComparisons.has(comparison?.status)||comparison?.status==='not_run'?comparison:notRun('비교기가 유효하지 않은 상태를 반환함');}
              catch(error){file.stages.comparison={...notRun('구조 비교 오류'),error:errorInfo(error)};}
            }
          }
        }else if(file.stages.pptxToHtml.limitation==='UNSUPPORTED_OBJECT'){
          file.stages.partial=await attemptStage(convert,source,partial,'pptx',{allowPartial:true});
          if(['success','warning'].includes(file.stages.partial.status)){
            file.artifacts.partialHtml=partial;
            const diagnostics=file.stages.partial.attempts.at(-1).report?.diagnostics??[];
            file.stages.partial.placeholderCount=await countPlaceholders(partial);
            file.stages.partial.lossCount=file.stages.partial.placeholderCount;
            file.stages.partial.lossDiagnosticsCount=diagnostics.filter(d=>d.code==='PPTX_OBJECT_PLACEHOLDER').length;
            file.stages.partial.imageFallbackDiagnostics={chart:diagnostics.filter(d=>d.code==='PPTX_CHART_IMAGE_FALLBACK').length,math:diagnostics.filter(d=>d.code==='PPTX_MATH_IMAGE_FALLBACK').length,gradient:diagnostics.filter(d=>d.code==='PPTX_GRADIENT_IMAGE_FALLBACK').length};
            file.stages.partial.nativePreservedDiagnostics={chart:diagnostics.filter(d=>d.code==='PPTX_CHART_NATIVE_PRESERVED').length,math:diagnostics.filter(d=>d.code==='PPTX_EQUATION_NATIVE_PRESERVED').length};
            file.stages.partial.lossCountBasis='Objects represented by placeholder boxes; additional loss has not been measured';
          }
        }
        const stages=file.stages;
        if(stages.pptxToHtml.status==='support_limit'||stages.htmlToPptx.status==='support_limit'||stages.resultSafety.status==='support_limit')file.status='support_limit';
        else if(!['success','warning'].includes(stages.pptxToHtml.status)||!['success','warning'].includes(stages.htmlToPptx.status)||!['success','warning'].includes(stages.resultSafety.status)||!completedComparisons.has(stages.comparison.status))file.status='execution_error';
        else if(stages.comparison.status==='quality_failure')file.status='quality_failure';
        else if([stages.pptxToHtml.status,stages.htmlToPptx.status,stages.resultSafety.status,stages.comparison.status].includes('warning'))file.status='warning';
        else file.status='success';
        file.changes=changes(comparable?.file,file);
        file.fingerprintAfter=await fingerprint();
        file.cacheEligible=matchesInitial(file.fingerprintBefore)&&matchesInitial(file.fingerprintAfter);
        if(!file.cacheEligible)file.changes.push('코드 또는 환경 지문이 변환 중 변경되었거나 확인되지 않아 캐시에서 제외');
      }
    }catch(error){file.inputError=errorInfo(error);file.stages.pptxToHtml=notRun('입력 스냅샷 또는 파일 처리 오류');}
    if(!report.executionStopped){
      for(const [stage,value] of Object.entries(file.stages)){
        const attempt=value.attempts?.find(cleanupUnconfirmed);
        if(attempt){
          report.executionStopped={reason:'CLEANUP_UNCONFIRMED',relativePath,stage,processId:attempt.processId??null};
          await atomicWrite(cleanupMarker,JSON.stringify({state:'cleanup_unconfirmed',...report.executionStopped,runId,recordedAt:new Date().toISOString(),instruction:'Verify all owned processes have ended before removing this marker and rerunning.'},null,2)+'\n');
          break;
        }
      }
    }
    report.files.push(file);await persist(out,historyFile,report);
  }
  report.finalFingerprint=await fingerprint();
  report.fingerprintStable=matchesInitial(report.finalFingerprint)&&report.files.every(file=>file.disposition!=='executed'||file.cacheEligible!==false);
  report.completedAt=new Date().toISOString();await persist(out,historyFile,report);
  return report;
  }finally{await release();}
}

export function hasCorpusFailures(report){
  return Boolean(report.executionStopped||report.scanErrors?.length||report.missingSelections?.length||
    report.files?.some(file=>['execution_error','quality_failure','support_limit'].includes(file.status)));
}

async function main(){
  const {values,positionals}=parseArgs({allowPositionals:true,options:{root:{type:'string'},out:{type:'string'},mode:{type:'string'},include:{type:'string',multiple:true},'fail-on-error':{type:'boolean'},help:{type:'boolean'}}});
  if(values.help){console.log('Usage: node scripts/verify-pptx-corpus.mjs --root <folder> --out <local folder> --mode changed|smoke|all [--include <relative.pptx> ...] [--fail-on-error]');return;}
  if(positionals.length)throw new Error('Unexpected positional arguments.');
  const result=await runCorpus({root:values.root,out:values.out,mode:values.mode,include:values.include});
  console.log(`Wrote ${result.files.length} file result(s) to ${result.out}`);
  if(result.executionStopped||values['fail-on-error']&&hasCorpusFailures(result))process.exitCode=1;
}
if(process.argv[1]&&import.meta.url===pathToFileURL(path.resolve(process.argv[1])).href)main().catch(error=>{console.error(error.message);process.exitCode=1;});
