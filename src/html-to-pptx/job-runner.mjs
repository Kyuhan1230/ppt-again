import {fork,execFile} from 'node:child_process';
import {promisify} from 'node:util';
import fs from 'node:fs/promises';
import {validSizePolicy} from './size-policy-input.mjs';
import {HTML_INPUT_MAX_BYTES} from './input-limits.mjs';
const execute=promisify(execFile),MiB=1024*1024;
const operations=new Set(['analyze-html','inspect-html','verify-html-selection','analyze-html-selection','analyze-pptx','export-pptx','read-pptx','export-html','inspect-chart','edit-chart']);
// The observed worker and browser memory budget is 2 GiB; sampling can
// briefly overshoot it and is not an OS-enforced memory cap.
export const conversionLimits=Object.freeze({timeoutMs:180000,oldSpaceMb:512,maxRssBytes:2048*MiB,rssIntervalMs:1000,closeGraceMs:1000});
let active=0;
const failure=(code,statusCode=400,cause)=>Object.assign(new Error(code,{cause}),{code,statusCode});

// These checks run before fork. No input can select a program, handler or limits.
function validateInput(operation,input){
  if(!operations.has(operation))throw failure('INPUT_INVALID');
  if(operation==='inspect-chart'||operation==='edit-chart'){
    if(!input||typeof input.html!=='string'||typeof input.slideId!=='string'||!input.slideId||input.slideId.length>512||typeof input.nodeId!=='string'||!input.nodeId||input.nodeId.length>512)throw failure('INPUT_INVALID');
    if(Buffer.byteLength(input.html)>HTML_INPUT_MAX_BYTES)throw failure('INPUT_LIMIT',413);
    if(operation==='edit-chart'&&(!Array.isArray(input.edits)||input.edits.length>10000||typeof input.expectedFingerprint!=='string'||input.expectedFingerprint.length!==64||!input.geometry||typeof input.geometry!=='object'))throw failure('INPUT_INVALID');
  }else if(operation==='analyze-html'||operation==='inspect-html'||operation==='verify-html-selection'||operation==='analyze-html-selection'){
    if(!input||typeof input.html!=='string'||!Array.isArray(input.assets??[])||input.capturePreview!==undefined&&typeof input.capturePreview!=='boolean')throw failure('INPUT_INVALID');
    if(input.pageMode!==undefined&&(operation!=='analyze-html'||input.pageMode!=='paginate'||input.slideSelector!=null||
      input.snapshotId!==undefined||input.choiceId!==undefined))throw failure('INPUT_INVALID');
    if(input.sizePolicy!==undefined&&!validSizePolicy(input.sizePolicy))throw failure('INPUT_INVALID');
    if(input.viewport!==undefined&&(!input.viewport||typeof input.viewport!=='object'||Array.isArray(input.viewport)||Object.keys(input.viewport).some(key=>!['width','height'].includes(key))||!Number.isSafeInteger(input.viewport.width)||!Number.isSafeInteger(input.viewport.height)||input.viewport.width<1||input.viewport.height<1||input.viewport.width>8192||input.viewport.height>8192))throw failure('INPUT_INVALID');
    if(operation!=='analyze-html'||input.pageMode==='paginate'){
      const allowed=new Set(['html','assets','slideSelector','allowTableOverlay','capturePreview','viewport','sizePolicy',
        ...(['verify-html-selection','analyze-html-selection'].includes(operation)?['snapshotId','choiceId']:[]),
        ...(input.pageMode==='paginate'?['pageMode']:[])]);
      if(Object.keys(input).some(key=>!allowed.has(key))||(input.assets??[]).length>4096)throw failure('INPUT_INVALID');
      if(input.slideSelector!==undefined&&input.slideSelector!==null&&(typeof input.slideSelector!=='string'||input.slideSelector.length>4096))throw failure('INPUT_INVALID');
      if(input.allowTableOverlay!==undefined&&typeof input.allowTableOverlay!=='boolean')throw failure('INPUT_INVALID');
    }
    if(['verify-html-selection','analyze-html-selection'].includes(operation)&&(typeof input.snapshotId!=='string'||input.snapshotId.length>128||typeof input.choiceId!=='string'||input.choiceId.length>128))throw failure('INPUT_INVALID');
    if(Buffer.byteLength(input.html)>HTML_INPUT_MAX_BYTES)throw failure('INPUT_LIMIT',413);
    let total=0;
    for(const asset of input.assets??[]){
      if(!asset||!(asset.bytes instanceof Uint8Array))throw failure('INPUT_INVALID');
      if((operation!=='analyze-html'||input.pageMode==='paginate')&&(Object.keys(asset).some(key=>!['path','mime','bytes'].includes(key))||typeof asset.path!=='string'||asset.path.length>4096||asset.mime!==undefined&&(typeof asset.mime!=='string'||asset.mime.length>128)))throw failure('INPUT_INVALID');
      if(asset.bytes.byteLength>16*MiB||(total+=asset.bytes.byteLength)>64*MiB)throw failure('INPUT_LIMIT',413);
    }
  }else if(operation==='read-pptx'||operation==='analyze-pptx'){
    const bytes=input instanceof Uint8Array?input:input?.bytes,options=input instanceof Uint8Array?{}:input?.options;
    if(!(bytes instanceof Uint8Array)||!options||typeof options!=='object'||Array.isArray(options)||Object.keys(options).some(k=>!['fontPolicy','allowPartial'].includes(k))||options.fontPolicy!==undefined&&!['original','malgun-gothic','pretendard'].includes(options.fontPolicy)||options.allowPartial!==undefined&&typeof options.allowPartial!=='boolean')throw failure('INPUT_INVALID');
    if(!(input instanceof Uint8Array)&&Object.keys(input).some(k=>!['bytes','options'].includes(k)))throw failure('INPUT_INVALID');
    if(bytes.byteLength>64*MiB)throw failure('INPUT_LIMIT',413);
    if(operation==='analyze-pptx'&&(bytes.byteLength<22||bytes[0]!==0x50||bytes[1]!==0x4b||bytes[2]!==3||bytes[3]!==4))throw failure('INPUT_INVALID');
  }else{
    const model=operation==='export-pptx'?input?.model:input;
    if(!model||!Array.isArray(model.slides))throw failure('INPUT_INVALID');
    if(model.slides.length>200||model.slides.some(slide=>slide.nodes?.length>10000)||model.slides.reduce((n,slide)=>n+(slide.nodes?.length??0),0)>100000)throw failure('INPUT_LIMIT',413);
    let total=0;for(const asset of model.assets??[]){if(!(asset.bytes instanceof Uint8Array))throw failure('INPUT_INVALID');if(asset.bytes.length>16*MiB||(total+=asset.bytes.length)>64*MiB)throw failure('INPUT_LIMIT',413);}
  }
}

// Query only the four fields required to verify ownership and measure RSS.
const windowsCensus=`$ErrorActionPreference='Stop'
try {
  $rows=@(Get-CimInstance Win32_Process -Property ProcessId,ParentProcessId,WorkingSetSize,CreationDate |
    Select-Object @{n='pid';e={[int]$_.ProcessId}},@{n='parent';e={[int]$_.ParentProcessId}},
      @{n='rss';e={if($null -ne $_.WorkingSetSize){[long]$_.WorkingSetSize}}},
      @{n='created';e={if($null -ne $_.CreationDate){$_.CreationDate.ToFileTimeUtc().ToString()}}})
  ConvertTo-Json -InputObject $rows -Compress
} catch {
  if($_.CategoryInfo.Category -eq 'PermissionDenied' -or $_.Exception -is [UnauthorizedAccessException]){exit 5}
  exit 1
}`;

const WINDOWS_CENSUS_TIMEOUT_MS = 5000;
// A busy Windows host can take longer to enumerate the running browser tree.
// Keep one bounded active query, and cancel if identity or RSS is still unknown.
const WINDOWS_ACTIVE_CENSUS_TIMEOUT_MS = 8000;

async function processRows(windowsTimeoutMs=WINDOWS_CENSUS_TIMEOUT_MS){
  if(process.platform==='win32'){
    const {stdout}=await execute('powershell.exe',['-NoProfile','-NonInteractive','-Command',windowsCensus],{windowsHide:true,timeout:windowsTimeoutMs,maxBuffer:1024*1024});
    const rows=JSON.parse(stdout);
    if(!Array.isArray(rows)||!rows.length||rows.some(row=>!Number.isInteger(row?.pid)||!Number.isInteger(row.parent)||row.created!==null&&(typeof row.created!=='string'||!/^\d{1,20}$/.test(row.created))))throw failure('OBSERVER_QUERY_FAILED',500);
    return rows;
  }
  const {stdout}=await execute('ps',['-eo','pid=,ppid=,rss='],{timeout:5000,maxBuffer:1024*1024});
  return Promise.all(stdout.trim().split('\n').map(async line=>{const [pid,parent,rss]=line.trim().split(/\s+/).map(Number);const stat=await fs.readFile(`/proc/${pid}/stat`,'utf8').catch(()=>null);return {pid,parent,rss:rss*1024,created:stat?.slice(stat.lastIndexOf(')')+2).split(' ')[19]};}));
}

async function processTree(owned,initialPid=null,windowsTimeoutMs){
  const rows=await processRows(windowsTimeoutMs);
  if(initialPid){const worker=rows.find(row=>row.pid===initialPid);if(!worker?.created)throw failure('OBSERVER_IDENTITY_UNAVAILABLE',500);owned.set(worker.pid,worker.created);}
  if(rows.some(row=>owned.has(row.pid)&&!row.created))throw failure('OBSERVER_IDENTITY_UNAVAILABLE',500);
  const ids=new Set(rows.filter(row=>row.created&&owned.get(row.pid)===row.created).map(row=>row.pid));
  const byPid=new Map(rows.map(row=>[row.pid,row]));
  let changed=true;while(changed){changed=false;for(const row of rows)if(ids.has(row.parent)&&!ids.has(row.pid)){if(!row.created)throw failure('OBSERVER_IDENTITY_UNAVAILABLE',500);if(BigInt(row.created)>=BigInt(byPid.get(row.parent).created)){ids.add(row.pid);changed=true;}}}
  const selected=rows.filter(row=>ids.has(row.pid)&&row.created);
  for(const row of selected)owned.set(row.pid,row.created);
  return selected;
}

async function windowsTreeExited(owned,browserPid){
  const rows=await processRows();
  return !rows.some(({pid,parent,created})=>
    owned.has(pid)&&(!created||owned.get(pid)===created)||
    (pid===browserPid||parent===browserPid)&&!owned.has(browserPid)||
    owned.has(parent)&&(!created||BigInt(created)>=BigInt(owned.get(parent))));
}

function observerCause(error){
  if(error.killed===true&&error.signal==='SIGTERM'&&error.code==null)return failure('OBSERVER_TIMEOUT',500,error);
  if(error.code==='EACCES'||error.code==='EPERM'||process.platform==='win32'&&error.code===5)return failure('OBSERVER_ACCESS_DENIED',500,error);
  return error;
}

async function terminateOwned(child,owned){
  if(!owned.size){if(child.exitCode===null&&child.signalCode===null)child.kill('SIGKILL');return;}
  // If the observer failed, retain the previously verified identities. The
  // termination command still verifies them before it opens any PID tree.
  await processTree(owned).catch(()=>{});
  if(process.platform==='win32'){
    // Hold verified process handles through termination and the final child
    // census. Never let taskkill /T expand a numeric PID into an unverified tree.
    const identities=[...owned].map(([pid,created])=>`${pid}:${created}`).join(',');
    const script=`$ErrorActionPreference='Stop';$targets=@{}
function Add-Owned([int]$taskId,[long]$created){
  try{$p=Get-Process -Id $taskId -ErrorAction Stop;$handle=$p.Handle;$ticks=$p.StartTime.ToFileTimeUtc();$ticks=$ticks-($ticks%10)
    if($ticks -eq $created){$targets[$taskId]=@{process=$p;created=$ticks};return $true};$p.Dispose()
  }catch{$row=Get-CimInstance Win32_Process -Filter "ProcessId = $taskId" -ErrorAction SilentlyContinue;if($row -and $row.CreationDate.ToFileTimeUtc() -eq $created){throw 'Worker identity check failed'}};return $false
}
$activeAtStart=@{}
foreach($row in Get-CimInstance Win32_Process){$activeAtStart[[int]$row.ProcessId]=$true}
foreach($entry in '${identities}'.Split(',')){if($entry){$parts=$entry.Split(':');if($activeAtStart.ContainsKey([int]$parts[0])){$null=Add-Owned ([int]$parts[0]) ([long]$parts[1])}}}
try{
  for($pass=0;$pass -lt 4;$pass++){
    foreach($target in @($targets.Values)){$p=$target.process;if(!$p.HasExited){try{$p.Kill()}catch{if(!$p.HasExited){throw}};if(!$p.WaitForExit(5000)){throw 'Worker cleanup failed'}}}
    $added=$false
    $rows=@(Get-CimInstance Win32_Process);$parents=@{}
    foreach($row in $rows){$parents[[int]$row.ProcessId]=$row}
    foreach($row in $rows){
      $parent=[int]$row.ParentProcessId;$taskId=[int]$row.ProcessId
      if($targets.ContainsKey($parent) -and !$targets.ContainsKey($taskId)){
        $parentRow=$parents[$parent]
        if(!$parentRow -or $parentRow.CreationDate.ToFileTimeUtc() -ne $targets[$parent].created){throw 'Worker child ownership could not be verified'}
        $created=$row.CreationDate.ToFileTimeUtc()
        if($created -ge $targets[$parent].created){if(Add-Owned $taskId $created){$added=$true}}
      }
    }
    if(!$added){break}
  }
  if($added){throw 'Worker cleanup incomplete'}
}finally{foreach($target in $targets.Values){$target.process.Dispose()}}
exit 0`;
    await execute('powershell.exe',['-NoProfile','-NonInteractive','-Command',script],{windowsHide:true,timeout:10000,maxBuffer:65536});
  }else{
    const rows=await processTree(owned);
    for(const row of rows.reverse())try{process.kill(row.pid,'SIGKILL');}catch{}
  }
}

export async function runConversion({input,operation,signal,limits={}}={}){
  const started=Date.now(),resourceUsage={workerPid:null,browserPid:null,peakRssBytes:null,rssSamples:0,elapsedMs:0,terminationMs:0,forcedTermination:false,ownedPids:[]};
  let config;
  try{
    validateInput(operation,input);
    config={...conversionLimits,...limits};
    for(const value of Object.values(config))if(!Number.isSafeInteger(value)||value<=0)throw failure('INPUT_INVALID');
    if(signal?.aborted)throw failure('JOB_CANCELLED',409);
    if(active>=2)throw failure('JOB_BUSY',429);
  }catch(error){throw Object.assign(error,{resourceUsage});}
  active++;let retainSlotUntilClose=false;
  try{return await new Promise((resolve,reject)=>{
    const child=fork(new URL('./conversion-worker.mjs',import.meta.url),[],{serialization:'advanced',stdio:['ignore','ignore','pipe','ipc'],execArgv:[`--max-old-space-size=${config.oldSpaceMb}`],windowsHide:true,detached:process.platform!=='win32'});
    resourceUsage.workerPid=child.pid??null;
    let result=null,error=null,stoppedAt=null,grace=null,sampling=null,finishing=false,force=null,failSafe=null,observerError=null,workerStderr='';
    child.stderr?.setEncoding('utf8');child.stderr?.on('data',chunk=>{workerStderr=(workerStderr+chunk).slice(-16384);});
    const owned=new Map();
    const stop=(reason)=>{
      if(finishing||stoppedAt!==null)return;
      error=reason;stoppedAt=Date.now();
      if(child.connected)child.send({type:'cancel'},()=>{});
      grace=setTimeout(()=>{
        resourceUsage.forcedTermination=true;
        force=terminateOwned(child,owned).then(async()=>{
          if(child.exitCode===null&&child.signalCode===null)await new Promise(resolve=>{
            const done=()=>{clearTimeout(timer);child.off('exit',done);resolve();};
            const timer=setTimeout(done,1000);child.once('exit',done);
          });
          if(child.exitCode===null&&child.signalCode===null)throw new Error('Worker exit unconfirmed');
        }).catch(cause=>{
          error=failure('JOB_CLEANUP_FAILED',500,error??cause);
          // ChildProcess owns a process handle; this fallback targets only our worker.
          try{if(child.exitCode===null&&child.signalCode===null)child.kill('SIGKILL');}catch{}
        }).then(()=>{
          failSafe=setTimeout(()=>{
            if(finishing)return;
            clearTimeout(timeout);clearInterval(observer);signal?.removeEventListener('abort',abort);
            error=failure('JOB_CLEANUP_FAILED',500,error);
            retainSlotUntilClose=true;resourceUsage.elapsedMs=Date.now()-started;resourceUsage.terminationMs=Date.now()-stoppedAt;
            reject(Object.assign(error,{resourceUsage}));
          },2000);
        });
      },config.closeGraceMs);
    };
    const abort=()=>stop(failure('JOB_CANCELLED',409));
    const sample=(initial=false)=>{
      if(sampling||finishing)return;
      const observe=()=>processTree(owned,initial?child.pid:null,initial?WINDOWS_CENSUS_TIMEOUT_MS:WINDOWS_ACTIVE_CENSUS_TIMEOUT_MS).catch(cause=>{throw observerCause(cause);});
      sampling=observe().catch(error=>{
        // Before the worker receives input, one timed-out census can be retried safely.
        if(initial&&error.code==='OBSERVER_TIMEOUT'&&stoppedAt===null&&!finishing)return observe();
        throw error;
      }).then(rows=>{
        if(rows.some(row=>!Number.isSafeInteger(row.rss)||row.rss<0))throw failure('OBSERVER_QUERY_FAILED',500);
        resourceUsage.rssSamples++;
        const rss=rows.reduce((sum,row)=>sum+row.rss,0);
        if(rss>(resourceUsage.peakRssBytes??0)){resourceUsage.peakRssBytes=rss;resourceUsage.peakProcesses=rows.map(({pid,parent,rss})=>({pid,parent,rss}));}
        resourceUsage.ownedPids=[...new Set([...resourceUsage.ownedPids,...rows.map(row=>row.pid)])];
        if(resourceUsage.peakRssBytes>config.maxRssBytes)stop(failure('JOB_MEMORY_LIMIT',413));
      }).catch(cause=>{
        observerError=Object.assign(failure('JOB_OBSERVER_FAILED',500,cause),{observerPhase:initial?'initial':finishing?'closing':'active'});
        stop(observerError);
      }).finally(()=>{sampling=null;});
      return sampling;
    };
    const timeout=setTimeout(()=>stop(failure('JOB_TIMEOUT',408)),config.timeoutMs);
    const observer=setInterval(sample,config.rssIntervalMs);
    signal?.addEventListener('abort',abort,{once:true});
    child.on('message',message=>{
      if(message?.type==='browser'&&Number.isSafeInteger(message.pid)&&message.pid>0){resourceUsage.browserPid=message.pid;sample();}
      if(stoppedAt!==null)return;
      if(message?.type==='result')result=message.result;
      if(message?.type==='error'){
        const allowed=['INPUT_LIMIT','INPUT_INVALID','STALE_INSPECTION','REGION_UNSUPPORTED','JOB_CLEANUP_FAILED','CHART_EDIT_CONFLICT','PRESERVED_PREVIEW_CHANGED','POWERPOINT_BUSY','POWERPOINT_UNAVAILABLE','POWERPOINT_TIMEOUT','POWERPOINT_OPEN_FAILED','POWERPOINT_SECURITY_FAILED','POWERPOINT_CHART_NOT_FOUND','POWERPOINT_EXPORT_FAILED','CHART_SHARED_DATA_UNSUPPORTED','ABORTED'];
        const status=message.code==='INPUT_LIMIT'?413:message.code==='INPUT_INVALID'?400:['STALE_INSPECTION','CHART_EDIT_CONFLICT','PRESERVED_PREVIEW_CHANGED','POWERPOINT_BUSY','CHART_SHARED_DATA_UNSUPPORTED','ABORTED'].includes(message.code)?409:message.code==='REGION_UNSUPPORTED'?422:500;
        const failed=failure(allowed.includes(message.code)?message.code:'JOB_FAILED',status,message.error);if(Array.isArray(message.diagnostics))failed.diagnostics=message.diagnostics;stop(failed);
      }
    });
    child.once('error',cause=>stop(failure('JOB_FAILED',500,cause)));
    child.once('close',async code=>{
      finishing=true;clearTimeout(timeout);clearTimeout(grace);clearTimeout(failSafe);clearInterval(observer);signal?.removeEventListener('abort',abort);
      if(sampling)await sampling;
      if(force)await force;
      const heapExhausted=/FATAL ERROR:[^\r\n]*(?:heap out of memory|allocation failed[^\r\n]*heap)/i.test(workerStderr);workerStderr='';
      if(heapExhausted&&!signal?.aborted&&!['JOB_CANCELLED','JOB_TIMEOUT'].includes(error?.code))error=failure('JOB_MEMORY_LIMIT',413);
      if(!error&&observerError){
        error=observerError;
        // A completed worker has already closed its runtime before sending a result.
        // Recover only when a fresh census also rules out surviving owned processes.
        if(process.platform==='win32'&&code===0&&result&&!signal?.aborted&&error.cause.code==='OBSERVER_TIMEOUT'){
          if(await windowsTreeExited(owned,resourceUsage.browserPid).catch(()=>false))error=null;
        }
      }
      // Also covers worker crashes after the browser was launched.
      if(code!==0||stoppedAt!==null||error?.observerPhase==='closing')try{await terminateOwned(child,owned);}catch(cause){error=failure('JOB_CLEANUP_FAILED',500,error??cause);}
      resourceUsage.elapsedMs=Date.now()-started;
      resourceUsage.terminationMs=stoppedAt===null?0:Date.now()-stoppedAt;
      if(signal?.aborted&&!error)error=failure('JOB_CANCELLED',409);
      if(resourceUsage.peakRssBytes>config.maxRssBytes&&!error)error=failure('JOB_MEMORY_LIMIT',413);
      if(error||code!==0||!result)reject(Object.assign(error??failure('JOB_FAILED',500),{resourceUsage}));
      else resolve({...result,resourceUsage});
      if(retainSlotUntilClose){retainSlotUntilClose=false;active--;}
    });
    sample(true).then(()=>{
      if(!finishing&&stoppedAt===null)child.send({type:'run',operation,input},sendError=>{if(sendError)stop(failure('JOB_FAILED',500,sendError));});
    });
    if(signal?.aborted)abort();
  });}finally{if(!retainSlotUntilClose)active--;}
}
