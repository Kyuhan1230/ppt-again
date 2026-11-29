import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';
import {classifyPowerPointExportFailure} from '../src/html-to-pptx/powerpoint-chart-images.mjs';

const execute=promisify(execFile);
const sourcePath=fileURLToPath(new URL('../src/html-to-pptx/powerpoint-chart-export.ps1',import.meta.url));
const windows=process.platform==='win32';
const psLiteral=value=>`'${value.replaceAll("'","''")}'`;

async function simulate(t,scenario){
 const dir=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-again-office-safety-test-'));
 t.after(()=>fs.rm(dir,{recursive:true,force:true}));
 const request=path.join(dir,'request.json');await fs.writeFile(request,'[]');
 const source=await fs.readFile(sourcePath,'utf8');
 const setup=`
$global:events=@()
$global:processCalls=0
$global:securityValue=1
$global:scenario=${psLiteral(scenario)}
$global:syntheticInput=${psLiteral(path.join(dir,'synthetic.pptx'))}
$global:presentations=[pscustomobject]@{Count=0}
$global:deck=[pscustomobject]@{FullName=$global:syntheticInput}
$global:deck | Add-Member -MemberType ScriptMethod -Name Close -Value { $global:events += 'deck-close'; $global:presentations.Count=0 }
$global:presentations | Add-Member -MemberType ScriptMethod -Name Open -Value { $global:events += 'deck-open'; $global:presentations.Count=1; return $global:deck }
$global:app=[pscustomobject]@{HWND=0;Presentations=$global:presentations}
$global:app | Add-Member -MemberType ScriptMethod -Name Quit -Value { $global:events += 'app-quit' }
$global:app | Add-Member -MemberType ScriptProperty -Name AutomationSecurity -Value { $global:events += 'security-read'; $global:securityValue } -SecondValue { $global:events += 'security-write'; $global:securityValue=$args[0] }
function Get-Process {
 [CmdletBinding()] param([Parameter(Position=0)][string]$Name)
 $global:processCalls++
 $fake=[pscustomobject]@{Id=2147483647;StartTime=[datetime]'2026-01-01T00:00:00Z'}
 if($global:scenario -eq 'existing'){return $fake}
 if($global:processCalls -eq 1){return @()}
 if($global:scenario -eq 'appeared'){return @($fake,[pscustomobject]@{Id=2147483646;StartTime=[datetime]'2026-01-01T00:00:01Z'})}
 if($global:scenario -eq 'joined' -and $global:processCalls -ge 6){$global:presentations.Count=2}
 return $fake
}
function New-Object {
 [CmdletBinding()] param([Parameter(Position=0)][string]$TypeName,[string]$ComObject,[Parameter(ValueFromRemainingArguments=$true)]$Remaining)
 if($ComObject -eq 'PowerPoint.Application'){$global:events += 'com-created';return $global:app}
 if($TypeName -eq 'System.Threading.Mutex'){return [Threading.Mutex]::new($false,'Local\\ppt-again-chart-export')}
 if($TypeName -eq 'Text.UTF8Encoding'){return [Text.UTF8Encoding]::new($false)}
 throw "Unexpected New-Object type: $TypeName"
}
`;
 const command=`${setup}\ntry { & {\n${source}\n} -InputPath ${psLiteral(path.join(dir,'synthetic.pptx'))} -RequestPath ${psLiteral(request)} -OutputDir ${psLiteral(dir)} } catch { Write-Output ('ERROR='+$_.Exception.Message) }\nWrite-Output ('EVENTS='+($global:events -join ','))`;
 const {stdout,stderr}=await execute('powershell.exe',['-NoProfile','-NonInteractive','-EncodedCommand',Buffer.from(command,'utf16le').toString('base64')],{windowsHide:true,timeout:60000,maxBuffer:1024*1024});
 return `${stdout}\n${stderr}`;
}

test('an existing PowerPoint session is rejected before creating a COM connection', {skip:!windows},async t=>{
 const output=await simulate(t,'existing');
 assert.match(output,/PPT_AGAIN_POWERPOINT_BUSY/);
 assert.doesNotMatch(output,/com-created|security-read|security-write/);
});

test('a session appearing during activation is rejected before changing application security', {skip:!windows},async t=>{
 const output=await simulate(t,'appeared');
 assert.match(output,/PPT_AGAIN_POWERPOINT_BUSY/);
 assert.match(output,/com-created/);
 assert.doesNotMatch(output,/security-read|security-write/);
});

test('a user joining after a temporary presentation opens is not closed or quit', {skip:!windows},async t=>{
 const output=await simulate(t,'joined');
 assert.match(output,/PPT_AGAIN_POWERPOINT_BUSY/);
 assert.match(output,/deck-open/);
 assert.doesNotMatch(output,/deck-close|app-quit/);
});

test('the exporter reports a busy instance separately from an unavailable installation',()=>{
 assert.equal(classifyPowerPointExportFailure({stderr:'PPT_AGAIN_POWERPOINT_BUSY'}),'POWERPOINT_BUSY');
 assert.equal(classifyPowerPointExportFailure({stderr:'PPT_AGAIN_POWERPOINT_UNAVAILABLE'}),'POWERPOINT_UNAVAILABLE');
});

test('a busy PowerPoint session produces an actionable diagnostic',async()=>{
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 addNativeChart(slide,{id:'busy-chart',kind:'chart',boxCssPx:{x:100,y:100,w:500,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Chart',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/charts/chart1.xml',xml=strFromU8(parts[key]);
 const changed=xml.replace(/<c:roundedCorners(?:\s+val="[^"]*")?\s*\/>/,'<c:roundedCorners val="1"/><c:style val="9"/>');assert.notEqual(changed,xml);parts[key]=strToU8(changed);
 const result=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:async()=>{throw Object.assign(new Error('busy'),{code:'POWERPOINT_BUSY'});}});
 assert.equal(result.status,'failed');
 const diagnostic=result.diagnostics.find(d=>d.reasonKey==='PPTX_CHART_IMAGE_BUSY');
 assert.ok(diagnostic?.blocking);assert.match(publicDiagnostic(diagnostic).reason,/PowerPoint.*종료/);
});
