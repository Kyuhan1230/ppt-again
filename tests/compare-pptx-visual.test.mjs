import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {deflateSync,crc32} from 'node:zlib';
import {fileURLToPath} from 'node:url';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import PptxGenJS from 'pptxgenjs';
const run=promisify(execFile),cli=fileURLToPath(new URL('../scripts/compare-pptx-visual.mjs',import.meta.url)),pixels=fileURLToPath(new URL('../scripts/compare-pptx-visual-pixels.ps1',import.meta.url));
async function workspace(t){const root=await fs.realpath(os.tmpdir()),dir=await fs.mkdtemp(path.join(root,'ppt-visual-test-'));t.after(async()=>{const actual=await fs.realpath(dir);if(path.dirname(actual)!==root||!path.basename(actual).startsWith('ppt-visual-test-'))throw Error('Unsafe test cleanup');await fs.rm(actual,{recursive:true});});return dir;}
async function fixture(){const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';ppt.addSlide().addText('Synthetic slide',{x:1,y:1,w:4,h:1,fontFace:'Arial',fontSize:24});return new Uint8Array(await ppt.write({outputType:'uint8array'}));}
async function invoke(args){try{return await run(process.execPath,[cli,...args],{windowsHide:true});}catch(error){return error;}}
const report=result=>{try{return JSON.parse(result.stdout)}catch{return null}};
function chunk(kind,data){const name=Buffer.from(kind),length=Buffer.alloc(4),sum=Buffer.alloc(4);length.writeUInt32BE(data.length);sum.writeUInt32BE(crc32(Buffer.concat([name,data])));return Buffer.concat([length,name,data,sum]);}
function png(pixels,width=2,height=2){const head=Buffer.alloc(13);head.writeUInt32BE(width);head.writeUInt32BE(height,4);head[8]=8;head[9]=6;const rows=Buffer.from(Array.from({length:height},(_,y)=>[0,...pixels.slice(y*width*4,(y+1)*width*4)]).flat());return Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),chunk('IHDR',head),chunk('IDAT',deflateSync(rows)),chunk('IEND',Buffer.alloc(0))]);}

test('a pre-existing output directory is never overwritten',async t=>{const dir=await workspace(t),bytes=await fixture(),source=path.join(dir,'source.pptx'),result=path.join(dir,'result.pptx'),out=path.join(dir,'existing');await fs.writeFile(source,bytes);await fs.writeFile(result,bytes);await fs.mkdir(out);await fs.writeFile(path.join(out,'sentinel.txt'),'unchanged');const outcome=await invoke(['--source',source,'--result',result,'--slides','1','--out',out]);assert.equal(report(outcome)?.status,'not_run');assert.equal(report(outcome)?.reason,'OUTPUT_EXISTS');assert.match(report(outcome)?.message,/폴더/);assert.equal(await fs.readFile(path.join(out,'sentinel.txt'),'utf8'),'unchanged');assert.deepEqual(await fs.readFile(source),Buffer.from(bytes));assert.deepEqual(await fs.readFile(result),Buffer.from(bytes));});

test('external references are rejected without opening PowerPoint',async t=>{const dir=await workspace(t),bytes=await fixture(),parts=unzipSync(bytes),key='ppt/slides/_rels/slide1.xml.rels',xml=strFromU8(parts[key]);parts[key]=strToU8(xml.replace('</Relationships>','<Relationship Id="unsafe-external" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.invalid/x.png" TargetMode="External"/></Relationships>'));const source=path.join(dir,'unsafe.pptx');await fs.writeFile(source,zipSync(parts));const {inspectInput}=await import('../scripts/compare-pptx-visual.mjs');await assert.rejects(()=>inspectInput(source),{reason:'UNSAFE_INPUT'});});

test('embedded workbook external connections are rejected without opening PowerPoint',async t=>{const dir=await workspace(t),bytes=await fixture(),parts=unzipSync(bytes),workbook=zipSync({'[Content_Types].xml':strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),'xl/workbook.xml':strToU8('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'),'xl/connections.xml':strToU8('<connections/>')});parts['ppt/embeddings/unsafe.xlsx']=workbook;const source=path.join(dir,'unsafe.pptx');await fs.writeFile(source,zipSync(parts));const {inspectInput}=await import('../scripts/compare-pptx-visual.mjs');await assert.rejects(()=>inspectInput(source),{reason:'UNSAFE_INPUT'});});

test('pixel comparison counts changed pixels and reports size mismatch separately',{skip:process.platform!=='win32'},async t=>{const dir=await workspace(t),red=[255,0,0,255],blue=[0,0,255,255],a=path.join(dir,'a.png'),b=path.join(dir,'b.png'),small=path.join(dir,'small.png'),request=path.join(dir,'requests.json'),result=path.join(dir,'result.json');await fs.writeFile(a,png([...red,...red,...red,...red]));await fs.writeFile(b,png([...red,...red,...red,...blue]));await fs.writeFile(small,png(red,1,1));await fs.writeFile(request,JSON.stringify([{source:a,result:a},{source:a,result:b},{source:a,result:small}]));const source=await fs.readFile(pixels,'utf8'),literal=value=>"'"+value.replaceAll("'","''")+"'",command=`& {\n${source}\n} -RequestPath ${literal(request)} -ResultPath ${literal(result)}`;await run('powershell.exe',['-NoProfile','-NonInteractive','-EncodedCommand',Buffer.from(command,'utf16le').toString('base64')],{windowsHide:true,timeout:30000});const rows=JSON.parse(await fs.readFile(result,'utf8'));assert.equal(rows[0].changedPixels,0);assert.equal(rows[0].differenceRate,0);assert.equal(rows[1].changedPixels,1);assert.equal(rows[1].totalPixels,4);assert.equal(rows[1].differenceRate,.25);assert.equal(rows[2].status,'not_run');assert.equal(rows[2].reason,'IMAGE_SIZE_MISMATCH');});

test('two synthetic PowerPoint files render and report their pixel difference',{skip:process.platform!=='win32'||process.env.PPT_AGAIN_TEST_POWERPOINT!=='1'},async t=>{const dir=await workspace(t),source=path.join(dir,'source.pptx'),result=path.join(dir,'result.pptx'),out=path.join(dir,'comparison'),first=await fixture();const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';ppt.addSlide().addText('Changed synthetic slide',{x:1,y:1,w:4,h:1,fontFace:'Arial',fontSize:24});const second=new Uint8Array(await ppt.write({outputType:'uint8array'}));await fs.writeFile(source,first);await fs.writeFile(result,second);const outcome=await invoke(['--source',source,'--result',result,'--slides','1','--out',out]);const actual=report(outcome);assert.equal(actual?.status,'compared',JSON.stringify(actual));assert.equal(actual.slides[0].status,'compared');assert.ok(actual.slides[0].differenceRate>0);assert.ok(actual.slides[0].differenceRate<=1);for(const key of ['sourceImage','resultImage'])assert.ok((await fs.stat(path.join(out,actual.slides[0][key]))).size>100);assert.deepEqual(await fs.readFile(source),Buffer.from(first));assert.deepEqual(await fs.readFile(result),Buffer.from(second));});

async function simulateOfficeSafety(t,scenario){
 const dir=await workspace(t),request=path.join(dir,'request.json'),input=path.join(dir,'synthetic.pptx');
 await fs.writeFile(request,JSON.stringify({source:input,result:input,slides:[1]}));
 const source=await fs.readFile(fileURLToPath(new URL('../scripts/compare-pptx-visual-render.ps1',import.meta.url)),'utf8');
 const literal=value=>"'"+value.replaceAll("'","''")+"'";
 const setup=`
$global:events=@();$global:processCalls=0;$global:securityValue=1;$global:scenario=${literal(scenario)};$global:syntheticInput=${literal(input)}
$global:presentations=[pscustomobject]@{Count=0};$global:deck=[pscustomobject]@{FullName=$global:syntheticInput}
$global:deck | Add-Member ScriptMethod Close { $global:events+='deck-close';$global:presentations.Count=0 }
$global:presentations | Add-Member ScriptMethod Open { $global:events+='deck-open';$global:presentations.Count=1;return $global:deck }
$global:app=[pscustomobject]@{HWND=0;Presentations=$global:presentations};$global:app | Add-Member ScriptMethod Quit { $global:events+='app-quit' }
$global:app | Add-Member ScriptProperty AutomationSecurity { $global:events+='security-read';$global:securityValue } { $global:events+='security-write';$global:securityValue=$args[0] }
$global:fakeMutex=[pscustomobject]@{};$global:fakeMutex | Add-Member ScriptMethod WaitOne {return $true};$global:fakeMutex | Add-Member ScriptMethod ReleaseMutex {};$global:fakeMutex | Add-Member ScriptMethod Dispose {}
function Get-Process { [CmdletBinding()]param([Parameter(Position=0)][string]$Name);$global:processCalls++;$fake=[pscustomobject]@{Id=2147483647;StartTime=[datetime]'2026-01-01T00:00:00Z'};if($global:scenario -eq 'existing'){return $fake};if($global:processCalls -eq 1){return @()};if($global:scenario -eq 'joined' -and $global:processCalls -ge 6){$global:presentations.Count=2};return $fake }
function New-Object { [CmdletBinding()]param([Parameter(Position=0)][string]$TypeName,[string]$ComObject,[Parameter(ValueFromRemainingArguments=$true)]$Remaining);if($ComObject -eq 'PowerPoint.Application'){$global:events+='com-created';return $global:app};if($TypeName -eq 'System.Threading.Mutex'){return $global:fakeMutex};if($TypeName -eq 'Text.UTF8Encoding'){return [Text.UTF8Encoding]::new($false)};throw "Unexpected New-Object: $TypeName" }
`;
 const command=`${setup}\ntry { & {\n${source}\n} -RequestPath ${literal(request)} -OutputDir ${literal(dir)} } catch { Write-Output ('ERROR='+$_.Exception.Message) }\nWrite-Output ('EVENTS='+($global:events -join ','))`;
 const {stdout}=await run('powershell.exe',['-NoProfile','-NonInteractive','-EncodedCommand',Buffer.from(command,'utf16le').toString('base64')],{windowsHide:true,timeout:30000});return stdout;
}
test('an existing Office instance prevents any COM connection',{skip:process.platform!=='win32'},async t=>{const output=await simulateOfficeSafety(t,'existing');assert.match(output,/PPT_AGAIN_POWERPOINT_BUSY/);assert.doesNotMatch(output,/com-created|security-read|security-write/);});
test('a user joining a private Office instance prevents closing either document or application',{skip:process.platform!=='win32'},async t=>{const output=await simulateOfficeSafety(t,'joined');assert.match(output,/PPT_AGAIN_POWERPOINT_BUSY/);assert.match(output,/deck-open/);assert.doesNotMatch(output,/deck-close|app-quit/);});


test('a normal PPTX can pass the read-only safety preflight without opening PowerPoint',async t=>{const dir=await workspace(t),bytes=await fixture(),file=path.join(dir,'plain.pptx');await fs.writeFile(file,bytes);const module=await import('../scripts/compare-pptx-visual.mjs');assert.equal(typeof module.inspectInput,'function');const actual=await module.inspectInput(file);assert.equal(actual.slideCount,1);assert.deepEqual(await fs.readFile(file),Buffer.from(bytes));});

test('embedded workbook macros and paths escaping the package fail the safety preflight',async t=>{
 const dir=await workspace(t),bytes=await fixture(),module=await import('../scripts/compare-pptx-visual.mjs');
 for(const [name,types,rels] of [
  ['macro','<Types><Override ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>',null],
  ['traversal','<Types/>','<Relationships><Relationship Id="r1" Type="urn:test" Target="../../../outside.xml"/></Relationships>']
 ]){
  const child={'[Content_Types].xml':strToU8(types),'xl/workbook.xml':strToU8('<workbook/>')};if(rels)child['xl/_rels/workbook.xml.rels']=strToU8(rels);
  const parts=unzipSync(bytes);parts['ppt/embeddings/book.xlsx']=zipSync(child);const file=path.join(dir,name+'.pptx');await fs.writeFile(file,zipSync(parts));
  await assert.rejects(()=>module.inspectInput(file),{reason:'UNSAFE_INPUT'},name);
 }
});


test('a normal native chart workbook passes the read-only preflight',async t=>{
 const {addNativeChart}=await import('../src/html-to-pptx/write-chart.mjs');
 const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();
 addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:100,y:100,w:360,h:250},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Chart',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const bytes=new Uint8Array(await ppt.write({outputType:'uint8array'})),dir=await workspace(t),file=path.join(dir,'chart.pptx');await fs.writeFile(file,bytes);
 const {inspectInput}=await import('../scripts/compare-pptx-visual.mjs');assert.equal((await inspectInput(file)).slideCount,1);
});
