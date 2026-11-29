import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import {captureDocumentTiles} from '../src/html-to-pptx/html-pagination-tiles.mjs';

const run=promisify(execFile);
const viewport={width:100,height:100};
const state={viewport:{...viewport,dpr:1,scrollX:0,scrollY:0},documentSize:{width:100,height:100}};

test('tile failure codes distinguish screenshot timeout, screenshot failure and invalid PNG without exposing error details',async()=>{
  const cases=[
    [async()=>{throw Object.assign(new Error('private-content C:/private-path'),{name:'TimeoutError'});},'PAGINATION_TILE_SCREENSHOT_TIMEOUT'],
    [async()=>{throw new Error('private-content C:/private-path');},'PAGINATION_TILE_SCREENSHOT_FAILED'],
    [async()=>Buffer.from('private-content C:/private-path'),'PAGINATION_TILE_INVALID_PNG'],
    [async()=>Buffer.alloc(0),'PAGINATION_TILE_INVALID_PNG']
  ];
  for(const [screenshot,reasonKey] of cases){
    const page={viewportSize:()=>viewport,close:async()=>{},screenshot};
    await assert.rejects(()=>captureDocumentTiles({page,viewport,rect:{x:0,y:0,width:100,height:100},readState:async()=>state}),error=>{
      assert.equal(error.code,'PAGINATION_UNSUPPORTED');
      assert.equal(error.reasonKey,reasonKey);
      assert.doesNotMatch(JSON.stringify({message:error.message,...error}),/private-content|private-path/);
      return true;
    });
  }
});

test('CLI and logs retain safe tile failure codes for real screenshot timeout and corrupt PNG',async t=>{
  const workspace=fileURLToPath(new URL('../',import.meta.url)),parent=path.join(workspace,'tmp');
  await fs.mkdir(parent,{recursive:true});
  const directory=await fs.mkdtemp(path.join(parent,'tile-diagnostic-cli-'));
  t.after(async()=>{
    const root=await fs.realpath(parent),target=await fs.realpath(directory),relative=path.relative(root,target);
    if(!relative||relative==='..'||relative.startsWith('..'+path.sep)||path.isAbsolute(relative))throw new Error('Unsafe temporary directory');
    await fs.rm(target,{recursive:true,force:true});
  });
  await fs.mkdir(path.join(directory,'src'),{recursive:true});
  await fs.cp(new URL('../src/html-to-pptx/',import.meta.url),path.join(directory,'src','html-to-pptx'),{recursive:true});
  const tileFile=path.join(directory,'src','html-to-pptx','html-pagination-tiles.mjs');
  const source=await fs.readFile(tileFile,'utf8');
  const needle='  try{return await captureChecked({page,rect,viewport,readState,timeoutMs});}';
  assert.ok(source.includes(needle));
  const injection=`  if(process.env.TILE_TEST_MODE){const screenshot=page.screenshot.bind(page);page.screenshot=process.env.TILE_TEST_MODE==='timeout'?options=>screenshot({...options,timeout:1}):async()=>Buffer.from('private-content C:/private-path');}\n`;
  await fs.writeFile(tileFile,source.replace(needle,injection+needle));
  const input=path.join(directory,'private-input.html');
  const words=Array.from({length:56},(_,i)=>`Item${String(i+1).padStart(2,'0')} repeat`).join(' ');
  await fs.writeFile(input,`<!doctype html><html><body style="box-sizing:border-box;margin:0;padding:16px 24px;width:640px"><p style="width:150px;margin:0;font:20px/30px Arial;color:#123456">${words}</p></body></html>`);
  const cli=path.join(directory,'src','html-to-pptx','cli.mjs');
  for(const [mode,reasonKey] of [['timeout','PAGINATION_TILE_SCREENSHOT_TIMEOUT'],['invalid','PAGINATION_TILE_INVALID_PNG']]){
    let result;
    try{result=await run(process.execPath,[cli,'convert',input,'--output',path.join(directory,`${mode}.pptx`),'--scope','document','--page-mode','paginate','--json'],{env:{...process.env,TILE_TEST_MODE:mode},timeout:120000,maxBuffer:1024*1024});}
    catch(error){assert.equal(error.code,1,error.stderr||error.stdout);result=error;}
    const report=JSON.parse(result.stdout);
    assert.equal(report.status,'failed');assert.equal(report.logSaved,true);
    assert.equal(report.diagnostics[0].reasonKey,reasonKey,JSON.stringify(report));
    assert.doesNotMatch(JSON.stringify(report),/private-content|private-path|private-input/);
    const logs=path.join(directory,'.local','logs');
    for(const prefix of ['errors-','conversions-']){
      const file=(await fs.readdir(logs)).find(name=>name.startsWith(prefix));
      const raw=await fs.readFile(path.join(logs,file),'utf8');
      assert.doesNotMatch(raw,/private-content|private-path|private-input/);
      const record=raw.trim().split('\n').map(line=>JSON.parse(line)).at(-1);
      assert.equal(record.diagnostics[0].reasonKey,reasonKey,raw);
      assert.equal(record.diagnostics[0].message,report.diagnostics[0].message);
      if(prefix==='conversions-')assert.equal(record.diagnosticSummary[0].reasonKey,reasonKey);
    }
  }
});
