import test from 'node:test';
import assert from 'node:assert/strict';
import * as browserRuntime from '../src/html-to-pptx/browser-runtime.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

test('large allowed HTML receives more loading time while explicit limits remain fixed',()=>{
  const {renderNavigationTimeout}=browserRuntime;assert.equal(typeof renderNavigationTimeout,'function');
  assert.equal(renderNavigationTimeout(1024),5000);
  assert.ok(renderNavigationTimeout(15*1024*1024)>=20000);
  assert.ok(renderNavigationTimeout(16*1024*1024)<=30000);
  assert.equal(renderNavigationTimeout(15*1024*1024,1234),1234);
});

test('a browser navigation timeout produces an actionable diagnostic',async()=>{
  const input=await readInput({html:'<section data-slide style="width:800px;height:600px"><p>Example</p></section>'});
  const runtime=await browserRuntime.createBrowserRuntime({capture:false,timeoutMs:1});
  try{
    const result=await measureInput(input,runtime);
    const timeout=result.diagnostics.find(d=>d.reasonKey==='BROWSER_LOAD_TIMEOUT');
    assert.ok(timeout,JSON.stringify(result.diagnostics));
    assert.match(publicDiagnostic(timeout).message,/시간/);
  }finally{await runtime.close();}
});

test('default browser runtime keeps its measurement timeout',async()=>{
  const runtime=await browserRuntime.createBrowserRuntime({capture:false});
  try{assert.equal(runtime.timeoutMs,5000);}finally{await runtime.close();}
});
