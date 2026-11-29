import test,{before,after} from 'node:test';
import assert from 'node:assert/strict';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

let runtime;
before(async()=>{runtime=await createBrowserRuntime({capture:false});});
after(async()=>{await runtime?.close();});
const asset={path:'picture.svg',bytes:new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100"><circle cx="50" cy="50" r="30" fill="blue"/></svg>')};
const source=style=>`<section data-slide style="width:800px;height:600px;position:relative;background:white"><img src="picture.svg" style="position:absolute;left:20px;top:20px;width:100px;height:100px;${style}"></section>`;
const measure=async style=>measureInput(await readInput({html:source(style),assets:[asset]}),runtime);
const errors=result=>result.diagnostics.filter(item=>item.severity==='error');

test('image positions with fixed nonzero offsets cannot silently shift or clip artwork',async()=>{
  for(const fit of ['fill','cover','contain']){
    const result=await measure(`object-fit:${fit};object-position:10px 0`);
    assert.ok(errors(result).some(item=>item.code==='UNSUPPORTED_OBJECT'),fit);
    assert.equal((await exportPptx(result)).status,'failed',fit);
  }
});

test('percentage positions preserve equal-aspect cover and contain images',async()=>{
  for(const fit of ['fill','cover','contain']){
    const result=await measure(`object-fit:${fit};object-position:left top`);
    assert.deepEqual(errors(result),[],fit+JSON.stringify(result.diagnostics));
    assert.equal((await exportPptx(result)).status,'generated',fit);
  }
});

test('unsupported image background composition fails without a partial export',async()=>{
  for(const style of ['background:linear-gradient(red,blue)','background:red;opacity:.5','background:red;border-radius:20px']){
    const result=await measure(style);
    assert.ok(errors(result).some(item=>item.code==='UNSUPPORTED_OBJECT'),style);
    assert.equal((await exportPptx(result)).status,'failed',style);
  }
});
