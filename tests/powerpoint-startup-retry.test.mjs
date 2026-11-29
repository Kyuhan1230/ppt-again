import test from 'node:test';
import assert from 'node:assert/strict';
import {withPowerPointStartupRetry,STARTUP_BUSY_MARKER} from '../src/html-to-pptx/powerpoint-startup-retry.mjs';

const busy=()=>Object.assign(new Error('busy'),{stderr:`failure: ${STARTUP_BUSY_MARKER}`});
const guard=()=>Object.assign(new Error('busy after opening'),{stderr:'PPT_AGAIN_POWERPOINT_BUSY'});

test('retries only a refusal before the helper connects to PowerPoint',async()=>{
 let calls=0,waits=0;
 const result=await withPowerPointStartupRetry(async()=>{if(++calls<3)throw busy();return 'ok';},{wait:async()=>{waits++;}});
 assert.equal(result,'ok');assert.equal(calls,3);assert.equal(waits,2);
});

test('a still-running PowerPoint remains untouched and eventually reports busy',async()=>{
 let calls=0,waits=0;
 await assert.rejects(()=>withPowerPointStartupRetry(async()=>{calls++;throw busy();},{attempts:4,wait:async()=>{waits++;}}),e=>e.stderr.includes(STARTUP_BUSY_MARKER));
 assert.equal(calls,4);assert.equal(waits,3);
});

test('does not retry a busy guard after activation or unrelated errors',async()=>{
 for(const error of [guard(),Object.assign(new Error('open failed'),{stderr:'PPT_AGAIN_POWERPOINT_OPEN_FAILED'}),Object.assign(new Error('missing executable'),{code:'ENOENT'})]){
  let calls=0;
  await assert.rejects(()=>withPowerPointStartupRetry(async()=>{calls++;throw error;},{wait:async()=>{throw Error('must not wait');}}),e=>e===error);
  assert.equal(calls,1);
 }
});
