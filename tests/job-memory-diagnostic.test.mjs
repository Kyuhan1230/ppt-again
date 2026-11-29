import test from 'node:test';
import assert from 'node:assert/strict';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';

test('a worker heap exhaustion reports the memory limit without exposing document contents',{timeout:60000},async()=>{
 const input={html:'private-content-'.repeat(400000),slideId:'slide-1',nodeId:'chart'};
 await assert.rejects(runConversion({operation:'inspect-chart',input,limits:{oldSpaceMb:16}}),error=>{
  assert.equal(error.code,'JOB_MEMORY_LIMIT');assert.doesNotMatch(JSON.stringify(error),/private-content/);return true;
 });
});
