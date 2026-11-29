import test from 'node:test';
import assert from 'node:assert/strict';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';

test('HTML conversion can omit unused previews while retaining required background assets',async()=>{
 const html='<section data-slide style="width:800px;height:600px;position:relative;background:linear-gradient(to right,#112233,#445566)"><p style="position:absolute;left:20px;top:30px;font:20px Arial">Editable</p></section>';
 const {measured}=await runConversion({operation:'analyze-html',input:{html,assets:[],capturePreview:false}});
 assert.ok(measured.model,JSON.stringify(measured.diagnostics));
 assert.equal(measured.previews.length,0);assert.ok(measured.model.slides[0].background.assetId);
 const result=await runConversion({operation:'export-pptx',input:measured});assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
});
