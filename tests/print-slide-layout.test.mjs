import test,{before,after} from 'node:test';
import assert from 'node:assert/strict';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {inspectPptxIndependently} from './inspect-pptx.mjs';

let runtime;
before(async()=>{runtime=await createBrowserRuntime({capture:false});});
after(async()=>runtime?.close());
const deck=printRule=>`<style>
 section{display:none;width:800px;height:600px;position:relative;background:white;font:20px Arial}section.active{display:block}p{position:absolute;left:30px;top:30px;margin:0}.concealed{display:none}
 @media print{${printRule}}
 </style><section data-slide class="active"><p>First page</p></section>
 <section data-slide><p>Second page</p><p class="concealed">Never shown</p></section>
 <script>document.querySelectorAll('p').forEach(p=>p.textContent='script ran')</script>`;

test('author print layout reveals all slide roots without executing source scripts',async()=>{
 const input=await readInput({html:deck('section{display:block}')});
 const measured=await measureInput(input,runtime),result=await exportPptx(measured);
 assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
 assert.equal(measured.environment.sourceScriptsExecuted,false);
 assert.ok(measured.diagnostics.some(d=>d.code==='PRINT_LAYOUT_USED'&&d.severity==='warning'));
 const audit=await inspectPptxIndependently(result.pptxBytes);
 assert.equal(audit.slides.length,2);
 const content=audit.slides.map(s=>s.objects.map(o=>o.text??'').join(' '));
 assert.match(content[0],/First page/);assert.match(content[1],/Second page/);
 assert.doesNotMatch(content.join(' '),/script ran|Never shown/);
});

test('a print layout that does not reveal every slide is not selected',async()=>{
 const input=await readInput({html:deck('section.active{display:block}')});
 const measured=await measureInput(input,runtime);
 assert.ok(measured.diagnostics.some(d=>d.code==='SCRIPT_REQUIRED'&&d.severity==='error'));
 assert.ok(!measured.diagnostics.some(d=>d.code==='PRINT_LAYOUT_USED'));
});

test('overlapping print slides are not treated as a complete static deck',async()=>{
 const input=await readInput({html:deck('section{display:block;position:absolute;left:0;top:0}')});
 const measured=await measureInput(input,runtime);
 assert.ok(measured.diagnostics.some(d=>d.code==='SCRIPT_REQUIRED'&&d.severity==='error'));
 assert.ok(!measured.diagnostics.some(d=>d.code==='PRINT_LAYOUT_USED'));
});

test('a transparent print slide is not treated as visible',async()=>{
 const input=await readInput({html:deck('section{display:block}section:not(.active){opacity:0}')});
 const measured=await measureInput(input,runtime);
 assert.ok(measured.diagnostics.some(d=>d.code==='SCRIPT_REQUIRED'&&d.severity==='error'));
 assert.ok(!measured.diagnostics.some(d=>d.code==='PRINT_LAYOUT_USED'));
});

test('slides clipped by a print-layout container are not treated as visible',async()=>{
 const html=deck('section{display:block}.clip{height:600px;overflow:hidden}').replace('</style><section','</style><div class="clip"><section').replace('<script>','</div><script>');
 const measured=await measureInput(await readInput({html}),runtime);
 assert.ok(measured.diagnostics.some(d=>d.code==='SCRIPT_REQUIRED'&&d.severity==='error'));
 assert.ok(!measured.diagnostics.some(d=>d.code==='PRINT_LAYOUT_USED'));
});
