import test from 'node:test';
import assert from 'node:assert/strict';
import {parseHtml} from '../src/html-to-pptx/html-parser.mjs';
import {readPreservedNativeDeclarations} from '../src/html-to-pptx/preserved-native-input.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';

const attr=value=>JSON.stringify(value).replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;');
const deck=inner=>`<html data-slidehandoff="1"><body><section data-slide data-slide-id="s1">${inner}</section></body></html>`;

test('preserved native metadata follows exactly one slide image',()=>{
  const marker={kind:'chart',payload:{version:1,chartXml:'YWJj'}};
  const result=readPreservedNativeDeclarations(parseHtml(deck(`<img data-source-id="c1" data-pptx-preserved="${attr(marker)}">`)));
  assert.deepEqual(result.diagnostics,[]);
  assert.deepEqual(result.objects,[{slideId:'s1',nodeId:'c1',...marker}]);
});

test('native metadata is captured only from generated slide HTML',async()=>{
  const marker=attr({kind:'equation',payload:{version:1}});
  const image=`<img data-source-id="e1" data-pptx-preserved="${marker}" src="data:image/png;base64,iVBORw0KGgo=">`;
  const generated=await readInput({html:deck(image)});
  assert.equal(generated.preservedNative?.length,1);
  const foreign=await readInput({html:deck(image).replace(' data-slidehandoff="1"','')});
  assert.ok(foreign.diagnostics.some(d=>d.severity==='error'));
});

test('malformed, misplaced, duplicated, or oversized native metadata is rejected',()=>{
  const marker=attr({kind:'equation',payload:{version:1}});
  const cases=[
    `<img data-source-id="e1" data-pptx-preserved="not-json">`,
    `<div data-source-id="e1" data-pptx-preserved="${marker}"></div>`,
    `<img data-source-id="e1" data-pptx-preserved="${marker}"><img data-source-id="e1" data-pptx-preserved="${marker}">`,
    `<img data-source-id="e1" data-pptx-preserved="${'x'.repeat(2*1024*1024+1)}">`,
    `<img data-source-id="e1" data-pptx-preserved="${attr({kind:'unknown',payload:{}})}">`,
  ];
  for(const markup of cases){
    const result=readPreservedNativeDeclarations(parseHtml(deck(markup)));
    assert.ok(result.diagnostics.some(d=>d.severity==='error'),markup.slice(0,100));
    assert.deepEqual(result.objects,[]);
  }
});
