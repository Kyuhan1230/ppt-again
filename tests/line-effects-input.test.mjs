import test from 'node:test';
import assert from 'node:assert/strict';
import {parseHtml} from '../src/html-to-pptx/html-parser.mjs';
import {lineEffectsFilter} from '../src/html-to-pptx/line-effects.mjs';
import {readLineEffectsDeclarations} from '../src/html-to-pptx/line-effects-input.mjs';

const effects={glow:{radius:63500,color:'#26aaff',alpha:40000},innerShadow:{blur:63500,distance:50800,direction:13500000,color:'#000000',alpha:50000}};
const geometry={x1:0,y1:0,x2:100,y2:0,strokeWidth:3},id='effect-0123456789abcdefabcd';
const escape=value=>JSON.stringify(value).replaceAll('&','&amp;').replaceAll('"','&quot;');
const deck=()=>`<html data-slidehandoff="1"><body><section data-slide data-slide-id="s1"><div data-source-id="line1" data-kind="line"><svg><defs>${lineEffectsFilter(effects,id,geometry)}</defs><line x1="0" y1="0" x2="100" y2="0" filter="url(#${id})" data-pptx-line-effects="${escape({effects,geometry,id})}"/></svg></div></section></body></html>`;

test('checked SVG effect is associated with one slide line',()=>{
 const r=readLineEffectsDeclarations(parseHtml(deck()));assert.deepEqual(r.diagnostics,[]);assert.deepEqual(r.objects,[{slideId:'s1',nodeId:'line1',effects,geometry,id}]);
});

test('a changed effect, coordinate, or shared identifier is rejected',()=>{
 const original=deck();
 for(const changed of [original.replace('flood-opacity="0.4"','flood-opacity="0.9"'),original.replace('x2="100"','x2="101"'),original.replace('</body>',`<i id="${id}"></i></body>`)]){
  assert.notEqual(changed,original);const r=readLineEffectsDeclarations(parseHtml(changed));assert.ok(r.diagnostics.some(d=>d.severity==='error'));assert.deepEqual(r.objects,[]);
 }
});

test('removing the filter deliberately removes the effect',()=>{
 const html=deck().replace(` filter="url(#${id})"`,'');const r=readLineEffectsDeclarations(parseHtml(html));assert.deepEqual(r.diagnostics,[]);assert.deepEqual(r.objects,[]);
});
