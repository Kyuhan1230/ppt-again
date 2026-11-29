import test from 'node:test';
import assert from 'node:assert/strict';
import {DOMParser} from '@xmldom/xmldom';
import {composeMathImageFragment} from '../src/html-to-pptx/math-image-crop.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const element=(name,attrs='',children='')=>new DOMParser().parseFromString(`<a:${name} xmlns:a="${A}" ${attrs}>${children}</a:${name}>`,'application/xml').documentElement;
const box={x:100,y:200,w:1000,h:400};

test('retains the generated source crop on a formula picture',()=>{
 const srcRect=element('srcRect','l="146" t="274" r="0" b="0"');
 assert.deepEqual(composeMathImageFragment(box,{srcRect}),{box,crop:{left:146,top:274,right:0,bottom:0}});
});

test('composes source and fill clipping without changing the visible box',()=>{
 const srcRect=element('srcRect','l="10000" t="20000" r="30000" b="10000"');
 const fillRect=element('fillRect','l="-50000" t="10000" r="-25000" b="-25000"');
 const result=composeMathImageFragment(box,{srcRect,fillRect});
 assert.deepEqual(result.box,{x:100,y:240,w:1000,h:360});
 assert.deepEqual(result.crop,{left:27143,top:20000,right:38572,bottom:25217});
});

test('keeps existing fill clipping when no source rectangle exists',()=>{
 const fillRect=element('fillRect','l="-50000" t="10000" r="-25000" b="-25000"');
 assert.deepEqual(composeMathImageFragment(box,{fillRect}),{box:{x:100,y:240,w:1000,h:360},crop:{left:28571,top:0,right:14286,bottom:21739}});
 assert.deepEqual(composeMathImageFragment(box,{}),{box,crop:{left:0,top:0,right:0,bottom:0}});
});

test('rejects invalid source rectangles instead of trusting unverified markup',()=>{
 for(const srcRect of [element('srcRect','l=""'),element('srcRect','l="-1"'),element('srcRect','r="100000"'),element('srcRect','l="50000" r="50000"'),element('srcRect','l="12.5"'),element('srcRect','other="1"'),element('srcRect','','<a:alpha/>'),element('fillRect','l="1"')])
  assert.throws(()=>composeMathImageFragment(box,{srcRect}));
 assert.throws(()=>composeMathImageFragment({...box,w:0},{srcRect:element('srcRect')}));
 assert.throws(()=>composeMathImageFragment(box,{fillRect:element('srcRect','l="1"')}));
});

test('rejects unrepresentable nearly empty combinations and preserves fully hidden results',()=>{
 const srcRect=element('srcRect','l="49999" r="49999"'),fillRect=element('fillRect','l="-50000" r="-50000"');
 assert.throws(()=>composeMathImageFragment(box,{srcRect,fillRect}));
 assert.equal(composeMathImageFragment(box,{fillRect:element('fillRect','l="100000" r="-100000"')}),null);
});
