import test from 'node:test';
import assert from 'node:assert/strict';
import {parse,serialize} from 'parse5';
import {parseHtml} from '../src/html-to-pptx/html-parser.mjs';

test('compacting long image URLs preserves parsed content and source locations',()=>{
 const url='data:image/png;base64,'+Buffer.alloc(90000,173).toString('base64');
 const html=`<!doctype html><html><body><p data-note="한글 &amp; emoji 😀">${url}</p><img src="${url}" alt="A &amp; B"><svg><image href='${url}'/></svg><p id="after">Text</p></body></html>`;
 const original=parse(html,{sourceCodeLocationInfo:true}),compact=parseHtml(html,{sourceCodeLocationInfo:true});
 assert.equal(serialize(compact),serialize(original));
 const walk=function*(node){yield node;for(const child of node.childNodes??[])yield* walk(child);};
 const items=tree=>[...walk(tree)].filter(n=>['img','image','p'].includes(n.tagName)).map(n=>({tag:n.tagName,start:n.sourceCodeLocation.startOffset,end:n.sourceCodeLocation.endOffset,attrs:n.attrs}));
 assert.deepEqual(items(compact),items(original));
});

test('long preserved attributes keep Unicode, lone surrogates, duplicate errors and exact offsets',()=>{
 const value='a'.repeat(70000)+'한글😀\ud800'+'&amp;'+'b'.repeat(70000);
 const html=`<html><body><img data-pptx-preserved="${value}" data-pptx-preserved="duplicate" src="data:image/png;base64,AAAA"></body></html>`;
 const errors1=[],errors2=[],original=parse(html,{sourceCodeLocationInfo:true,onParseError:e=>errors1.push(e)}),compact=parseHtml(html,{sourceCodeLocationInfo:true,onParseError:e=>errors2.push(e)});
 const image=tree=>{const stack=[tree];while(stack.length){const n=stack.pop();if(n.tagName==='img')return n;for(const child of n.childNodes??[])stack.push(child);}return null;};
 assert.deepEqual(image(compact).attrs,image(original).attrs);assert.deepEqual(image(compact).sourceCodeLocation,image(original).sourceCodeLocation);
 assert.deepEqual(errors2,errors1);assert.ok(errors2.some(e=>e.code==='duplicate-attribute'));
});
