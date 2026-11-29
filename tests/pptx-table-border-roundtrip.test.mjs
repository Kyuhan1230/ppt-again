import test, {after} from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {DOMParser} from '@xmldom/xmldom';
import {unzipSync,strFromU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

let runtime;
after(async()=>{await runtime?.close();});
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const border=(bytes,side)=>{
 const xml=strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']);
 const doc=new DOMParser().parseFromString(xml,'application/xml');
 return doc.getElementsByTagNameNS(A,`ln${side}`)[0];
};
async function fixture(){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
 slide.addTable([['Header']],{x:1,y:1,w:4,h:1,fontFace:'Arial',fontSize:14,border:{type:'solid',pt:.5,color:'224466'},objectName:'fractional-table'});
 const source=new Uint8Array(await ppt.write({outputType:'uint8array'}));
 assert.equal(border(source,'T').getAttribute('w'),'6350');
 const parsed=await readPptx(source);assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const generated=exportHtml(parsed.model);assert.equal(generated.status,'generated',JSON.stringify(generated.diagnostics));
 return generated.html;
}
async function render(html){
 runtime??=await createBrowserRuntime({capture:false});
 const measured=await measureInput(await readInput({html}),runtime);
 assert.deepEqual(measured.diagnostics.filter(item=>item.severity==='error'),[],JSON.stringify(measured.diagnostics));
 const output=await exportPptx(measured);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
 return output.pptxBytes;
}

test('a half-point native table border survives an unedited HTML round trip',async()=>{
 const html=await fixture(),bytes=await render(html);
 for(const side of ['T','R','B','L'])assert.equal(border(bytes,side).getAttribute('w'),'6350');
});

test('a user-edited inline border takes precedence over the saved native width',async()=>{
 const html=await fixture(),edited=html.replace(/border-top:[^;]+;/,'border-top:2px solid #224466;');assert.notEqual(edited,html);
 const bytes=await render(edited);
 assert.equal(border(bytes,'T').getAttribute('w'),'19050');
});

test('a user-edited relative-unit width is not mistaken for the original pixel width',async()=>{
 const html=await fixture(),edited=html.replace(/border-top:[^;]+;/,'border-top:0.6666666667em solid #224466;');assert.notEqual(edited,html);
 const bytes=await render(edited);
 assert.notEqual(border(bytes,'T').getAttribute('w'),'6350');
});

test('a higher-priority CSS border takes precedence even when Chromium rounds both widths to one pixel',async()=>{
 const html=await fixture(),edited=html.replace('</style>','td{border-top-width:.8px!important}</style>');assert.notEqual(edited,html);
 const bytes=await render(edited);
 assert.notEqual(border(bytes,'T').getAttribute('w'),'6350');
});

test('a style-attribute selector can override an unchanged inline fractional border',async()=>{
 const html=await fixture(),edited=html.replace('</style>','td[style*="border-top:0.6666666667px"]{border-top-width:.8px!important}</style>');assert.notEqual(edited,html);
 const bytes=await render(edited);
 assert.notEqual(border(bytes,'T').getAttribute('w'),'6350');
});

test('removing an inline border does not restore it or reject its old inset metadata',async()=>{
 const html=await fixture(),edited=html.replace(/border-top:[^;]+;/,'border-top:0px none #224466;');assert.notEqual(edited,html);
 const bytes=await render(edited),line=border(bytes,'T');
 assert.ok(line.getElementsByTagNameNS(A,'noFill').length>0);
});
