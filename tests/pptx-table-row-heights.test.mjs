import test, {after} from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const parse=bytes=>new DOMParser().parseFromString(strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']),'application/xml');
const rowHeights=bytes=>[...parse(bytes).getElementsByTagNameNS(A,'tr')].map(row=>Number(row.getAttribute('h')));
let runtime,fixturePromise;
after(async()=>{await runtime?.close();});
async function fixture(){
 if(fixturePromise)return fixturePromise;
 return fixturePromise=(async()=>{
  const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  const rows=Array.from({length:11},(_,index)=>[index?'First line\nSecond line':'Header','A','B','C','D']);
  slide.addTable(rows,{x:1,y:1,w:3967635/914400,h:3514131/914400,fontFace:'Arial',fontSize:8,border:{type:'solid',pt:.5,color:'999999'},objectName:'even-table'});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),file='ppt/slides/slide1.xml';
  const doc=new DOMParser().parseFromString(strFromU8(parts[file]),'application/xml');
  for(const row of doc.getElementsByTagNameNS(A,'tr'))row.setAttribute('h','313731');
  for(const col of doc.getElementsByTagNameNS(A,'gridCol'))col.setAttribute('w','793527');
  for(const props of doc.getElementsByTagNameNS(A,'tcPr'))for(const [name,value] of [['marL','76200'],['marR','76200'],['marT','38100'],['marB','38100'],['anchor','ctr']])props.setAttribute(name,value);
  doc.getElementsByTagNameNS('*','graphicFrame')[0].getElementsByTagNameNS(A,'ext')[0].setAttribute('cy','3514131');
  parts[file]=strToU8(new XMLSerializer().serializeToString(doc));
  const source=zipSync(parts);assert.deepEqual(rowHeights(source),Array(11).fill(313731));
  const parsed=await readPptx(source);assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const table=parsed.model.slides[0].nodes.find(node=>node.kind==='table');
  assert.ok(Math.abs(table.boxCssPx.h-3451041/9525)<.001);
  const html=exportHtml(parsed.model);assert.equal(html.status,'generated',JSON.stringify(html.diagnostics));
  return html.html;
 })();
}
async function render(html){
 runtime??=await createBrowserRuntime({capture:false});
 const measured=await measureInput(await readInput({html}),runtime);
 assert.deepEqual(measured.diagnostics.filter(item=>item.severity==='error'),[],JSON.stringify(measured.diagnostics));
 const output=await exportPptx(measured);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
 return {bytes:output.pptxBytes,measured};
}

test('unaltered table retains its original row grid despite browser redistribution',async()=>{
 const html=await fixture(),{bytes}=await render(html);
 assert.deepEqual(rowHeights(bytes),Array(11).fill(313731));
});

test('an edited row height is not replaced by the original row grid',async()=>{
 const html=await fixture(),edited=html.replace(/<tr style="height:[^"]+"/,'<tr style="height:25%"');assert.notEqual(edited,html);
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('even a same-size text edit is not replaced by the original row grid',async()=>{
 const html=await fixture(),edited=html.replace('Header','Title');assert.notEqual(edited,html);
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('edited row-grid metadata does not override the visible table',async()=>{
 const html=await fixture(),match=/data-pptx-table-grid="([^"]+)"/.exec(html);assert.ok(match);
 const metadata=JSON.parse(match[1].replaceAll('&quot;','"').replaceAll('&amp;','&'));
 metadata.rows[0]+=1;metadata.rows[1]-=1;
 const edited=html.replace(match[1],JSON.stringify(metadata).replaceAll('"','&quot;'));
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],323256);
});

test('extra edited cell content keeps the expanded visible table height',async()=>{
 const html=await fixture(),edited=html.replace('Header','Header extra<br>More<br>Content<br>Lines');assert.notEqual(edited,html);
 const {bytes,measured}=await render(edited);
 assert.ok(measured.diagnostics.some(item=>item.code==='TABLE_HEIGHT_EXPANDED'));
 assert.ok(rowHeights(bytes)[0]>313731);
});

test('stylesheet changes to row dimensions are respected',async()=>{
 const html=await fixture(),edited=html.replace('</style>','tr:first-child{height:70px!important}</style>');assert.notEqual(edited,html);
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('ancestor stylesheet changes to inherited text styling prevent stale grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('</style>','body{font-size:24px!important;line-height:2!important}</style>');
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('ancestor inline changes to inherited text styling prevent stale grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('<body>','<body style="line-height:2">');assert.notEqual(edited,html);
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('ancestor custom properties prevent stale grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('</style>','body{--table-layout-value:2}</style>');
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('ancestor line-breaking changes prevent stale grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('</style>','body{line-break:anywhere!important}</style>');
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('ancestor inline line-breaking changes prevent stale grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('<body>','<body style="line-break:anywhere">');assert.notEqual(edited,html);
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('a pseudo-element rule prevents restoration of an outdated row grid',async()=>{
 const html=await fixture(),edited=html.replace('</style>','tr:first-child td:first-child::before{content:"";display:block;height:1px}</style>');
 const {bytes}=await render(edited);
 assert.notEqual(rowHeights(bytes)[0],313731);
});

test('an unrelated pseudo-element rule does not prevent unchanged grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('</style>','.unrelated-logo::before{content:"";display:block;height:1px}</style>');
 const {bytes}=await render(edited);
 assert.deepEqual(rowHeights(bytes),Array(11).fill(313731));
});

test('an inactive print-only table rule does not prevent unchanged grid restoration',async()=>{
 const html=await fixture(),edited=html.replace('</style>','@media print{td::before{content:"";display:block;height:1px}}</style>');
 const {bytes}=await render(edited);
 assert.deepEqual(rowHeights(bytes),Array(11).fill(313731));
});

test('generated local font aliases do not prevent preservation of an unchanged grid',async()=>{
 const html=await fixture(),withAlias=html.replace('</style>','@font-face{font-family:"Test Bold";src:local("Test Bold");font-weight:400;font-style:normal}</style>');
 const {bytes}=await render(withAlias);
 assert.deepEqual(rowHeights(bytes),Array(11).fill(313731));
});
