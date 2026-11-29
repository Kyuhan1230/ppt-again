import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {spawnSync} from 'node:child_process';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';

const cli=path.resolve('src/html-to-pptx/cli.mjs');
const run=(...args)=>spawnSync(process.execPath,[cli,...args],{encoding:'utf8',timeout:180000});
const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
async function folder(t){const dir=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-cli-integrated-'));t.after(()=>fs.rm(dir,{recursive:true,force:true}));return dir;}

test('partial export and document pagination cannot be combined',()=>{
 const result=run('convert','not-a-file.html','--output','not-a-file.pptx','--partial','--scope','document','--page-mode','paginate');
 assert.equal(result.status,2);assert.match(result.stderr,/Usage: ppt-again convert/);
});

test('partial conversion exports only safe slides while retaining original slide diagnostics',async t=>{
 const dir=await folder(t),input=path.join(dir,'slides.html'),output=path.join(dir,'partial.pptx');
 const html='<section data-slide style="width:800px;height:600px;font:20px Arial;background:linear-gradient(to right,#101010,#303030)"><p>First slide</p></section><section data-slide style="width:800px;height:600px;font:20px Arial"><p style="filter:blur(2px)">Unsupported slide</p></section><section data-slide style="width:800px;height:600px;font:20px Arial"><p>Last slide</p></section>';
 await fs.writeFile(input,html);
 let result=run('convert',input,'--output',output,'--json');assert.equal(result.status,1);await assert.rejects(fs.access(output));
 result=run('convert',input,'--output',output,'--partial','--json');assert.equal(result.status,0,result.stderr||result.stdout);
 const report=JSON.parse(result.stdout);assert.equal(report.partial,true);assert.equal(report.downloadSlideCount,2);assert.deepEqual(report.excludedSlideNumbers,[2]);assert.ok(report.diagnostics.some(d=>d.severity==='error'&&d.slideNumber===2));assert.equal(report.logSaved,true);
 const parts=unzipSync(await fs.readFile(output)),slides=Object.keys(parts).filter(name=>/^ppt\/slides\/slide\d+\.xml$/.test(name)).sort().map(name=>strFromU8(parts[name]));
 assert.equal(slides.length,2);assert.match(slides[0],/First slide/);assert.match(slides[0],/<a:blip\b/);assert.match(slides[1],/Last slide/);assert.equal(await fs.readFile(input,'utf8'),html);
});

test('partial conversion cannot bypass structural input errors',async t=>{
 const dir=await folder(t),input=path.join(dir,'slides.html'),output=path.join(dir,'partial.pptx');
 await fs.writeFile(input,'<section data-slide id="same" style="width:800px;height:600px"><p>First</p></section><section data-slide id="same" style="width:800px;height:600px"><p style="filter:blur(2px)">Blocked</p></section>');
 const result=run('convert',input,'--output',output,'--partial','--json');assert.equal(result.status,1);await assert.rejects(fs.access(output));
});

async function chartHtml(){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),chart=Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));
 parts[chart]=strToU8(strFromU8(parts[chart]).replace('<c:v>10</c:v>','<c:v>1.234567890123456789</c:v>'));
 const wp=Object.keys(parts).find(name=>name.endsWith('.xlsx')),workbook=unzipSync(parts[wp]),sheet='xl/worksheets/sheet1.xml';
 workbook[sheet]=strToU8(strFromU8(workbook[sheet]).replace('<c r="B2"><v>10</v></c>','<c r="B2"><v>1.2345678901234567</v></c>'));parts[wp]=zipSync(workbook);
 const parsed=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:async (_bytes,requests)=>requests.map(request=>({...request,bytes:png}))});
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));return exportHtml(parsed.model).html;
}

test('chart commands inspect exact numeric strings and preserve source for a no-change edit',async t=>{
 const dir=await folder(t),input=path.join(dir,'chart.html'),out=path.join(dir,'edited.html'),edits=path.join(dir,'edits.json'),html=await chartHtml();await fs.writeFile(input,html);
 let result=run('chart-inspect',input,'--json');assert.equal(result.status,0,result.stdout||result.stderr);let report=JSON.parse(result.stdout);assert.equal(report.charts.length,1);assert.equal(report.charts[0].index,1);
 result=run('chart-inspect',input,'--chart','1','--json');assert.equal(result.status,0,result.stdout||result.stderr);report=JSON.parse(result.stdout);const row=report.view.rows.find(item=>item.cell==='B2');assert.equal(row.workbookValue,'1.2345678901234567');assert.equal(row.chartValues[0].value,'1.234567890123456789');assert.equal(row.differs,true);
 await fs.writeFile(edits,JSON.stringify({expectedFingerprint:report.view.fingerprint,edits:[]}));
 result=run('chart-edit',input,'--chart','1','--edits',edits,'--output',out,'--json');assert.equal(result.status,0,result.stdout||result.stderr);assert.equal(JSON.parse(result.stdout).changedCells,0);assert.equal(JSON.parse(result.stdout).logSaved,true);assert.equal(await fs.readFile(out,'utf8'),html);assert.equal(await fs.readFile(input,'utf8'),html);
 result=run('chart-edit',input,'--chart','1','--edits',edits,'--output',out,'--json');assert.equal(result.status,1);assert.equal(JSON.parse(result.stdout).code,'OUTPUT_EXISTS');assert.equal(await fs.readFile(out,'utf8'),html);
});

test('chart edit rejects stale fingerprints and leaves no output',async t=>{
 const dir=await folder(t),input=path.join(dir,'chart.html'),out=path.join(dir,'edited.html'),edits=path.join(dir,'edits.json'),html=await chartHtml();await fs.writeFile(input,html);
 await fs.writeFile(edits,JSON.stringify({expectedFingerprint:'0'.repeat(64),edits:[{sheet:'Sheet1',cell:'B2',value:'2.1234567890123456789'}]}));
 const result=run('--json','chart-edit',input,'--chart','1','--edits',edits,'--output',out);assert.equal(result.status,1,result.stdout||result.stderr);assert.equal(JSON.parse(result.stdout).code,'CHART_EDIT_CONFLICT');assert.equal(JSON.parse(result.stdout).logSaved,true);await assert.rejects(fs.access(out));assert.equal(await fs.readFile(input,'utf8'),html);
});

test('PowerPoint refreshes the preview after a CLI exact decimal edit',{skip:process.platform!=='win32'||process.env.PPT_AGAIN_OFFICE_TEST!=='1'},async t=>{
 const dir=await folder(t),input=path.join(dir,'chart.html'),output=path.join(dir,'edited.html'),edits=path.join(dir,'edits.json'),html=await chartHtml();await fs.writeFile(input,html);
 let result=run('chart-inspect',input,'--chart','1','--json');assert.equal(result.status,0,result.stdout||result.stderr);const view=JSON.parse(result.stdout).view,value='2.9876543210987654321';
 await fs.writeFile(edits,JSON.stringify({expectedFingerprint:view.fingerprint,edits:[{sheet:'Sheet1',cell:'B2',value}]}));
 result=run('chart-edit',input,'--chart','1','--edits',edits,'--output',output,'--json');assert.equal(result.status,0,result.stdout||result.stderr);assert.equal(JSON.parse(result.stdout).changedCells,1);assert.equal(await fs.readFile(input,'utf8'),html);
 result=run('chart-inspect',output,'--chart','1','--json');assert.equal(result.status,0,result.stdout||result.stderr);const row=JSON.parse(result.stdout).view.rows.find(item=>item.cell==='B2');assert.equal(row.workbookValue,value);assert.equal(row.chartValues[0].value,value);
});
