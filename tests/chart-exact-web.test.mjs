import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import PptxGenJS from 'pptxgenjs';
import {chromium} from 'playwright-core';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {inspectExactChartHtml,editExactChartHtml} from '../src/html-to-pptx/chart-exact-html.mjs';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
async function fixture(){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 addNativeChart(slide,{id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),chart='ppt/charts/chart1.xml',xml=strFromU8(parts[chart]);
 const changed=xml.replace(/<c:roundedCorners(?:\s+val="[^"]*")?\s*\/>/,'<c:roundedCorners val="1"/><c:style val="9"/>');assert.notEqual(changed,xml);parts[chart]=strToU8(changed);
 const parsed=await readPptx(zipSync(parts),{}, {renderChartImages:async(_,items)=>items.map(item=>({...item,bytes:png}))});
 assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));return exportHtml(parsed.model).html;
}
const chartActionRunner=async({input,operation})=>operation==='inspect-chart'?{view:inspectExactChartHtml(input.html,input)}:editExactChartHtml(input.html,input,{renderPreview:async()=>png});

test('chart editor changes an exact decimal and saves an editable PPT and the revised HTML',async t=>{
 let failExport=true;const calls=[];
 const conversionRunner=async options=>{calls.push(options.operation);if(options.operation==='export-pptx'&&failExport){failExport=false;throw Object.assign(new Error('temporary export failure'),{code:'JOB_FAILED',statusCode:500});}return runConversion(options);};
 const app=await createHtmlServer({port:0,chartActionRunner,conversionRunner}),browser=await chromium.launch({channel:'msedge',headless:true});
 t.after(async()=>{await browser.close();await app.close();});
 const context=await browser.newContext({acceptDownloads:true}),page=await context.newPage();t.after(()=>context.close());
 await page.goto(app.url);await page.locator('#html-file').setInputFiles({name:'chart.html',mimeType:'text/html',buffer:Buffer.from(await fixture())});
 await page.waitForFunction(()=>['analyzed','failed'].includes(document.querySelector('#status-badge').dataset.state),undefined,{timeout:120000});
 assert.equal(await page.locator('#status-badge').getAttribute('data-state'),'analyzed');
 await page.locator('#chart-exact-area > summary').click();await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
 const field=page.getByRole('textbox',{name:'Sheet1 B2 새 값'});await field.waitFor({timeout:60000});
 await field.fill('2.9876543210987654321');await page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'}).click();
 await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor({timeout:120000});
 const htmlDownload=page.waitForEvent('download');await page.locator('#save-edited-html').click();
 const html=await fs.readFile(await (await htmlDownload).path(),'utf8');
 const chart=inspectExactChartHtml(html,{slideId:'slide-1',nodeId:'chart'}),row=chart.rows.find(r=>r.cell==='B2');
 assert.equal(row.workbookValue,'2.9876543210987654321');assert.equal(row.chartValues[0].value,'2.9876543210987654321');
 const rejected=page.waitForResponse(response=>response.url().endsWith('/api/export'));
 await page.locator('#download-button').click();const failedResponse=await rejected;assert.equal(failedResponse.status(),500,`${JSON.stringify(calls)} ${await failedResponse.text()}`);
 await page.waitForFunction(()=>document.querySelector('#status-badge').dataset.state==='failed');
 const afterFailure=page.waitForEvent('download');await page.locator('#save-edited-html').click();
 const retained=await fs.readFile(await (await afterFailure).path(),'utf8');assert.equal(retained,html);
 const pptDownload=page.waitForEvent('download');await page.locator('#download-button').click();const file=await pptDownload;
 const parts=unzipSync(await fs.readFile(await file.path())),chartPath=Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));
 assert.match(strFromU8(parts[chartPath]),/2\.9876543210987654321/);
});
