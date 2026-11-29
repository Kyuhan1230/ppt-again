import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {chromium} from 'playwright-core';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {inspectExactChartHtml,editExactChartHtml} from '../src/html-to-pptx/chart-exact-html.mjs';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';
import {createTestSession} from './http-session.mjs';

const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');

async function fixture(){
  const ppt=new PptxGenJS(),slide=ppt.addSlide();
  addNativeChart(slide,{
    id:'chart',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},
    content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}
  },{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
  const chartPath=Object.keys(parts).find(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));
  assert.ok(chartPath);
  const xml=strFromU8(parts[chartPath]),changed=xml.replace(/<c:roundedCorners(?:\s+val="[^"]*")?\s*\/>/,'<c:roundedCorners val="1"/><c:style val="9"/>');
  assert.notEqual(changed,xml);parts[chartPath]=strToU8(changed);
  const parsed=await readPptx(zipSync(parts),{}, {renderChartImages:async(_,items)=>items.map(item=>({...item,bytes:png}))});
  assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  return exportHtml(parsed.model).html.replace('</body>','<img src="a.png" style="display:none"><img src="b.png" style="display:none"></body>');
}

test('chart reanalysis retains each uploaded path even when file bytes are identical',{timeout:120000},async()=>{
  const chartActionRunner=async({input,operation})=>operation==='inspect-chart'
    ?{view:inspectExactChartHtml(input.html,input)}
    :editExactChartHtml(input.html,input,{renderPreview:async()=>png});
  const app=await createHtmlServer({port:0,chartActionRunner,errorLogger:async()=>{},conversionLogger:async()=>{}});
  try{
    const request=await createTestSession(app.url);
    const post=(path,body)=>request(path,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
    const html=await fixture();
    const analyzed=await post('/api/analyze',{html,fileName:'fixture.html',assets:[
      {path:'a.png',mime:'image/png',base64:png.toString('base64')},
      {path:'b.png',mime:'image/png',base64:png.toString('base64')}
    ]});
    const job=await analyzed.json();assert.equal(analyzed.status,200,JSON.stringify(job));
    assert.equal(job.editableCharts.length,1);
    const inspected=await post('/api/chart-inspect',{jobId:job.id,chartIndex:0}),initial=await inspected.json();
    assert.equal(inspected.status,200,JSON.stringify(initial));
    const edited=await post('/api/chart-edit',{jobId:job.id,chartIndex:0,expectedFingerprint:initial.fingerprint,
      edits:[{sheet:'Sheet1',cell:'B2',value:'2.9876543210987654321'}]});
    const result=await edited.json();assert.equal(edited.status,200,JSON.stringify(result));
    assert.equal(result.changedCells,1);
    const download=await request(result.job.editedHtmlUrl);assert.equal(download.status,200);
    const updated=inspectExactChartHtml(await download.text(),{slideId:'slide-1',nodeId:'chart'});
    assert.equal(updated.rows.find(row=>row.cell==='B2').workbookValue,'2.9876543210987654321');
  }finally{await app.close();}
});

test('cancelling a later chart edit keeps the applied HTML and unapplied input',{timeout:120000},async()=>{
  let editCount=0,signalWaiting,signalAborted;
  const editWaiting=new Promise(resolve=>{signalWaiting=resolve;});
  const editAborted=new Promise(resolve=>{signalAborted=resolve;});
  const chartActionRunner=async({input,operation,signal})=>{
    if(operation==='inspect-chart')return {view:inspectExactChartHtml(input.html,input)};
    if(++editCount===1)return editExactChartHtml(input.html,input,{renderPreview:async()=>png});
    signalWaiting();
    await new Promise((resolve,reject)=>{
      const abort=()=>{signalAborted();reject(Object.assign(new Error('cancelled'),{code:'JOB_CANCELLED'}));};
      if(signal.aborted)abort();else signal.addEventListener('abort',abort,{once:true});
    });
  };
  const app=await createHtmlServer({port:0,chartActionRunner,errorLogger:async()=>{},conversionLogger:async()=>{}});
  const browser=await chromium.launch({channel:'msedge',headless:true});
  try{
    const page=await browser.newPage();await page.goto(app.url);
    await page.locator('#assets').setInputFiles([
      {name:'a.png',mimeType:'image/png',buffer:png},{name:'b.png',mimeType:'image/png',buffer:png}
    ]);
    await page.locator('#html-file').setInputFiles({name:'fixture.html',mimeType:'text/html',buffer:Buffer.from(await fixture())});
    await page.waitForFunction(()=>['analyzed','failed'].includes(document.querySelector('#status-badge').dataset.state),undefined,{timeout:90000});
    assert.equal(await page.locator('#status-badge').getAttribute('data-state'),'analyzed');
    await page.locator('#chart-exact-area > summary').click();
    await page.getByRole('button',{name:'차트 숫자 원문 열기'}).click();
    const field=page.getByLabel('Sheet1 B2 새 값'),save=page.getByRole('button',{name:'수정하고 미리보기 새로 만들기'});
    await field.fill('2.5');
    const applied=page.waitForResponse(response=>new URL(response.url()).pathname==='/api/chart-edit'&&response.status()===200);
    await save.click();
    const {job}=await (await applied).json();
    await page.getByText('수정한 숫자와 새 미리보기를 반영했습니다.').waitFor({timeout:90000});
    const before=await page.request.get(new URL(job.editedHtmlUrl,app.url).href);assert.equal(before.status(),200);
    const appliedHtml=await before.text();
    await field.fill('3.8');await save.click();await editWaiting;
    await page.locator('#cancel-button').click();await editAborted;
    await page.waitForFunction(()=>!document.querySelector('#analyze-button').disabled&&document.querySelector('#cancel-button').disabled);
    const after=await page.request.get(new URL(job.editedHtmlUrl,app.url).href);
    assert.equal(after.status(),200);assert.equal(await after.text(),appliedHtml);
    assert.equal((await page.request.get(new URL(`/api/jobs/${job.id}`,app.url).href)).status(),200);
    assert.equal(await field.inputValue(),'3.8');
    const original=inspectExactChartHtml(appliedHtml,{slideId:'slide-1',nodeId:'chart'});
    assert.equal(original.rows.find(row=>row.cell==='B2').workbookValue,'2.5');
  }finally{await browser.close();await app.close();}
});
