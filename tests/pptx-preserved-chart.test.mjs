import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {DOMParser} from '@xmldom/xmldom';
import {addNativeChart} from '../src/html-to-pptx/write-chart.mjs';
import {readChartPackage} from '../src/html-to-pptx/read-chart.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {createPackageBudget} from '../src/html-to-pptx/package-budget.mjs';
import {capturePreservedChart,validatePreservedChart,applyPreservedCharts} from '../src/html-to-pptx/preserved-chart.mjs';

const C='http://schemas.openxmlformats.org/drawingml/2006/chart';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL='http://schemas.openxmlformats.org/package/2006/relationships';
const P='http://schemas.openxmlformats.org/presentationml/2006/main';
const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGOQTDkBAAHfAUZ76qvRAAAAAElFTkSuQmCC','base64');
const xml=part=>new DOMParser().parseFromString(strFromU8(part),'application/xml');
const elements=(node,ns,name)=>[...node.getElementsByTagNameNS(ns,name)];
const context=()=>({budget:createPackageBudget(),contentTypeFor:p=>p.endsWith('.xlsx')?'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':p.endsWith('.xml')?'application/vnd.openxmlformats-officedocument.drawingml.chart+xml':null});
let fixturePromise;
async function fixture(){
 fixturePromise??=(async()=>{
  const ppt=new PptxGenJS(),slide=ppt.addSlide();ppt.layout='LAYOUT_WIDE';
  addNativeChart(slide,{id:'fixture',kind:'chart',boxCssPx:{x:96,y:96,w:400,h:300},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Series',values:[10,20],color:'#1976d2'}],title:'Fixture',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
  return unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
 })();
 return {...await fixturePromise};
}
async function target(){
 const ppt=new PptxGenJS(),slide=ppt.addSlide();ppt.layout='LAYOUT_WIDE';
 addNativeChart(slide,{id:'existing',kind:'chart',boxCssPx:{x:96,y:96,w:200,h:150},style:{fontFamily:'Arial',fontSize:16},content:{type:'bar',categories:['A','B'],series:[{name:'Existing',values:[1,2],color:'#1976d2'}],title:'Existing',legend:true,axes:{}}},{pointScale:.75,resolveFont:()=>({fontFace:'Arial'})});
 slide.addImage({x:4,y:1,w:3,h:2,data:'data:image/png;base64,'+png.toString('base64'),objectName:'candidate'});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
 const pic=elements(xml(parts['ppt/slides/slide1.xml']),P,'pic')[0];
 return {parts,id:Number(elements(pic,P,'cNvPr')[0].getAttribute('id'))};
}
const captured=async()=>capturePreservedChart(await fixture(),'ppt/charts/chart1.xml',png,context());

test('validated chart and workbook are restored as a native chart without relation collisions',async()=>{
 const payload=await captured(),validated=validatePreservedChart(payload),{parts,id}=await target();
 assert.ok(validated.chartBytes.length>0&&validated.workbookBytes.length>0);
 const output=unzipSync(applyPreservedCharts(zipSync(parts),[{slideNumber:1,objectId:id,payload}]));
 const slide=xml(output['ppt/slides/slide1.xml']),frames=elements(slide,P,'graphicFrame');
 assert.equal(frames.length,2);assert.equal(elements(slide,P,'pic').length,0);
 const frame=frames.find(item=>Number(elements(item,P,'cNvPr')[0].getAttribute('id'))===id);
 assert.ok(frame);const chart=elements(frame,C,'chart')[0],rid=chart.getAttributeNS(R,'id');
 const rels=xml(output['ppt/slides/_rels/slide1.xml.rels']);
 const link=elements(rels,REL,'Relationship').find(item=>item.getAttribute('Id')===rid);
 assert.equal(link.getAttribute('Type'),R+'/chart');
 const chartPath='ppt/'+link.getAttribute('Target').replace(/^\.\.\//,'');
 assert.deepEqual(Buffer.from(output[chartPath]),validated.chartBytes);
 const chartRelPath=chartPath.replace('charts/','charts/_rels/')+'.rels';
 const chartLink=elements(xml(output[chartRelPath]),REL,'Relationship')[0];
 const workbookPath='ppt/'+chartLink.getAttribute('Target').replace(/^\.\.\//,'');
 assert.deepEqual(Buffer.from(output[workbookPath]),validated.workbookBytes);
 const existingCharts=Object.keys(parts).filter(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name));
 assert.equal(existingCharts.length,1);assert.ok(!existingCharts.includes(chartPath));
 assert.ok(output[existingCharts[0]]);
});

test('changed preview and cropping block preservation instead of replacing the edit',async()=>{
 const payload=await captured(),{parts,id}=await target();
 const image=Object.keys(parts).find(k=>/^ppt\/media\//.test(k)&&Buffer.from(parts[k]).equals(png));assert.ok(image);
 parts[image]=Buffer.from('changed image');
 assert.throws(()=>applyPreservedCharts(zipSync(parts),[{slideNumber:1,objectId:id,payload}]),/미리보기/);
 const fresh=await target(),key='ppt/slides/slide1.xml';
 fresh.parts[key]=strToU8(strFromU8(fresh.parts[key]).replace('<a:stretch>','<a:srcRect l="10000"/><a:stretch>'));
 assert.throws(()=>applyPreservedCharts(zipSync(fresh.parts),[{slideNumber:1,objectId:fresh.id,payload}]),/자르기|미리보기/);
});

test('untrusted payloads cannot add active links, alter data, or smuggle an external workbook',async()=>{
 const payload=await captured();
 const chart=Buffer.from(payload.chartXml,'base64').toString('utf8');
 const withLink=chart.replace('<c:chart>','<c:chart><a:hlinkClick action="ppaction://macro?name=bad"/>');
 assert.notEqual(withLink,chart);
 assert.throws(()=>validatePreservedChart({...payload,chartXml:Buffer.from(withLink).toString('base64')}));
 const changed=chart.replace('<c:v>10</c:v>','<c:v>999</c:v>');assert.notEqual(changed,chart);
 assert.throws(()=>validatePreservedChart({...payload,chartXml:Buffer.from(changed).toString('base64')}));
 const workbook=unzipSync(Buffer.from(payload.workbook,'base64'));
 const relKey='xl/_rels/workbook.xml.rels',rel=strFromU8(workbook[relKey]);
 workbook[relKey]=strToU8(rel.replace('Target="worksheets/','TargetMode="External" Target="https://example.invalid/'));
 assert.notEqual(strFromU8(workbook[relKey]),rel);
 assert.throws(()=>validatePreservedChart({...payload,workbook:Buffer.from(zipSync(workbook)).toString('base64')}));
 const macro=unzipSync(Buffer.from(payload.workbook,'base64'));macro['xl/vbaProject.bin']=new Uint8Array([1,2,3]);
 assert.throws(()=>validatePreservedChart({...payload,workbook:Buffer.from(zipSync(macro)).toString('base64')}));
 const traversal=unzipSync(Buffer.from(payload.workbook,'base64'));traversal['../outside.xml']=strToU8('<data/>');
 assert.throws(()=>validatePreservedChart({...payload,workbook:Buffer.from(zipSync(traversal)).toString('base64')}));
 assert.throws(()=>validatePreservedChart({...payload,chartXml:payload.chartXml+'\n'}));
});

test('source relations and destination object IDs must be unambiguous',async()=>{
 const original=await fixture(),key='ppt/charts/_rels/chart1.xml.rels',before=strFromU8(original[key]);
 original[key]=strToU8(before.replace('</Relationships>','<Relationship Id="bad" Type="'+R+'/package" Target="https://example.invalid/x.xlsx" TargetMode="External"/></Relationships>'));
 assert.throws(()=>capturePreservedChart(original,'ppt/charts/chart1.xml',png,context()));
 const payload=await captured(),{parts,id}=await target();
 assert.throws(()=>applyPreservedCharts(zipSync(parts),[{slideNumber:1,objectId:id,payload},{slideNumber:1,objectId:id,payload}]));
 assert.throws(()=>applyPreservedCharts(zipSync(parts),[{slideNumber:1,objectId:999,payload}]));
});

async function literalFixture(number='1.234567890123456789'){
 const parts=await fixture(),key='ppt/charts/chart1.xml',before=strFromU8(parts[key]);
 parts[key]=strToU8(before
  .replace(/<c:tx>\s*<c:strRef>[\s\S]*?<\/c:strRef>\s*<\/c:tx>/,'<c:tx><c:v>Series</c:v></c:tx>')
  .replace(/<c:multiLvlStrRef>[\s\S]*?<\/c:multiLvlStrRef>/,'<c:strLit><c:ptCount val="2"/><c:pt idx="1"><c:v>B</c:v></c:pt><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit>')
  .replace(/<c:numRef>[\s\S]*?<\/c:numRef>/,`<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>${number}</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numLit>`)
  .replace(/<c:externalData\b[\s\S]*?<\/c:externalData>/,''));
 assert.notEqual(strFromU8(parts[key]),before);
 delete parts['ppt/charts/_rels/chart1.xml.rels'];
 for(const name of Object.keys(parts))if(name.endsWith('.xlsx'))delete parts[name];
 return parts;
}

test('literal chart gains an internal workbook with original numeric strings and editable references',async()=>{
 const original='1.234567890123456789',parts=await literalFixture(original);
 const payload=capturePreservedChart(parts,'ppt/charts/chart1.xml',png,context());
 assert.equal(payload.generatedWorkbook,true);assert.equal(payload.precisionRisk,true);
 assert.throws(()=>validatePreservedChart({...payload,precisionRisk:false}));
 const validated=validatePreservedChart(payload),chart=xml(validated.chartBytes);
 assert.equal(elements(chart,C,'numLit').length,0);
 assert.equal(elements(chart,C,'numRef').length,1);
 const cache=elements(chart,C,'numCache')[0];
 assert.deepEqual(elements(cache,C,'v').map(n=>n.textContent),[original,'20']);
 const workbook=unzipSync(validated.workbookBytes),sheet=xml(workbook['xl/worksheets/sheet1.xml']);
 const spreadsheet='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
 const cells=elements(sheet,spreadsheet,'c'),numberCell=cells.find(cell=>elements(cell,spreadsheet,'v')[0]?.textContent===original);
 assert.ok(numberCell);assert.equal(elements(numberCell,spreadsheet,'v')[0].textContent,original);
 const changedWorkbook={...workbook},sheetText=strFromU8(workbook['xl/worksheets/sheet1.xml']);
 changedWorkbook['xl/worksheets/sheet1.xml']=strToU8(sheetText.replace(original,'7.25'));
 const changedChart=strFromU8(validated.chartBytes).replace(original,'7.25');
 const changedPayload={...payload,chartXml:Buffer.from(changedChart).toString('base64'),workbook:Buffer.from(zipSync(changedWorkbook)).toString('base64'),precisionRisk:false};
 assert.doesNotThrow(()=>validatePreservedChart(changedPayload));
 assert.throws(()=>validatePreservedChart({...changedPayload,workbook:payload.workbook}));
 const dest=await target();assert.doesNotThrow(()=>applyPreservedCharts(zipSync(dest.parts),[{slideNumber:1,objectId:dest.id,payload}]));
});

test('invalid literal data is rejected and low precision values do not produce a precision warning',async()=>{
 const safe=await literalFixture('1.25');
 assert.equal(capturePreservedChart(safe,'ppt/charts/chart1.xml',png,context()).precisionRisk,false);
 const unsafe=await literalFixture('NaN');
 assert.throws(()=>capturePreservedChart(unsafe,'ppt/charts/chart1.xml',png,context()));
 const underflow=await literalFixture('1e-400');
 assert.throws(()=>capturePreservedChart(underflow,'ppt/charts/chart1.xml',png,context()));
});

test('precision warning survives a second PPTX cycle and removal of its HTML marker',async()=>{
 const parts=await literalFixture(),render=async (_bytes,charts)=>charts.map(chart=>({...chart,bytes:png}));
 const first=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:render});
 assert.equal(first.status,'parsed',JSON.stringify(first.diagnostics));
 assert.equal(first.diagnostics.filter(d=>d.code==='PPTX_CHART_PRECISION_RISK').length,1);
 const runtime=await createBrowserRuntime({capture:false});
 try{
  const firstHtml=exportHtml(first.model).html,measured=await measureInput(await readInput({html:firstHtml}),runtime);
  assert.equal(measured.diagnostics.filter(d=>d.code==='PPTX_CHART_PRECISION_RISK').length,1);
  const exported=await exportPptx(measured);assert.equal(exported.status,'generated',JSON.stringify(exported.diagnostics));
  const second=await readPptx(exported.pptxBytes,{allowPartial:true},{renderChartImages:render});
  assert.equal(second.status,'parsed',JSON.stringify(second.diagnostics));assert.equal(second.diagnostics.filter(d=>d.code==='PPTX_CHART_PRECISION_RISK').length,1);
  const node=second.model.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='chart');assert.ok(node);
  assert.equal(node.content.preservedNative.payload.generatedWorkbook,undefined);assert.equal(node.content.preservedNative.payload.precisionRisk,true);
  const secondHtml=exportHtml(second.model).html,stripped=secondHtml.replace(',&quot;precisionRisk&quot;:true','');
  assert.notEqual(stripped,secondHtml,'synthetic HTML marker was not removed');
  const legacy=await measureInput(await readInput({html:stripped}),runtime);
  assert.equal(legacy.diagnostics.filter(d=>d.code==='PPTX_CHART_PRECISION_RISK').length,1,JSON.stringify(legacy.diagnostics));
 }finally{await runtime.close();}
});

test('a risky numeric workbook cell is detected even when chart cache and marker omit it',async()=>{
 const parts=await fixture(),path=Object.keys(parts).find(name=>name.endsWith('.xlsx')),workbook=unzipSync(parts[path]);
 const sheet='xl/worksheets/sheet1.xml',before=strFromU8(workbook[sheet]);
 workbook[sheet]=strToU8(before.replace('</sheetData>','<row r="4"><c r="A4"><v>1.234567890123456789</v></c></row></sheetData>'));
 assert.notEqual(strFromU8(workbook[sheet]),before);parts[path]=zipSync(workbook);
 const payload=capturePreservedChart(parts,'ppt/charts/chart1.xml',png,context());
 assert.equal(payload.precisionRisk,true);
 const legacy={...payload};delete legacy.precisionRisk;assert.equal(validatePreservedChart(legacy).precisionRisk,true);
 assert.throws(()=>validatePreservedChart({...legacy,precisionRisk:false}));
 const native=readChartPackage(parts,'ppt/charts/chart1.xml',{...context(),allowImageFallback:true});
 assert.equal(native.content,null);assert.equal(native.imageFallbackEligible,true,JSON.stringify(native.diagnostics));
});

test('an edited value outside a valid fixed axis is preserved as the original editable chart',async()=>{
 const parts=await fixture(),chartPath='ppt/charts/chart1.xml',before=strFromU8(parts[chartPath]);
 parts[chartPath]=strToU8(before.replace('<c:v>10</c:v>','<c:v>73.25</c:v>'));
 assert.notEqual(strFromU8(parts[chartPath]),before);
 const workbookPath=Object.keys(parts).find(name=>name.endsWith('.xlsx')),workbook=unzipSync(parts[workbookPath]);
 const sheet='xl/worksheets/sheet1.xml',sheetBefore=strFromU8(workbook[sheet]);
 workbook[sheet]=strToU8(sheetBefore.replace('<c r="B2"><v>10</v></c>','<c r="B2"><v>73.25</v></c>'));
 assert.notEqual(strFromU8(workbook[sheet]),sheetBefore);parts[workbookPath]=zipSync(workbook);
 const result=readChartPackage(parts,chartPath,{...context(),allowImageFallback:true});
 assert.equal(result.imageFallbackEligible,true,JSON.stringify(result.diagnostics));
 const render=async (_bytes,charts)=>charts.map(chart=>({...chart,bytes:png}));
 const imported=await readPptx(zipSync(parts),{allowPartial:true},{renderChartImages:render});
 assert.equal(imported.status,'parsed',JSON.stringify(imported.diagnostics));
 const node=imported.model.slides[0].nodes.find(item=>item.id==='fixture');
 assert.equal(node?.content?.preservedNative?.kind,'chart');
 assert.match(exportHtml(imported.model).html,/data-pptx-preserved=/);
 const payload=capturePreservedChart(parts,chartPath,png,context()),validated=validatePreservedChart(payload);
 assert.match(strFromU8(validated.chartBytes),/<c:v>73\.25<\/c:v>/);
 assert.match(strFromU8(validated.chartBytes),/<c:max val="20"\/>/);
 const dest=await target(),output=unzipSync(applyPreservedCharts(zipSync(dest.parts),[{slideNumber:1,objectId:dest.id,payload}]));
 const saved=Object.keys(output).filter(name=>/^ppt\/charts\/chart\d+\.xml$/.test(name)).map(name=>strFromU8(output[name]));
 assert.ok(saved.some(value=>value.includes('<c:v>73.25</c:v>')&&value.includes('<c:max val="20"/>')));
 const reimported=await readPptx(zipSync(output),{allowPartial:true},{renderChartImages:render});
 assert.equal(reimported.status,'parsed',JSON.stringify(reimported.diagnostics));
 assert.ok(reimported.model.slides[0].nodes.some(item=>item.content?.preservedNative?.kind==='chart'));
 const mismatch={...parts};mismatch[workbookPath]=(await fixture())[workbookPath];
 const invalid=readChartPackage(mismatch,chartPath,{...context(),allowImageFallback:true});
 assert.equal(invalid.imageFallbackEligible,false);assert.ok(invalid.diagnostics.some(item=>item.code==='CHART_DATA_MISMATCH'));
 const reversed={...parts};reversed[chartPath]=strToU8(strFromU8(parts[chartPath]).replace('<c:min val="0"/>','<c:min val="30"/>'));
 const badAxis=readChartPackage(reversed,chartPath,{...context(),allowImageFallback:true});
 assert.equal(badAxis.imageFallbackEligible,false);assert.ok(badAxis.diagnostics.some(item=>item.code==='INPUT_INVALID'));
 const reversedWithUnsupportedStyle={...reversed};reversedWithUnsupportedStyle[chartPath]=strToU8(strFromU8(reversed[chartPath]).replace('<c:barDir val="col"/>','<c:barDir val="bar"/>'));
 const hiddenBadAxis=readChartPackage(reversedWithUnsupportedStyle,chartPath,{...context(),allowImageFallback:true});
 assert.equal(hiddenBadAxis.imageFallbackEligible,false);assert.ok(hiddenBadAxis.diagnostics.some(item=>item.code==='INPUT_INVALID'));
});
