import fs from 'node:fs/promises';
import {constants as fsConstants} from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import {createHash} from 'node:crypto';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import {DOMParser} from '@xmldom/xmldom';
import {openPptxPackage} from '../src/html-to-pptx/pptx-package-reader.mjs';
import {readChartWorkbook} from '../src/html-to-pptx/chart-workbook.mjs';
import {validatePngStructure} from '../src/html-to-pptx/png-duotone.mjs';

const execute=promisify(execFile),renderScript=fileURLToPath(new URL('./compare-pptx-visual-render.ps1',import.meta.url)),pixelScript=fileURLToPath(new URL('./compare-pptx-visual-pixels.ps1',import.meta.url));
const invalid=reason=>Object.assign(new Error(reason),{reason});
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const usage='node scripts/compare-pptx-visual.mjs --source first.pptx --result second.pptx --slides 1,3-5 --out NEW_DIRECTORY';
function parseArgs(args){
 const values={};for(let i=0;i<args.length;i+=2){const flag=args[i],value=args[i+1];if(!['--source','--result','--slides','--out'].includes(flag)||!value||value.startsWith('--')||values[flag])throw invalid('USAGE');values[flag]=value;}
 if(!['--source','--result','--slides','--out'].every(key=>values[key]))throw invalid('USAGE');
 const slides=new Set();for(const part of values['--slides'].split(',')){const m=/^(\d+)(?:-(\d+))?$/.exec(part);if(!m)throw invalid('USAGE');const first=Number(m[1]),last=Number(m[2]??m[1]);if(first<1||last<first||last>200)throw invalid('USAGE');for(let n=first;n<=last;n++)slides.add(n);}
 return {source:values['--source'],result:values['--result'],out:values['--out'],slides:[...slides].sort((a,b)=>a-b)};
}
function checkedXml(bytes){
 let text;try{text=new TextDecoder('utf-8',{fatal:true}).decode(bytes);}catch{throw invalid('UNSAFE_INPUT');}
 if(/<!DOCTYPE|<!ENTITY/i.test(text))throw invalid('UNSAFE_INPUT');
 try{return new DOMParser({onError:()=>{throw invalid('UNSAFE_INPUT');}}).parseFromString(text,'application/xml');}catch{throw invalid('UNSAFE_INPUT');}
}
export async function inspectInput(file){
 if(path.extname(file).toLowerCase()!=='.pptx')throw invalid('UNSAFE_INPUT');
 const handle=await fs.open(file,'r');let bytes;
 try{const stat=await handle.stat();if(!stat.isFile()||stat.size<22||stat.size>64*1024*1024)throw invalid('UNSAFE_INPUT');bytes=await handle.readFile();}finally{await handle.close();}
 try{
  const pkg=openPptxPackage(bytes);
  for(const [name,content] of Object.entries(pkg.parts)){
   if(/\.(?:xml|rels)$/i.test(name))checkedXml(content);
   if(/^ppt\/embeddings\//i.test(name)&&!name.endsWith('/')){if(!/\.xlsx$/i.test(name))throw invalid('UNSAFE_INPUT');const workbook=readChartWorkbook(content,{budget:pkg.budget});if(workbook.diagnostics.some(item=>item.severity==='error'))throw invalid('UNSAFE_INPUT');}
  }
  const doc=pkg.xml('ppt/presentation.xml'),ids=[...doc.getElementsByTagNameNS('*','sldId')],rels=pkg.relationRecords('ppt/presentation.xml');
  if(!ids.length||ids.length>200)throw invalid('UNSAFE_INPUT');
  const relationship='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  for(const id of ids){const link=rels.get(id.getAttributeNS(relationship,'id'));if(!link||link.type!==relationship+'/slide'||!/^ppt\/slides\/[^/]+\.xml$/i.test(link.target)||!pkg.parts[link.target])throw invalid('UNSAFE_INPUT');}
  return {bytes,sha256:digest(bytes),slideCount:ids.length};
 }catch(error){if(error.reason==='UNSAFE_INPUT')throw error;throw invalid('UNSAFE_INPUT');}
}
function failureReason(error){
 const text=String(error?.stderr??'');
 for(const [marker,reason] of [['PPT_AGAIN_POWERPOINT_BUSY','POWERPOINT_BUSY'],['PPT_AGAIN_POWERPOINT_UNAVAILABLE','POWERPOINT_UNAVAILABLE'],['PPT_AGAIN_POWERPOINT_SECURITY_FAILED','POWERPOINT_SECURITY_FAILED'],['PPT_AGAIN_POWERPOINT_OPEN_FAILED','POWERPOINT_OPEN_FAILED'],['PPT_AGAIN_OUTPUT_EXISTS','OUTPUT_EXISTS']])if(text.includes(marker))return reason;
 return error?.code==='ENOENT'?'POWERPOINT_UNAVAILABLE':'POWERPOINT_EXPORT_FAILED';
}
const psLiteral=value=>"'"+value.replaceAll("'","''")+"'";
async function runPowerShell(script,args){
 const source=await fs.readFile(script,'utf8'),named=args.map((value,index)=>index%2===0?value:psLiteral(value)).join(' ');
 const command=`& {\n${source}\n} ${named}`;
 return execute('powershell.exe',['-NoProfile','-NonInteractive','-EncodedCommand',Buffer.from(command,'utf16le').toString('base64')],{windowsHide:true,maxBuffer:256*1024});
}
async function cleanupPrivate(dir,files){
 let retained=false;
 for(const name of files)try{await fs.unlink(path.join(dir,name));}catch(error){if(error.code!=='ENOENT')retained=true;}
 try{await fs.rmdir(dir);}catch(error){if(error.code!=='ENOENT')retained=true;}
 return retained;
}
const reasonMessages={
 USAGE:'입력 파일 두 개, 장표 번호와 새 출력 폴더를 지정해 주세요.',
 OUTPUT_EXISTS:'출력 폴더가 이미 있습니다. 덮어쓰지 않도록 새 폴더를 지정해 주세요.',
 INPUT_INVALID:'입력 파일 또는 출력 경로를 확인할 수 없습니다.',
 UNSAFE_INPUT:'입력 PPTX 또는 내장 통합 문서의 안전한 구조를 확인하지 못했습니다. 외부 연결, 매크로, 수식 등의 지원 여부를 확인해 주세요.',
 POWERPOINT_BUSY:'다른 PowerPoint 작업이 감지되어 비교를 시작하거나 계속하지 않았습니다.',
 POWERPOINT_UNAVAILABLE:'Windows PowerPoint를 사용할 수 없습니다.',
 POWERPOINT_SECURITY_FAILED:'PowerPoint에서 매크로 차단 설정을 확인하지 못했습니다.',
 POWERPOINT_OPEN_FAILED:'임시 복사본을 PowerPoint에서 열지 못했습니다.',
 POWERPOINT_EXPORT_FAILED:'장표 그림을 내보내지 못했습니다.',
 SLIDE_NOT_FOUND:'선택한 장표가 두 파일에 모두 존재하지 않습니다.',
 IMAGE_SIZE_MISMATCH:'두 장표 이미지의 크기가 달라 픽셀 차이율을 계산하지 않았습니다.',
 PIXEL_COMPARISON_FAILED:'장표 이미지의 픽셀을 비교하지 못했습니다.',
 NO_SLIDES_COMPARED:'선택한 장표의 차이율을 계산하지 못했습니다. 각 장표의 사유를 확인해 주세요.',
 REPORT_WRITE_FAILED:'결과 보고서를 저장하지 못했습니다.'
};
function describe(report){
 report.qualityAssessment='not_evaluated';
 report.note='픽셀 차이율은 시각 품질의 합격 여부를 판정하지 않습니다.';
 if(report.reason)report.message=reasonMessages[report.reason]??'비교를 실행하지 못했습니다.';
 for(const slide of report.slides??[])if(slide.reason)slide.message=reasonMessages[slide.reason]??'이 장표를 비교하지 못했습니다.';
 return report;
}
async function compare(options){
 let out,created=false,privateDir,privateFiles=[];let report={status:'not_run',reason:'INPUT_INVALID',slides:[]};
 try{
  const parent=await fs.realpath(path.dirname(path.resolve(options.out)));out=path.join(parent,path.basename(path.resolve(options.out)));
  try{await fs.lstat(out);throw invalid('OUTPUT_EXISTS');}catch(error){if(error.reason==='OUTPUT_EXISTS')throw error;if(error.code!=='ENOENT')throw error;}
  const [source,result]=await Promise.all([inspectInput(options.source),inspectInput(options.result)]);
  const selected=options.slides.map(number=>({slideNumber:number,...(number>source.slideCount||number>result.slideCount?{status:'not_run',reason:'SLIDE_NOT_FOUND'}:{})}));
  report={status:'not_run',reason:null,source:{sha256:source.sha256,slideCount:source.slideCount},result:{sha256:result.sha256,slideCount:result.slideCount},slides:selected};
  await fs.mkdir(out);created=true;
  const valid=selected.filter(slide=>!slide.status).map(slide=>slide.slideNumber);
  if(!valid.length){report.reason='SLIDE_NOT_FOUND';return report;}
  if(process.platform!=='win32'){report.reason='POWERPOINT_UNAVAILABLE';for(const slide of selected.filter(s=>!s.status))Object.assign(slide,{status:'not_run',reason:report.reason});return report;}
  privateDir=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-again-visual-'));
  const sourcePath=path.join(privateDir,'source.pptx'),resultPath=path.join(privateDir,'result.pptx'),requestPath=path.join(privateDir,'request.json'),renderPath=path.join(privateDir,'render-result.json');
  privateFiles=['source.pptx','result.pptx','request.json','render-result.json','pixel-request.json','pixel-result.json',...valid.flatMap(n=>[`source-${String(n).padStart(3,'0')}.png`,`result-${String(n).padStart(3,'0')}.png`])];
  await fs.writeFile(sourcePath,source.bytes,{flag:'wx'});await fs.writeFile(resultPath,result.bytes,{flag:'wx'});await fs.writeFile(requestPath,JSON.stringify({source:sourcePath,result:resultPath,slides:valid}),{flag:'wx'});
  try{await runPowerShell(renderScript,['-RequestPath',requestPath,'-OutputDir',privateDir]);}catch(error){report.reason=failureReason(error);for(const slide of selected.filter(s=>!s.status))Object.assign(slide,{status:'not_run',reason:report.reason});return report;}
  const records=JSON.parse(await fs.readFile(renderPath,'utf8'));if(!Array.isArray(records)||records.length!==valid.length*2)throw invalid('POWERPOINT_EXPORT_FAILED');
  const ready=[];
  for(const slide of selected.filter(s=>!s.status)){
   const a=records.filter(r=>r.side==='source'&&r.slideNumber===slide.slideNumber),b=records.filter(r=>r.side==='result'&&r.slideNumber===slide.slideNumber);
   if(a.length!==1||b.length!==1)throw invalid('POWERPOINT_EXPORT_FAILED');
   const left=a[0],right=b[0];slide.sourceSizePoints={width:left.slideWidthPoints,height:left.slideHeightPoints};slide.resultSizePoints={width:right.slideWidthPoints,height:right.slideHeightPoints};
   if(left.errorCode||right.errorCode){Object.assign(slide,{status:'not_run',reason:left.errorCode??right.errorCode});continue;}
   const n=String(slide.slideNumber).padStart(3,'0'),expectedA=`source-${n}.png`,expectedB=`result-${n}.png`;
   if(left.file!==expectedA||right.file!==expectedB)throw invalid('POWERPOINT_EXPORT_FAILED');
   const sourceImage=await fs.readFile(path.join(privateDir,expectedA)),resultImage=await fs.readFile(path.join(privateDir,expectedB));
   if(sourceImage.length>16*1024*1024||resultImage.length>16*1024*1024)throw invalid('POWERPOINT_EXPORT_FAILED');validatePngStructure(sourceImage);validatePngStructure(resultImage);
   const outputA=`slide-${n}-source.png`,outputB=`slide-${n}-result.png`;
   await fs.copyFile(path.join(privateDir,expectedA),path.join(out,outputA),fsConstants.COPYFILE_EXCL);await fs.copyFile(path.join(privateDir,expectedB),path.join(out,outputB),fsConstants.COPYFILE_EXCL);
   slide.sourceImage=outputA;slide.resultImage=outputB;ready.push({slide,source:path.join(privateDir,expectedA),result:path.join(privateDir,expectedB)});
  }
  if(ready.length){
   const requests=path.join(privateDir,'pixel-request.json'),pixels=path.join(privateDir,'pixel-result.json');await fs.writeFile(requests,JSON.stringify(ready.map(({source,result})=>({source,result}))),{flag:'wx'});
   try{await runPowerShell(pixelScript,['-RequestPath',requests,'-ResultPath',pixels]);const rows=JSON.parse(await fs.readFile(pixels,'utf8'));if(!Array.isArray(rows)||rows.length!==ready.length)throw Error('rows');for(const [i,item] of ready.entries())Object.assign(item.slide,rows[i]);}
   catch{for(const item of ready)Object.assign(item.slide,{status:'not_run',reason:'PIXEL_COMPARISON_FAILED'});}
  }
  const count=selected.filter(s=>s.status==='compared').length;report.status=count===selected.length?'compared':count?'partial':'not_run';report.reason=count?null:'NO_SLIDES_COMPARED';return report;
 }catch(error){report={...report,status:'not_run',reason:error.reason??(error.code==='EEXIST'?'OUTPUT_EXISTS':'INPUT_INVALID')};return report;}
 finally{
  if(privateDir&&await cleanupPrivate(privateDir,privateFiles)){report.temporaryFilesRetained=privateDir;}
  describe(report);
  if(created)try{await fs.writeFile(path.join(out,'report.json'),JSON.stringify(report,null,2)+'\n',{flag:'wx'});}catch{report.status='not_run';report.reason='REPORT_WRITE_FAILED';describe(report);}
 }
}
if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url)){
 if(process.argv.length===3&&process.argv[2]==='--help'){console.log(usage);}
 else {let report;try{report=await compare(parseArgs(process.argv.slice(2)));}catch(error){report={status:'not_run',reason:error.reason??'INPUT_INVALID',slides:[]};}console.log(JSON.stringify(describe(report)));if(report.status!=='compared')process.exitCode=1;}
}
