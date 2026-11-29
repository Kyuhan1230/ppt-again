import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {createHash} from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import PptxGenJS from 'pptxgenjs';
import {applyNativeEquations,bindEquationPreview,validateNativeEquation} from './native-equations.mjs';
import {classifyPowerPointExportFailure} from './powerpoint-chart-images.mjs';
import {withPowerPointStartupRetry,STARTUP_BUSY_MARKER} from './powerpoint-startup-retry.mjs';

const execute=promisify(execFile);
const script=fileURLToPath(new URL('./powerpoint-chart-export.ps1',import.meta.url));
const failure=code=>Object.assign(new Error(code),{code});
const psLiteral=value=>`'${value.replaceAll("'","''")}'`;
const placeholder=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg==','base64');
const placeholderHash=createHash('sha256').update(placeholder).digest('hex');
const EMU=914400;

// Only already-sanitized equation shapes go into this private document. No
// source slide, macro, external relationship or chart workbook is copied.
export async function buildEquationPreviewPptx(equations){
 if(!Array.isArray(equations)||!equations.length||equations.length>100)throw failure('POWERPOINT_EXPORT_FAILED');
 const checked=equations.map(payload=>({payload,...validateNativeEquation(payload)}));
 if(checked.some(e=>e.themeDependencies.length||e.sourceBox.w/EMU>55||e.sourceBox.h/EMU>55))throw failure('POWERPOINT_EQUATION_THEME_OR_SIZE_UNSUPPORTED');
 const width=Math.max(2,...checked.map(e=>e.sourceBox.w/EMU+.5)),height=Math.max(2,...checked.map(e=>e.sourceBox.h/EMU+.5));
 const ppt=new PptxGenJS();ppt.defineLayout({name:'equation-preview',width,height});ppt.layout='equation-preview';
 const replacements=[],requests=[];
 for(const [i,e] of checked.entries()){
  const w=e.sourceBox.w/EMU,h=e.sourceBox.h/EMU,slide=ppt.addSlide();
  slide.addImage({data:`data:image/png;base64,${placeholder.toString('base64')}`,x:.25,y:.25,w,h});
  const preview={assetSha256:placeholderHash,width:w*96,height:h*96,opacity:1,crop:{left:0,right:0,top:0,bottom:0},appearance:{}};
  const equation=bindEquationPreview(e.payload,e.sourceBox,preview);
  replacements.push({pptSlideNumber:i+1,pptObjectId:2,equation,preview});requests.push({slideNumber:i+1,shapeId:2});
 }
 const raw=new Uint8Array(await ppt.write({outputType:'uint8array'}));
 return {bytes:applyNativeEquations(raw,replacements),requests};
}

// It intentionally reuses the chart renderer's sole-instance and macro guards
// under the same named mutex. The sole changed predicate permits only a text
// shape from the sanitized presentation; this path never reads ChartData.
export async function renderPowerPointEquationImages(equations){
 if(process.platform!=='win32')throw failure('POWERPOINT_UNAVAILABLE');
 const {bytes,requests}=await buildEquationPreviewPptx(equations);
 const dir=await fs.mkdtemp(path.join(os.tmpdir(),'ppt-again-equation-'));
 const input=path.join(dir,'source.pptx'),request=path.join(dir,'request.json'),resultPath=path.join(dir,'result.json'),outputs=requests.map((_,i)=>path.join(dir,`chart-${i+1}.png`));
 try{
  await fs.writeFile(input,bytes,{flag:'wx'});await fs.writeFile(request,JSON.stringify(requests),{flag:'wx'});
  const original=await fs.readFile(script,'utf8'),old='if(!$shape -or $shape.HasChart -ne -1)',replacement='if(!$shape -or (@(1,17) -notcontains [int]$shape.Type) -or $shape.HasTextFrame -ne -1)';
  const startupCheck="if(@(PowerPointProcesses).Count -ne 0){throw 'PPT_AGAIN_POWERPOINT_BUSY'}";
  if(original.split(old).length!==2||original.split(startupCheck).length!==2)throw failure('POWERPOINT_EQUATION_RENDERER_UNAVAILABLE');
  const source=original.replace(old,replacement).replace(startupCheck,`if(@(PowerPointProcesses).Count -ne 0){throw '${STARTUP_BUSY_MARKER}'}`);
  const command=`& {\n${source}\n} -InputPath ${psLiteral(input)} -RequestPath ${psLiteral(request)} -OutputDir ${psLiteral(dir)}`;
  try{await withPowerPointStartupRetry(()=>execute('powershell.exe',['-NoProfile','-NonInteractive','-EncodedCommand',Buffer.from(command,'utf16le').toString('base64')],{windowsHide:true,timeout:120000,maxBuffer:64*1024}));}
  catch(error){throw failure(classifyPowerPointExportFailure(error));}
  const records=JSON.parse(await fs.readFile(resultPath,'utf8'));if(!Array.isArray(records)||records.length!==requests.length)throw failure('POWERPOINT_EXPORT_FAILED');
  return await Promise.all(requests.map(async (item,i)=>{
   const record=records[i];if(record?.slideNumber!==item.slideNumber||record?.shapeId!==item.shapeId)throw failure('POWERPOINT_EXPORT_FAILED');
   if(record.errorCode)return {errorCode:record.errorCode};
   try{const stat=await fs.stat(outputs[i]);if(stat.size<24||stat.size>16*1024*1024)throw Error();const data=await fs.readFile(outputs[i]);
    if(!data.subarray(0,8).equals(Buffer.from([137,80,78,71,13,10,26,10]))||data.toString('ascii',12,16)!=='IHDR'||data.readUInt32BE(16)===0||data.readUInt32BE(20)===0)throw Error();
    return {bytes:new Uint8Array(data)};
   }catch{return {errorCode:'POWERPOINT_EXPORT_FAILED'};}
  }));
 }finally{
  for(const file of [input,request,resultPath,...outputs])await fs.unlink(file).catch(()=>{});
  await fs.rmdir(dir).catch(()=>{});
 }
}
