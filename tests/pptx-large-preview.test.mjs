import test from 'node:test';
import assert from 'node:assert/strict';
import {randomBytes} from 'node:crypto';
import {deflateSync} from 'node:zlib';
import PptxGenJS from 'pptxgenjs';
import {runConversion} from '../src/html-to-pptx/job-runner.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {validatePngStructure} from '../src/html-to-pptx/png-duotone.mjs';

function pngWithMetadata(randomLength=900000){
 const chunk=(type,data)=>{const value=Buffer.alloc(data.length+12);value.writeUInt32BE(data.length,0);value.write(type,4,'ascii');data.copy(value,8);let crc=0xffffffff;for(const byte of value.subarray(4,8+data.length)){crc^=byte;for(let bit=0;bit<8;bit++)crc=crc&1?0xedb88320^(crc>>>1):crc>>>1;}value.writeUInt32BE((crc^0xffffffff)>>>0,8+data.length);return value;};
 const data=Buffer.from('Comment\0'+randomBytes(randomLength).toString('base64'),'latin1');
 const png=Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),chunk('IHDR',Buffer.from([0,0,0,1,0,0,0,1,8,6,0,0,0])),chunk('IDAT',deflateSync(Buffer.from([0,40,60,80,255]))),chunk('tEXt',data),chunk('IEND',Buffer.alloc(0))]);validatePngStructure(png);return png;
}

test('a large validated deck stays downloadable and its HTML remains reimportable',async()=>{
 const ppt=new PptxGenJS(),slide=ppt.addSlide(),data='data:image/png;base64,'+pngWithMetadata().toString('base64');
 slide.addText('Editable text',{x:.2,y:.2,w:3,h:.5,fontFace:'Arial',fontSize:20});
 for(let i=0;i<9;i++)slide.addImage({data,x:.5+i*.4,y:1,w:.3,h:.3,objectName:`picture-${i}`});
 for(let i=1;i<51;i++)ppt.addSlide().addText(`Page ${i+1}`,{x:.2,y:.2,w:3,h:.5,fontFace:'Arial',fontSize:20});
 const bytes=new Uint8Array(await ppt.write({outputType:'uint8array'}));
 const {measured}=await runConversion({operation:'analyze-pptx',input:{bytes,options:{}}});
 assert.equal(measured.model?.slides.length,51,JSON.stringify(measured.diagnostics));
 assert.ok(measured.diagnostics.some(d=>d.code==='PPTX_PREVIEW_UNAVAILABLE'&&d.reasonKey==='PPTX_PREVIEW_SKIPPED_SIZE'&&d.severity==='warning'));
 assert.ok(!measured.diagnostics.some(d=>d.severity==='error'));assert.equal(measured.previews.length,0);
 const result=exportHtml(measured.model);assert.equal(result.status,'generated');assert.ok(Buffer.byteLength(result.html)>12*1024*1024);assert.match(result.html,/Editable text/);
 const reimport=await runConversion({operation:'analyze-html',input:{html:result.html,assets:[]}});
 assert.equal(reimport.measured.model?.slides.length,51,JSON.stringify(reimport.measured.diagnostics));
 assert.ok(!reimport.measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(reimport.measured.diagnostics));
 assert.equal(reimport.measured.model.slides[0].nodes.filter(n=>n.kind==='image').length,9);
 assert.equal(reimport.measured.previews.length,0);
 assert.ok(reimport.measured.diagnostics.some(d=>d.code==='HTML_PREVIEW_UNAVAILABLE'&&d.severity==='warning'));
});

test('skipping a large PPT preview does not bypass the HTML DOM limit',async()=>{
 const ppt=new PptxGenJS(),slide=ppt.addSlide();
 slide.addText(Array.from({length:10002},(_,i)=>({text:'x',options:{bold:i%2===0}})),{x:0,y:0,w:4,h:1,fontFace:'Arial',fontSize:8});
 const data='data:image/png;base64,'+pngWithMetadata(750000).toString('base64');
 for(let i=0;i<9;i++)slide.addImage({data,x:0,y:1,w:.1,h:.1,objectName:`picture-${i}`});
 const bytes=new Uint8Array(await ppt.write({outputType:'uint8array'}));
 await assert.rejects(runConversion({operation:'analyze-pptx',input:{bytes,options:{}}}),error=>error.code==='INPUT_LIMIT');
});
