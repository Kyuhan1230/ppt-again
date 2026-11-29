import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';

test('a theme color fixed during equation preservation is disclosed',async()=>{
 const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg==';
 const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.addImage({data:'data:image/png;base64,'+png,x:1,y:2,w:3,h:1});
 const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'}))),key='ppt/slides/slide1.xml',xml=strFromU8(parts[key]);
 const pic=xml.match(/<p:pic>[\s\S]*?<\/p:pic>/)?.[0],xfrm=pic?.match(/<a:xfrm>[\s\S]*?<\/a:xfrm>/)?.[0],rid=pic?.match(/r:embed="([^"]+)"/)?.[1];assert.ok(pic&&xfrm&&rid);
 const nv='<p:nvSpPr><p:cNvPr id="2" name="Equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>';
 const themed=`<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>`;
 const alt=`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><mc:Choice Requires="a14"><p:sp>${nv}${themed}<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp>${nv}<p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>`;
 parts[key]=strToU8(xml.replace(pic,alt));
 const parsed=await readPptx(zipSync(parts));assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
 const node=parsed.model.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='equation');assert.ok(node);
 const warning=parsed.diagnostics.find(d=>d.reasonKey==='PPTX_EQUATION_THEME_FIXED');
 assert.ok(warning,JSON.stringify(parsed.diagnostics));assert.match(publicDiagnostic(warning).message,/고정/);
});
