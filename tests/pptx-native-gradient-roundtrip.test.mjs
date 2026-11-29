import test from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,strFromU8} from 'fflate';
import {assetDataUrl} from '../src/html-to-pptx/assets.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {gradientEllipseSvg,bindGradientEllipsePreview,applyNativeGradientEllipses} from '../src/html-to-pptx/native-gradient-ellipse.mjs';
import {normalizeSlideSizes} from '../src/html-to-pptx/slide-size-policy.mjs';

const descriptor={version:1,width:96,height:96,strokeWidth:4/3,
  fill:{angle:2700000,scaled:0,stops:[{pos:0,color:'#ff0000'},{pos:50000,color:'#32bf80'},{pos:100000,color:'#3049e8'}]},
  stroke:{angle:5400000,scaled:0,stops:[{pos:0,color:'#d9d9d9'},{pos:100000,color:'#f2f2f2'}]}};

async function source(){
  const bytes=new Uint8Array(Buffer.from(gradientEllipseSvg(descriptor))),sha256=createHash('sha256').update(bytes).digest('hex');
  const asset={id:'asset-'+sha256,mime:'image/svg+xml',sha256,bytes};
  const boxCssPx={x:100,y:100,w:descriptor.width+descriptor.strokeWidth,h:descriptor.height+descriptor.strokeWidth};
  const node={id:'editable-ellipse',kind:'image',boxCssPx,content:{assetId:asset.id},style:{opacity:1},sourceRef:{slideId:'slide-1',elementId:'editable-ellipse'},parentId:null};
  const payload=bindGradientEllipsePreview(descriptor,node,asset),ppt=new PptxGenJS();
  ppt.addSlide().addImage({x:boxCssPx.x/96,y:boxCssPx.y/96,w:boxCssPx.w/96,h:boxCssPx.h/96,data:assetDataUrl(asset),objectName:node.id});
  return applyNativeGradientEllipses(new Uint8Array(await ppt.write({outputType:'uint8array'})),[{pptSlideNumber:1,pptObjectId:2,payload,node,asset}],.75);
}

test('editable gradient ellipse retains the current colors and direction through HTML and PowerPoint',async()=>{
  const parsed=await readPptx(await source());
  assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const original=parsed.model.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='gradientEllipse');
  assert.ok(original);assert.equal(original.content.preservedNative.payload.fill.angle,2700000);
  const html=exportHtml(parsed.model);assert.equal(html.status,'generated',JSON.stringify(html.diagnostics));
  const runtime=await createBrowserRuntime({capture:false});
  try{
    const measured=await measureInput(await readInput({html:html.html}),runtime);
    assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
    const output=await exportPptx(measured);assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
    assert.ok(!output.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.nodeId===original.id),'a restored native ellipse must not be reported as an uneditable picture');
    const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
    assert.match(xml,/<a:prstGeom prst="ellipse"/);assert.equal((xml.match(/<a:gradFill/g)??[]).length,2);
    assert.match(xml,/<a:srgbClr val="FF0000"/);assert.match(xml,/<a:lin ang="2700000" scaled="0"/);
  }finally{await runtime.close();}
});

test('a changed gradient preview or its CSS cannot silently restore old native colors',async()=>{
  const parsed=await readPptx(await source()),html=exportHtml(parsed.model).html;
  const node=parsed.model.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='gradientEllipse');
  const image=parsed.model.assets.find(a=>a.id===node.content.assetId),changed={...descriptor,fill:{...descriptor.fill,angle:0}};
  const changedImage='data:image/svg+xml;base64,'+Buffer.from(gradientEllipseSvg(changed)).toString('base64');
  const variants=[
    ['changed source',html.replace(assetDataUrl(image),changedImage)],
    ...['filter:blur(2px)','backdrop-filter:blur(5px)',`content:url("${changedImage}")`,'clip:rect(0px,20px,20px,0px)','-webkit-box-reflect:below 0px','opacity:.5','object-fit:cover','mask-image:linear-gradient(black,transparent)','width:140px'].map(css=>[css.startsWith('content:')?'CSS content replacement':css,html.replace('</head>',`<style>img[data-pptx-preserved]{${css}!important}</style></head>`)])
  ];
  const runtime=await createBrowserRuntime({capture:false});
  try{
    for(const [change,changedHtml] of variants){
      assert.notEqual(changedHtml,html);
      const input=await readInput({html:changedHtml});
      const measured=await measureInput(input,runtime);
      assert.ok(measured.diagnostics.some(d=>d.severity==='error'),`${change}: ${JSON.stringify(measured.diagnostics)}`);
    }
  }finally{await runtime.close();}
});

test('output slide resizing preserves a verified native gradient ellipse',async()=>{
  const parsed=await readPptx(await source()),html=exportHtml(parsed.model).html;
  const runtime=await createBrowserRuntime({capture:false});
  try{
    const measured=await measureInput(await readInput({html}),runtime);
    const normalized=normalizeSlideSizes(measured.model,measured.measurements,{mode:'contain',targetWidthEmu:5*914400,targetHeightEmu:3*914400});
    const output=await exportPptx({...measured,...normalized});
    assert.equal(output.status,'generated',JSON.stringify(output.diagnostics));
    const xml=strFromU8(unzipSync(output.pptxBytes)['ppt/slides/slide1.xml']);
    assert.match(xml,/<a:prstGeom prst="ellipse"/);assert.equal((xml.match(/<a:gradFill/g)??[]).length,2);
    const changed=structuredClone(measured.model);
    changed.slides[0].nodes.find(n=>n.content?.preservedNative?.kind==='gradientEllipse').boxCssPx.w+=20;
    assert.throws(()=>normalizeSlideSizes(changed,measured.measurements,{mode:'contain',targetWidthEmu:5*914400,targetHeightEmu:3*914400}));
  }finally{await runtime.close();}
});
