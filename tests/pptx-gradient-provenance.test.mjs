import test from 'node:test';
import assert from 'node:assert/strict';
import {unzipSync,strFromU8} from 'fflate';
import {resolveAsset,assetDataUrl} from '../src/html-to-pptx/assets.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

const svg=color=>`<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64"><rect width="64" height="64" fill="${color}"/></svg>`;
const image=color=>resolveAsset('synthetic.svg',[{path:'synthetic.svg',mime:'image/svg+xml',bytes:Buffer.from(svg(color))}]);
function fixture(content={gradientImageFallback:true,systemColorFixed:true}){
  const asset=image('#112233');
  const model={version:1,sourceDigest:'a'.repeat(64),pptxSizeEmu:{width:9144000,height:5143500},assets:[asset],slides:[{id:'slide-1',widthCssPx:960,heightCssPx:540,background:{color:'#ffffff',image:'none'},nodes:[{id:'shape',kind:'image',boxCssPx:{x:20,y:20,w:64,h:64},zOrder:0,content:{assetId:asset.id,...content},style:{opacity:1},sourceRef:{slideId:'slide-1',elementId:'shape'},parentId:null}]}]};
  return {asset,model};
}

test('gradient picture and fixed system color warnings survive HTML reinput and user image edits',async()=>{
  const {asset,model}=fixture(),first=exportHtml(model);
  assert.equal(first.status,'generated',JSON.stringify(first.diagnostics));
  assert.match(first.html,/data-pptx-gradient-image-fallback=""/);
  assert.match(first.html,/data-pptx-system-color-fixed=""/);
  const replacement=image('#aabbcc'),edited=first.html.replace(assetDataUrl(asset),assetDataUrl(replacement));
  assert.notEqual(edited,first.html);
  const input=await readInput({html:edited});
  assert.ok(!input.diagnostics.some(d=>d.severity==='error'),JSON.stringify(input.diagnostics));
  const runtime=await createBrowserRuntime({capture:false});
  try{
    const measured=await measureInput(input,runtime),node=measured.model.slides[0].nodes.find(n=>n.id==='shape');
    assert.ok(!measured.diagnostics.some(d=>d.severity==='error'),JSON.stringify(measured.diagnostics));
    assert.equal(node.content.assetId,replacement.id);
    assert.equal(node.content.gradientImageFallback,true);assert.equal(node.content.systemColorFixed,true);
    assert.ok(measured.diagnostics.some(d=>d.code==='PPTX_GRADIENT_IMAGE_FALLBACK'&&d.nodeId==='shape'));
    assert.ok(measured.diagnostics.some(d=>d.code==='PPTX_SYSTEM_COLOR_APPROXIMATED'&&d.nodeId==='shape'));
    const second=exportHtml(measured.model);assert.equal(second.status,'generated',JSON.stringify(second.diagnostics));
    assert.match(second.html,/data-pptx-gradient-image-fallback=""/);assert.match(second.html,/data-pptx-system-color-fixed=""/);
    const result=await exportPptx(measured);assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
    const svgParts=Object.entries(unzipSync(result.pptxBytes)).filter(([name])=>/^ppt\/media\/.*\.svg$/.test(name)).map(([,bytes])=>strFromU8(bytes));
    assert.ok(svgParts.some(value=>value.includes('#aabbcc')));assert.ok(svgParts.every(value=>!value.includes('#112233')));
  }finally{await runtime.close();}
});

test('warning markers do not bypass SVG or external asset safety checks',async()=>{
  const {asset,model}=fixture(),html=exportHtml(model).html;
  const unsafe=`data:image/svg+xml;base64,${Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>').toString('base64')}`;
  const bad=await readInput({html:html.replace(assetDataUrl(asset),unsafe)});
  assert.ok(bad.diagnostics.some(d=>d.code==='ASSET_MISSING'&&d.severity==='error'));
  const external=await readInput({html:html.replace(assetDataUrl(asset),'https://example.invalid/shape.svg')});
  assert.ok(external.diagnostics.some(d=>d.code==='ASSET_MISSING'&&d.severity==='error'));
});

test('model provenance flags are explicit and do not invent a system-color warning',()=>{
  const {model}=fixture({gradientImageFallback:true}),output=exportHtml(model);
  assert.equal(output.status,'generated');
  assert.match(output.html,/data-pptx-gradient-image-fallback=""/);
  assert.doesNotMatch(output.html,/data-pptx-system-color-fixed/);
  model.slides[0].nodes[0].content.gradientImageFallback='true';
  assert.equal(exportHtml(model).status,'failed');
  model.slides[0].nodes[0].content.gradientImageFallback=true;
  model.slides[0].nodes[0].content.systemColorFixed=false;
  assert.equal(exportHtml(model).status,'failed');
});
