import test,{before,after} from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {publicDiagnostic} from '../src/html-to-pptx/public-diagnostics.mjs';
import {inspectPptxIndependently} from './inspect-pptx.mjs';

let runtime;
before(async()=>{runtime=await createBrowserRuntime({capture:false});});
after(async()=>runtime?.close());
const measure=async html=>measureInput(await readInput({html}),runtime);
const convert=async html=>{
  const result=await exportPptx(await measure(html));
  assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  return inspectPptxIndependently(result.pptxBytes);
};
const assertBox=(object,expected,scale)=>{
  for(const key of ['x','y','w','h'])assert.ok(Math.abs(object.boxEmu[key]-Math.round(expected[key]*scale))<=2,`${object.name} ${key}: ${object.boxEmu[key]}`);
};
const assertBorderLine=(object,expected,scale)=>{
  assert.ok(object);assert.equal(object.kind,'line');assert.equal(object.lineCap,'flat');assert.equal(object.lineOpacity,100000);
  const {x,y,w,h}=object.boxEmu,t=object.lineWidthEmu;
  const painted=w>0?{x,y:y-t/2,w,h:t}:{x:x-t/2,y,w:t,h};
  for(const key of ['x','y','w','h'])assert.ok(Math.abs(painted[key]-expected[key]*scale)<=2,`${object.name} ${key}: ${painted[key]}`);
};

test('single-sided CSS borders keep their color and physical side as editable lines',async()=>{
  const html=`<style>
    section{position:relative;width:800px;height:450px;background:white;font:20px Arial}
    section>div{position:absolute;width:100px;height:30px}
    #top{left:40px;top:40px;background:#eeeeee;border-top:2px solid #ff0000}
    #right{left:180px;top:40px;border-right:3px solid #00aa00}
    #bottom{left:320px;top:40px;border-bottom:4px solid #0000ff}
    #left{left:460px;top:40px;border-left:5px solid #ff00ff}
  </style><section data-slide><div id="top">Label</div><div id="right"></div><div id="bottom"></div><div id="left"></div></section>`;
  const audit=await convert(html),objects=audit.slides[0].objects,scale=audit.widthEmu/800;
  for(const [color,box] of [
    ['FF0000',{x:40,y:40,w:100,h:2}],['00AA00',{x:280,y:40,w:3,h:30}],
    ['0000FF',{x:320,y:70,w:100,h:4}],['FF00FF',{x:460,y:40,w:5,h:30}],
  ]){
    const matches=objects.filter(object=>object.lineColor===color);
    assert.equal(matches.length,1,color);assertBorderLine(matches[0],box,scale);
  }
  assert.equal(objects.find(o=>o.name==='top').text,'Label');
  assert.ok(objects.findIndex(o=>o.lineColor==='FF0000')<objects.findIndex(o=>o.name==='top'));
  assert.equal(audit.pictureCount,0);
});

test('painted empty pseudo-elements remain editable and follow before/child/after paint order',async()=>{
  const html=`<style>
    section{position:relative;width:800px;height:450px;background:white}
    #rule{position:absolute;left:40px;top:70px;width:500px;height:4px;background:#777777}
    #rule::before{content:"";position:absolute;left:0;top:0;width:60px;height:4px;background:#00aaff}
    #overlay{position:absolute;left:20px;top:0;width:30px;height:4px;background:#ee0000}
    #rule::after{content:"";position:absolute;left:30px;top:0;width:10px;height:4px;background:#ffcc00}
  </style><section data-slide><div id="rule"><div id="overlay"></div></div></section>`;
  const audit=await convert(html),objects=audit.slides[0].objects,scale=audit.widthEmu/800;
  for(const [color,box] of [
    ['777777',{x:40,y:70,w:500,h:4}],['00AAFF',{x:40,y:70,w:60,h:4}],
    ['EE0000',{x:60,y:70,w:30,h:4}],['FFCC00',{x:70,y:70,w:10,h:4}],
  ]){
    const matches=objects.filter(object=>object.fillColor===color);
    assert.equal(matches.length,1,color);assert.equal(matches[0].kind,'shape');assertBox(matches[0],box,scale);
  }
  assert.deepEqual(objects.filter(o=>['777777','00AAFF','EE0000','FFCC00'].includes(o.fillColor)).map(o=>o.fillColor),['777777','00AAFF','EE0000','FFCC00']);
  assert.equal(audit.pictureCount,0);
});

test('unsupported painted empty pseudo-elements produce a diagnostic instead of disappearing',async()=>{
  for(const paint of ['box-shadow:0 0 2px red','background:linear-gradient(red,blue)','background:red;border-radius:6px']){
    const html=`<style>#box::before{content:"";position:absolute;width:20px;height:20px;${paint}}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="box" style="position:absolute;left:20px;top:20px;width:50px;height:50px"></div></section>`;
    const result=await exportPptx(await measure(html));
    assert.equal(result.status,'failed',paint);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'),paint);
  }
});

test('visible outline and border-image on empty pseudo-elements are diagnosed, including inside tables',async()=>{
  const styles=['outline:3px solid red','border:4px solid transparent;border-image:linear-gradient(red,blue) 1'];
  for(const paint of styles)for(const table of [false,true]){
    const target=table?'<table style="position:absolute;left:20px;top:20px;border-collapse:collapse"><tr><td class="mark" style="position:relative;width:100px;height:60px">Label</td></tr></table>':'<div class="mark" style="position:absolute;left:20px;top:20px;width:100px;height:60px"></div>';
    const html=`<style>.mark::before{content:"";position:absolute;left:0;top:0;width:60px;height:30px;${paint}}</style><section data-slide style="position:relative;width:800px;height:450px;font:20px Arial">${target}</section>`;
    const result=await exportPptx(await measure(html));assert.equal(result.status,'failed',`${paint}, table=${table}`);assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'));
  }
});

test('an absolute before decoration paints over a normal-flow child',async()=>{
  const html=`<style>#parent::before{content:"";position:absolute;left:0;top:0;width:80px;height:80px;background:#00aaff}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="parent" style="position:absolute;left:40px;top:50px;width:100px;height:100px"><div style="width:100px;height:100px;background:#ee0000"></div></div></section>`;
  const audit=await convert(html),colors=audit.slides[0].objects.filter(o=>['EE0000','00AAFF'].includes(o.fillColor)).map(o=>o.fillColor);
  assert.deepEqual(colors,['EE0000','00AAFF']);
});

test('an absolute before decoration paints over its owner’s in-flow text',async()=>{
  const html=`<style>#parent::before{content:"";position:absolute;left:0;top:0;width:100px;height:40px;background:#00aaff}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="parent" style="position:absolute;left:40px;top:50px;width:200px;height:50px;font:20px Arial;color:red">Editable text</div></section>`;
  const audit=await convert(html),objects=audit.slides[0].objects,textIndex=objects.findIndex(o=>o.name==='parent'),decorIndex=objects.findIndex(o=>o.fillColor==='00AAFF');
  assert.equal(objects[textIndex].text,'Editable text');assert.ok(decorIndex>textIndex);
});

test('a positioned child after normal-flow content paints over the before decoration',async()=>{
  const html=`<style>#parent::before{content:"";position:absolute;left:0;top:0;width:80px;height:80px;background:#00aaff}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="parent" style="position:absolute;left:40px;top:50px;width:100px;height:100px"><div style="width:100px;height:100px;background:#ee0000"></div><div style="position:absolute;left:0;top:0;width:40px;height:40px;background:#00aa00"></div></div></section>`;
  const audit=await convert(html),colors=audit.slides[0].objects.filter(o=>['EE0000','00AAFF','00AA00'].includes(o.fillColor)).map(o=>o.fillColor);
  assert.deepEqual(colors,['EE0000','00AAFF','00AA00']);
});

test('ambiguous interleaved painting cannot silently reverse a positioned child',async()=>{
  const html=`<style>#parent::before{content:"";position:absolute;left:0;top:0;width:80px;height:80px;background:#00aaff}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="parent" style="position:absolute;left:40px;top:50px;width:100px;height:100px"><div style="position:absolute;left:0;top:0;width:40px;height:40px;background:#00aa00"></div><div style="width:100px;height:100px;background:#ee0000"></div></div></section>`;
  const result=await exportPptx(await measure(html));assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'));
});

test('a static ancestor overflow does not clip an absolute pseudo-element with a higher containing block',async()=>{
  const html=`<style>#parent::before{content:"";position:absolute;left:200px;top:150px;width:80px;height:80px;box-sizing:border-box;border:4px solid #00aaff;border-radius:50%}</style><section data-slide style="position:relative;width:800px;height:450px;background:white"><div id="parent" style="width:50px;height:50px;overflow:hidden"></div></section>`;
  const audit=await convert(html),ellipse=audit.slides[0].objects.find(o=>o.shape==='ellipse');
  assert.ok(ellipse);assertBox(ellipse,{x:202,y:152,w:76,h:76},audit.widthEmu/800);assert.equal(audit.pictureCount,0);
});

test('an overflow ancestor outside the containing block still clips a nested pseudo-element',async()=>{
  const html=`<style>#inner::before{content:"";position:absolute;left:70px;top:0;width:80px;height:80px;box-sizing:border-box;border:4px solid #00aaff;border-radius:50%}</style><section data-slide style="position:relative;width:800px;height:450px"><div style="width:100px;height:100px;overflow:hidden"><div id="inner" style="position:relative;width:100px;height:100px"></div></div></section>`;
  const measured=await measure(html),result=await exportPptx(measured);assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const picture=measured.model.slides[0].nodes.find(n=>n.id==='inner::generated-before');assert.equal(picture.kind,'image');assert.deepEqual(picture.boxCssPx,{x:70,y:0,w:30,h:80});
  assert.ok(result.diagnostics.some(d=>d.reasonKey==='HTML_DECORATION_IMAGE_FALLBACK'));
});

test('a fully transparent outline on an empty pseudo-element does not block conversion',async()=>{
  const html=`<style>#box::before{content:"";position:absolute;left:0;top:0;width:50px;height:20px;outline:3px solid transparent}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="box" style="position:absolute;left:20px;top:20px;width:100px;height:80px"></div></section>`;
  const result=await exportPptx(await measure(html));assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
});

test('a border on an inline text fragment is diagnosed rather than silently lost',async()=>{
  const html=`<section data-slide style="position:relative;width:800px;height:450px;font:20px Arial"><p style="position:absolute;left:20px;top:20px">A <span style="border-right:3px solid red">bordered</span> word</p></section>`;
  const result=await exportPptx(await measure(html));
  assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'));
});

test('a circular pseudo-element crossing the slide edge remains an editable ellipse',async()=>{
  const html=`<style>section::before{content:"";position:absolute;left:700px;top:80px;width:200px;height:200px;box-sizing:border-box;border:6px solid #00aaff;border-radius:50%}</style><section data-slide style="position:relative;overflow:hidden;width:800px;height:450px;background:white"></section>`;
  const audit=await convert(html),objects=audit.slides[0].objects,ellipse=objects.find(o=>o.shape==='ellipse');
  assert.ok(ellipse);assert.equal(ellipse.kind,'shape');assert.equal(ellipse.lineOpacity,100000);assert.equal(audit.pictureCount,0);
  assertBox(ellipse,{x:703,y:83,w:194,h:194},audit.widthEmu/800);
  assert.ok(ellipse.boxEmu.x+ellipse.boxEmu.w>audit.widthEmu);
});

test('a border-only pseudo-element remains an editable line at its visible edge',async()=>{
  const html=`<style>#parent::after{content:"";position:absolute;left:14px;top:33px;height:38px;border-left:3px solid #ee0000}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="parent" style="position:absolute;left:100px;top:50px;width:80px;height:100px"></div></section>`;
  const audit=await convert(html),bar=audit.slides[0].objects.find(o=>o.fillColor==='EE0000');
  assert.ok(bar);assert.equal(bar.kind,'shape');assertBox(bar,{x:114,y:83,w:3,h:38},audit.widthEmu/800);assert.equal(audit.pictureCount,0);
});

test('opposite differently colored borders retain their separate editable edges',async()=>{
  const html=`<section data-slide style="position:relative;width:800px;height:450px"><div style="position:absolute;left:40px;top:50px;width:200px;height:100px;border-top:2px solid red;border-bottom:4px solid blue"></div></section>`;
  const audit=await convert(html),objects=audit.slides[0].objects,scale=audit.widthEmu/800;
  assertBorderLine(objects.find(o=>o.lineColor==='FF0000'),{x:40,y:50,w:200,h:2},scale);
  assertBorderLine(objects.find(o=>o.lineColor==='0000FF'),{x:40,y:152,w:200,h:4},scale);
  assert.equal(audit.pictureCount,0);
});

test('a border-image is not replaced with a solid native border',async()=>{
  const html=`<section data-slide style="position:relative;width:800px;height:450px"><div style="position:absolute;left:40px;top:50px;width:200px;height:100px;border-right:5px solid red;border-image:linear-gradient(red,blue) 1"></div></section>`;
  const result=await exportPptx(await measure(html));assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'));
});

test('a translucent border with a clipped background is not composited over the wrong fill',async()=>{
  const html=`<section data-slide style="position:relative;width:800px;height:450px"><div style="position:absolute;left:40px;top:50px;width:200px;height:100px;background:red;background-clip:padding-box;border-right:8px solid rgba(0,0,255,.5)"></div></section>`;
  const result=await exportPptx(await measure(html));assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'));
});

test('a clipped ring and different adjacent borders use isolated transparent artwork around editable text',async()=>{
  const html=`<style>#parent::before{content:"";position:absolute;left:120px;top:-20px;width:100px;height:100px;border:3px solid rgba(0,170,255,.5);border-radius:50%}</style><section data-slide style="position:relative;width:800px;height:450px;background:white"><div id="parent" style="position:absolute;left:100px;top:50px;width:200px;height:140px;box-sizing:border-box;overflow:hidden;background:linear-gradient(90deg,#102030,#405060);border:1px solid #667788;border-left:5px solid #00aaff"><p id="label" style="position:absolute;left:20px;top:60px;margin:0;font:20px Arial">Editable label</p></div></section>`;
  const measured=await measure(html),result=await exportPptx(measured);
  assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const pictures=measured.model.slides[0].nodes.filter(n=>n.kind==='image'&&n.content.artworkOnly);
  assert.equal(pictures.length,2);assert.equal(measured.diagnostics.filter(d=>d.reasonKey==='HTML_DECORATION_IMAGE_FALLBACK').length,2);
  const warning=publicDiagnostic(measured.diagnostics.find(d=>d.reasonKey==='HTML_DECORATION_IMAGE_FALLBACK'));
  assert.match(warning.message,/그림/);assert.match(warning.message,/편집/);
  const audit=await inspectPptxIndependently(result.pptxBytes),objects=audit.slides[0].objects;
  assert.equal(objects.find(o=>o.name==='label').text,'Editable label');assert.ok(objects.findIndex(o=>o.name.includes('generated-before'))<objects.findIndex(o=>o.name==='label'));
  const session=await runtime.render(await readInput({html}));
  try{
    for(const picture of pictures){
      const asset=measured.model.assets.find(a=>a.id===picture.content.assetId);assert.equal(asset.mime,'image/png');
      const stats=await session.page.evaluate(async data=>{const img=new Image();img.src=data;await img.decode();const canvas=document.createElement('canvas');canvas.width=img.width;canvas.height=img.height;const ctx=canvas.getContext('2d');ctx.drawImage(img,0,0);const pixels=ctx.getImageData(0,0,img.width,img.height).data;let max=0,painted=0;for(let i=3;i<pixels.length;i+=4){max=Math.max(max,pixels[i]);if(pixels[i])painted++;}return {max,painted,center:pixels[(Math.floor(img.height/2)*img.width+Math.floor(img.width/2))*4+3]};},`data:image/png;base64,${Buffer.from(asset.bytes).toString('base64')}`);
      assert.ok(stats.painted>0);assert.equal(stats.center,0,'artwork must not contain the background or text');
      if(picture.id.includes('generated-before'))assert.ok(stats.max<=130,'the translucent ring must remain translucent');
    }
  }finally{await session.context.close();}
});

test('a circular pseudo-element clipped by a rounded container is diagnosed',async()=>{
  const html=`<style>#parent::after{content:"";position:absolute;left:60px;top:0;width:80px;height:80px;border:3px solid red;border-radius:50%}</style><section data-slide style="position:relative;width:800px;height:450px"><div id="parent" style="position:absolute;left:100px;top:50px;width:100px;height:100px;overflow:hidden;border-radius:12px"></div></section>`;
  const result=await exportPptx(await measure(html));assert.equal(result.status,'failed');assert.ok(result.diagnostics.some(d=>d.code==='UNSUPPORTED_OBJECT'&&d.severity==='error'));
});

test('transparent outlines do not expand thin shapes and visible outlines survive the round trip',async()=>{
  const ppt=new PptxGenJS();ppt.layout='LAYOUT_WIDE';const slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  slide.addShape(ppt.ShapeType.rect,{x:1,y:1,w:3,h:0.0083333333,fill:{color:'0088AA'},line:{color:'FF0000',width:1,transparency:100},objectName:'thin'});
  slide.addShape(ppt.ShapeType.rect,{x:1,y:2,w:3,h:1,fill:{color:'FFFFFF'},line:{color:'0055DD',width:1.5},objectName:'visible'});
  slide.addShape(ppt.ShapeType.rect,{x:5,y:2,w:3,h:1,fill:{color:'FFFFFF'},line:{color:'00CC22',width:1.5,transparency:99},objectName:'faint'});
  slide.addShape(ppt.ShapeType.rect,{x:5,y:4,w:3,h:1,fill:{color:'FFFFFF'},line:{color:'FF0000',width:1,transparency:100},objectName:'edit'});
  const original=new Uint8Array(await ppt.write({outputType:'uint8array'})),before=await inspectPptxIndependently(original);
  const parsed=await readPptx(original);assert.equal(parsed.status,'parsed',JSON.stringify(parsed.diagnostics));
  const generated=exportHtml(parsed.model);assert.equal(generated.status,'generated',JSON.stringify(generated.diagnostics));
  const result=await exportPptx(await measure(generated.html));assert.equal(result.status,'generated',JSON.stringify(result.diagnostics));
  const after=await inspectPptxIndependently(result.pptxBytes);
  const reparsed=await readPptx(result.pptxBytes);assert.equal(reparsed.status,'parsed',JSON.stringify(reparsed.diagnostics));
  for(const name of ['thin','visible','faint','edit']){
    const a=before.slides[0].objects.find(o=>o.name===name),b=after.slides[0].objects.find(o=>o.name===name);
    assert.equal(b.kind,'shape');assert.deepEqual(b.boxEmu,a.boxEmu);assert.equal(b.fillColor,a.fillColor);
    assert.equal(b.lineOpacity,a.lineOpacity);assert.equal(b.lineWidthEmu,a.lineWidthEmu);
    assert.equal(reparsed.model.slides[0].nodes.find(n=>n.id===name).style.stroke,parsed.model.slides[0].nodes.find(n=>n.id===name).style.stroke);
  }
  const tag=generated.html.match(/<div data-source-id="edit"[^>]*>/)[0],editedTag=tag.replace('border:0px solid rgba(255,0,0,0)','border:2px solid rgb(255,0,0)');
  assert.notEqual(editedTag,tag);
  const edited=await exportPptx(await measure(generated.html.replace(tag,editedTag)));
  assert.equal(edited.status,'generated',JSON.stringify(edited.diagnostics));
  const editedObject=(await inspectPptxIndependently(edited.pptxBytes)).slides[0].objects.find(o=>o.name==='edit');
  assert.equal(editedObject.lineOpacity,100000);assert.equal(editedObject.lineWidthEmu,19050);
});
