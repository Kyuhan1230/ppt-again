import test from 'node:test';
import assert from 'node:assert/strict';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {exportHtml} from '../src/html-to-pptx/export-html.mjs';
import {readInput} from '../src/html-to-pptx/input.mjs';
import {measureInput} from '../src/html-to-pptx/measure.mjs';
import {createBrowserRuntime} from '../src/html-to-pptx/browser-runtime.mjs';
import {exportPptx} from '../src/html-to-pptx/export.mjs';

async function fixture({local='',theme='<a:effectLst/>',index='0'}={}){
  const ppt=new PptxGenJS(),slide=ppt.addSlide();slide.background={color:'FFFFFF'};
  slide.addShape(ppt.ShapeType.downArrow,{x:1,y:1,w:1,h:2,fill:{color:'123456'},line:{color:'654321',width:1},objectName:'arrow'});
  const parts=unzipSync(new Uint8Array(await ppt.write({outputType:'uint8array'})));
  const slideKey='ppt/slides/slide1.xml',themeKey='ppt/theme/theme1.xml';let xml=strFromU8(parts[slideKey]),themeXml=strFromU8(parts[themeKey]);
  assert.match(xml,/<\/p:spPr>/);assert.match(themeXml,/<a:effectStyleLst>[\s\S]*?<\/a:effectStyleLst>/);
  xml=xml.replace('</p:spPr>',`${local}</p:spPr><p:style><a:effectRef idx="${index}"><a:schemeClr val="accent1"/></a:effectRef></p:style>`);
  themeXml=themeXml.replace(/<a:effectStyleLst>[\s\S]*?<\/a:effectStyleLst>/,`<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle>${theme}</a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>`);
  parts[slideKey]=strToU8(xml);parts[themeKey]=strToU8(themeXml);return zipSync(parts);
}

test('empty local and referenced theme effects preserve an editable arrow in partial conversion',async()=>{
  const baseline=await readPptx(await fixture(),{allowPartial:true});assert.equal(baseline.status,'parsed',JSON.stringify(baseline.diagnostics));
  const expected=baseline.model.slides[0].nodes.find(n=>n.id==='arrow').content.editableVector;
  for(const options of [{local:'<a:effectLst/>'},{index:'2'},{local:'<a:effectLst/>',index:'2'}]){
    const result=await readPptx(await fixture(options),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
    const arrow=result.model.slides[0].nodes.find(n=>n.id==='arrow');assert.deepEqual(arrow?.content.editableVector,expected,JSON.stringify(result.diagnostics));
    assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'));
  }
  const result=await readPptx(await fixture({local:'<a:effectLst/>',index:'2'}),{allowPartial:true});
  const runtime=await createBrowserRuntime({capture:false});try{
    const input=await readInput({html:exportHtml(result.model).html}),measured=await measureInput(input,runtime),out=await exportPptx(measured);
    assert.equal(out.status,'generated',JSON.stringify(out.diagnostics));assert.equal(out.objectMap.find(item=>item.sourceNodeId==='arrow')?.support,'native-shape');
  }finally{await runtime.close();}
});

test('real, unknown or malformed local and inherited effects do not disappear',async()=>{
  const cases=[
    {local:'<a:effectLst><a:outerShdw blurRad="100"/></a:effectLst>'},
    {local:'<a:effectDag/>'},
    {local:'<a:effectLst unsupported="1"/>'},
    {theme:'<a:effectLst><a:outerShdw blurRad="100"/></a:effectLst>',index:'2'},
    {theme:'<a:effectLst/><a:scene3d/>',index:'2'},
    {theme:'<a:effectLst unsupported="1"/>',index:'2'},
    {theme:'<a:effectDag/>',index:'2'},
    {index:'4'},
    {index:'-1'},
    {index:'invalid'},
  ];
  for(const options of cases){
    const result=await readPptx(await fixture(options),{allowPartial:true});
    assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
    assert.ok(result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'),JSON.stringify(options));
  }
});

test('an arrow with a colored zero-width hairline keeps an approximate visible outline',async()=>{
  const parts=unzipSync(await fixture({local:'<a:effectLst/>',index:'2'})),key='ppt/slides/slide1.xml';
  const xml=strFromU8(parts[key]);assert.match(xml,/<a:ln w="12700">/);
  parts[key]=strToU8(xml.replace('<a:ln w="12700">','<a:ln w="0">'));
  const result=await readPptx(zipSync(parts),{allowPartial:true});assert.equal(result.status,'parsed',JSON.stringify(result.diagnostics));
  const arrow=result.model.slides[0].nodes.find(n=>n.id==='arrow');assert.equal(arrow?.content.editableVector.strokeWidth,1);
  assert.ok(result.diagnostics.some(d=>d.code==='PPTX_HAIRLINE_APPROXIMATED'&&d.objectName==='arrow'));
  assert.ok(!result.diagnostics.some(d=>d.code==='PPTX_OBJECT_PLACEHOLDER'&&d.objectName==='arrow'));
});
