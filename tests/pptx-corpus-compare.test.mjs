import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,rm,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {deflateSync} from 'node:zlib';
import PptxGenJS from 'pptxgenjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {readPptx} from '../src/html-to-pptx/read-pptx.mjs';
import {validatePngStructure} from '../src/html-to-pptx/png-duotone.mjs';

const fixture = async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addText('Revenue 12', {x:1,y:1,w:3,h:1,objectName:'revenue'});
  return new Uint8Array(await ppt.write({outputType:'uint8array'}));
};

async function withPair(source, result, check) {
  const dir = await mkdtemp(join(tmpdir(), 'pptx-compare-'));
  const sourcePath = join(dir, 'source.pptx'), resultPath = join(dir, 'result.pptx');
  try {
    await writeFile(sourcePath, source);
    await writeFile(resultPath, result);
    const module = await import('../scripts/pptx-corpus-compare.mjs').catch(error => {
      if (error.code === 'ERR_MODULE_NOT_FOUND' && error.message.includes('pptx-corpus-compare.mjs')) return {};
      throw error;
    });
    assert.equal(typeof module.comparePptx, 'function', 'the corpus comparator must be exported');
    return await check(module.comparePptx, sourcePath, resultPath);
  } finally {
    await rm(dir, {recursive:true,force:true});
  }
}

const pptxBytes = async ppt => new Uint8Array(await ppt.write({outputType:'uint8array'}));
function rewrite(bytes, file, change) {
  const parts = unzipSync(bytes), before = strFromU8(parts[file]), after = change(before);
  assert.notEqual(after, before, `fixture mutation must change ${file}`);
  parts[file] = strToU8(after);
  return zipSync(parts);
}
const has = (report, code) => report.findings.some(finding => finding.code === code);

// Move a real editable shape into a relationship-selected template layer. The
// direct deck remains available as the independently authored comparison.
function inheritText(bytes, {layer='layout', hidden=false, placeholder=null, group=false, hiddenGroup=false, slideShows=true, layoutShows=true} = {}) {
  const parts = unzipSync(bytes), slideFile = 'ppt/slides/slide1.xml';
  let slide = strFromU8(parts[slideFile]);
  const shape = slide.match(/<p:sp>[^]*?<\/p:sp>/)?.[0];
  assert.ok(shape);
  slide = slide.replace(shape, '');
  if (!slideShows) slide = slide.replace('<p:sld ', '<p:sld showMasterSp="0" ');
  parts[slideFile] = strToU8(slide);
  let inherited = shape;
  if (hidden) inherited = inherited.replace('<p:cNvPr ', '<p:cNvPr hidden="1" ');
  if (placeholder) inherited = inherited.replace('<p:nvPr></p:nvPr>', `<p:nvPr><p:ph type="${placeholder}"/></p:nvPr>`);
  if (group || hiddenGroup) inherited = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="99" name="group"${hiddenGroup ? ' hidden="1"' : ''}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${inherited}</p:grpSp>`;
  const file = layer === 'layout' ? 'ppt/slideLayouts/slideLayout1.xml' : 'ppt/slideMasters/slideMaster1.xml';
  let parent = strFromU8(parts[file]).replace('</p:spTree>', `${inherited}</p:spTree>`);
  parts[file] = strToU8(parent);
  if (!layoutShows) parts['ppt/slideLayouts/slideLayout1.xml'] = strToU8(strFromU8(parts['ppt/slideLayouts/slideLayout1.xml']).replace('<p:sldLayout ', '<p:sldLayout showMasterSp="0" '));
  return zipSync(parts);
}

function withoutSlideText(bytes) {
  return rewrite(bytes, 'ppt/slides/slide1.xml', xml => xml.replace(/<p:sp>[^]*?<\/p:sp>/, ''));
}

test('visible layout and master text may be retained as direct slide text', async () => {
  const direct = await fixture();
  for (const options of [{layer:'layout'}, {layer:'master'}, {layer:'layout',group:true}, {layer:'layout',layoutShows:false}]) {
    const inherited = inheritText(direct, options);
    for (const [source,result] of [[inherited,direct],[direct,inherited]]) await withPair(source,result,async (compare,a,b) => {
      const report = await compare(a,b);
      assert.ok(!has(report,'TEXT_CONTENT_CHANGED'), JSON.stringify({options,report}));
      assert.ok(!has(report,'TEXT_SEGMENTATION_CHANGED'), JSON.stringify({options,report}));
    });
  }
});

test('changed, removed, or duplicated inherited text is a quality failure', async () => {
  const direct = await fixture(), source = inheritText(direct);
  const changed = rewrite(source,'ppt/slideLayouts/slideLayout1.xml', xml => xml.replace('Revenue 12','Revenue 13'));
  const missing = withoutSlideText(direct);
  const duplicated = rewrite(source,'ppt/slideLayouts/slideLayout1.xml', xml => {
    const shape = xml.match(/<p:sp>[^]*?<\/p:sp>/)[0];
    return xml.replace('</p:spTree>', `${shape.replace('id="2"','id="3"')}</p:spTree>`);
  });
  for (const result of [changed,missing,duplicated]) await withPair(source,result,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(has(report,'TEXT_CONTENT_CHANGED'),JSON.stringify(report));
  });
});

test('hidden inherited text and layout placeholders do not become slide text', async () => {
  const direct = await fixture(), blank = withoutSlideText(direct);
  for (const options of [
    {layer:'layout',slideShows:false}, {layer:'master',slideShows:false},
    {layer:'master',layoutShows:false}, {layer:'layout',hidden:true},
    {layer:'layout',hiddenGroup:true}, {layer:'layout',placeholder:'body'},
    {layer:'master',placeholder:'body'},
  ]) {
    const hidden = inheritText(direct,options);
    await withPair(hidden,blank,async (compare,a,b) => {
      const report = await compare(a,b);
      assert.equal(report.status,'success',JSON.stringify({options,report}));
    });
    await withPair(hidden,direct,async (compare,a,b) => {
      const report = await compare(a,b);
      assert.equal(report.status,'quality_failure',JSON.stringify({options,report}));
      assert.ok(has(report,'TEXT_CONTENT_CHANGED'),JSON.stringify({options,report}));
    });
  }
});

test('a missing or ambiguous inherited relationship cannot compare successfully', async () => {
  const source = await fixture(), relFile = 'ppt/slides/_rels/slide1.xml.rels';
  const missing = rewrite(source,relFile,xml => xml.replace(/<Relationship [^>]*Type="[^"]*\/slideLayout"[^>]*\/>/,''));
  const duplicate = rewrite(source,relFile,xml => xml.replace('</Relationships>','<Relationship Id="duplicate" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>'));
  for (const result of [missing,duplicate]) await withPair(source,result,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.notEqual(report.status,'success',JSON.stringify(report));
    assert.ok(has(report,'INHERITED_TEXT_UNAVAILABLE'),JSON.stringify(report));
  });
});

test('inherited text comes from the referenced layout even with unusual part names', async () => {
  const direct = await fixture(), source = inheritText(direct), parts = unzipSync(source);
  const layout = 'ppt/slideLayouts/slideLayout1.xml', layoutRels = 'ppt/slideLayouts/_rels/slideLayout1.xml.rels';
  parts['ppt/slideLayouts/unreferenced.xml'] = strToU8(strFromU8(parts[layout]).replace('Revenue 12','Unreferenced text'));
  parts['ppt/slideLayouts/custom.xml'] = parts[layout];
  parts['ppt/slideLayouts/_rels/custom.xml.rels'] = parts[layoutRels];
  delete parts[layout]; delete parts[layoutRels];
  parts['ppt/slides/_rels/slide1.xml.rels'] = strToU8(strFromU8(parts['ppt/slides/_rels/slide1.xml.rels']).replace('slideLayout1.xml','custom.xml'));
  await withPair(zipSync(parts),direct,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.notEqual(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(!has(report,'INHERITED_TEXT_UNAVAILABLE'),JSON.stringify(report));
  });
});

test('special inherited placeholders remain uncertain when master artwork is hidden', async () => {
  const direct = await fixture();
  for (const options of [
    {layer:'master',placeholder:'dt'}, {layer:'master',placeholder:'ftr',slideShows:false},
    {layer:'master',placeholder:'sldNum',layoutShows:false},
  ]) {
    const inherited = inheritText(direct,options);
    await withPair(inherited,inherited,async (compare,a,b) => {
      const report = await compare(a,b);
      assert.equal(report.status,'warning',JSON.stringify({options,report}));
      assert.ok(has(report,'INHERITED_TEXT_UNAVAILABLE'),JSON.stringify({options,report}));
    });
  }
});

test('unresolved inherited visibility and dynamic fields cannot compare successfully', async () => {
  const direct = await fixture(), inherited = inheritText(direct);
  const badVisibility = rewrite(inherited,'ppt/slides/slide1.xml',xml => xml.replace('<p:sld ','<p:sld showMasterSp="maybe" '));
  const dynamic = rewrite(inherited,'ppt/slideLayouts/slideLayout1.xml',xml => xml.replace('<a:r>','<a:fld id="{00000000-0000-0000-0000-000000000001}" type="datetime1">').replace('</a:r>','</a:fld>'));
  for (const value of [badVisibility,dynamic]) await withPair(value,value,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(has(report,'INHERITED_TEXT_UNAVAILABLE'),JSON.stringify(report));
  });
});

test('visible inherited table cells compare with slide tables and detect changes', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addTable([['Quarter','Revenue'],['Q1','12']],{x:1,y:1,w:4,h:2,objectName:'figures'});
  const direct = await pptxBytes(ppt), parts = unzipSync(direct), slideFile = 'ppt/slides/slide1.xml', layoutFile = 'ppt/slideLayouts/slideLayout1.xml';
  const slide = strFromU8(parts[slideFile]), table = slide.match(/<p:graphicFrame>[^]*?<\/p:graphicFrame>/)?.[0];
  assert.ok(table);
  parts[slideFile] = strToU8(slide.replace(table,''));
  parts[layoutFile] = strToU8(strFromU8(parts[layoutFile]).replace('</p:spTree>',`${table}</p:spTree>`));
  const source = zipSync(parts);
  const changed = rewrite(source,layoutFile,xml => xml.replace('<a:t>12</a:t>','<a:t>13</a:t>'));
  await withPair(source,direct,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.notEqual(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(!has(report,'INHERITED_TEXT_UNAVAILABLE'),JSON.stringify(report));
  });
  await withPair(source,changed,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(has(report,'TABLE_CELLS_CHANGED'),JSON.stringify(report));
  });
});

test('text exchanged between named inherited shapes remains a quality failure', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addText('Alpha',{x:1,y:1,w:2,h:1,objectName:'first'});
  slide.addText('Beta',{x:1,y:2,w:2,h:1,objectName:'second'});
  const direct = await pptxBytes(ppt), source = inheritText(inheritText(direct));
  const changed = rewrite(source,'ppt/slideLayouts/slideLayout1.xml',xml => xml.replace('Alpha','TEMPORARY_TEXT').replace('Beta','Alpha').replace('TEMPORARY_TEXT','Beta'));
  await withPair(source,changed,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(has(report,'TEXT_CONTENT_CHANGED'),JSON.stringify(report));
  });
});

test('duplicate inherited names make an otherwise equal comparison uncertain', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addText('Alpha',{x:1,y:1,w:2,h:1,objectName:'duplicate'});
  slide.addText('Beta',{x:1,y:2,w:2,h:1,objectName:'duplicate'});
  const source = inheritText(inheritText(await pptxBytes(ppt)));
  await withPair(source,source,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(has(report,'AMBIGUOUS_INHERITED_OBJECT'),JSON.stringify(report));
  });
});

function pngChunk(type, data) {
  const result = Buffer.alloc(data.length+12);
  result.writeUInt32BE(data.length); result.write(type,4,'ascii'); data.copy(result,8);
  let crc = 0xffffffff;
  for (const byte of result.subarray(4,8+data.length)) {
    crc ^= byte;
    for (let bit=0;bit<8;bit++) crc = crc & 1 ? 0xedb88320 ^ (crc>>>1) : crc>>>1;
  }
  result.writeUInt32BE((crc^0xffffffff)>>>0,8+data.length);
  return result;
}
function pngPixel(pixel, level = 6) {
  const png = Buffer.concat([
    Buffer.from([137,80,78,71,13,10,26,10]),
    pngChunk('IHDR', Buffer.from([0,0,0,1,0,0,0,1,8,6,0,0,0])),
    pngChunk('IDAT', deflateSync(Buffer.from([0,...pixel]),{level})),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
  validatePngStructure(png);
  return png;
}
async function imageFixture(png) {
  const ppt = new PptxGenJS();
  ppt.addSlide().addImage({data:`data:image/png;base64,${png.toString('base64')}`,x:1,y:1,w:2,h:2,objectName:'photo'});
  return pptxBytes(ppt);
}
async function accepted(bytes) {
  const parsed = await readPptx(bytes);
  assert.equal(parsed.status, 'parsed', JSON.stringify(parsed.diagnostics));
}
function replaceImage(bytes, image) {
  const parts = unzipSync(bytes), file = Object.keys(parts).find(name => /^ppt\/media\/.*\.png$/i.test(name));
  assert.ok(file);
  parts[file] = image;
  return zipSync(parts);
}

test('an unchanged editable deck compares successfully', async () => {
  const source = await fixture();
  await withPair(source, source, async (compare, sourcePath, resultPath) => {
    const report = await compare(sourcePath, resultPath);
    assert.equal(report.status, 'success', JSON.stringify(report));
    assert.equal(report.source.slideCount, 1);
    assert.equal(report.result.slideCount, 1);
    assert.deepEqual(report.findings, []);
    assert.doesNotThrow(() => JSON.stringify(report));
  });
});

test('Unicode equivalents compare equal but meaningful text whitespace does not', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addText('Café 12', {x:1,y:1,w:3,h:1,objectName:'label'});
  const source = await pptxBytes(ppt);
  const normalized = rewrite(source, 'ppt/slides/slide1.xml', xml => xml.replace('Café 12', 'Cafe\u0301 12'));
  await withPair(source, normalized, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'success', JSON.stringify(report));
  });
  const changed = rewrite(source, 'ppt/slides/slide1.xml', xml => xml.replace('Café 12', 'Café  12'));
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure');
    assert.ok(has(report, 'TEXT_CONTENT_CHANGED'), JSON.stringify(report));
    assert.ok(report.findings.some(f => f.slide === 1 && JSON.stringify(f).includes('Café  12')));
  });
});

test('slide order follows presentation relationships rather than slide filenames', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addText('First', {x:1,y:1,w:2,h:1,objectName:'first'});
  ppt.addSlide().addText('Second', {x:1,y:1,w:2,h:1,objectName:'second'});
  const source = await pptxBytes(ppt);
  const changed = rewrite(source, 'ppt/presentation.xml', xml => {
    const ids = [...xml.matchAll(/<p:sldId\s[^>]*\/>/g)].map(m => m[0]);
    assert.equal(ids.length, 2);
    return xml.replace(ids[0], '__FIRST_SLIDE__').replace(ids[1], ids[0]).replace('__FIRST_SLIDE__', ids[1]);
  });
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.ok(has(report, 'SLIDE_ORDER_CHANGED'), JSON.stringify(report));
    assert.notEqual(report.status, 'success');
  });
});

test('slide size and slide count changes retain both values', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addText('A', {x:1,y:1,w:2,h:1});
  ppt.addSlide().addText('B', {x:1,y:1,w:2,h:1});
  const source = await pptxBytes(ppt);
  const changed = rewrite(source, 'ppt/presentation.xml', xml => xml.replace(/<p:sldId\s[^>]*\/>/, '').replace(/(<p:sldSz\s[^>]*cx=")\d+/, (_, prefix) => `${prefix}10000000`));
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure');
    assert.ok(has(report, 'SLIDE_COUNT_CHANGED'), JSON.stringify(report));
    assert.ok(has(report, 'SLIDE_SIZE_CHANGED'), JSON.stringify(report));
    assert.equal(report.findings.find(f => f.code === 'SLIDE_MISSING').source.number, 1);
  });
});

test('changed table cells and chart cache values are quality failures', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addTable([['Revenue', '12'], ['Cost', '9']], {x:1,y:1,w:3,h:1,objectName:'numbers'});
  slide.addChart(ppt.ChartType.bar, [{name:'Sales',labels:['Q1','Q2'],values:[12,17]}], {x:4,y:1,w:4,h:3,objectName:'sales'});
  const source = await pptxBytes(ppt);
  let changed = rewrite(source, 'ppt/slides/slide1.xml', xml => xml.replace('<a:t>12</a:t>', '<a:t>13</a:t>'));
  changed = rewrite(changed, 'ppt/charts/chart1.xml', xml => xml.replace('<c:v>17</c:v>', '<c:v>18</c:v>'));
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure');
    assert.ok(has(report, 'TABLE_CELLS_CHANGED'), JSON.stringify(report));
    assert.ok(has(report, 'CHART_VALUES_CHANGED'), JSON.stringify(report));
    assert.ok(report.findings.some(f => f.slide === 1 && f.code === 'CHART_VALUES_CHANGED' && JSON.stringify(f).includes('18')));
  });
});

test('a whole-slide picture replacing editable content is a quality failure', async () => {
  const before = new PptxGenJS(); before.layout = 'LAYOUT_WIDE';
  before.addSlide().addText('Editable', {x:1,y:1,w:3,h:1,objectName:'label'});
  const after = new PptxGenJS(); after.layout = 'LAYOUT_WIDE';
  after.addSlide().addImage({data:'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/a9sAAAAASUVORK5CYII=',x:0,y:0,w:13.3333333333,h:7.5});
  await withPair(await pptxBytes(before), await pptxBytes(after), async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure');
    assert.ok(has(report, 'IMAGE_ONLY_SLIDE'), JSON.stringify(report));
  });
});

test('changed object geometry and sibling z order are recorded', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addText('One', {x:1,y:1,w:2,h:1,objectName:'one'});
  slide.addText('Two', {x:2,y:2,w:2,h:1,objectName:'two'});
  const source = await pptxBytes(ppt);
  const changed = rewrite(source, 'ppt/slides/slide1.xml', xml => {
    const shapes = [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map(m => m[0]);
    assert.equal(shapes.length, 2);
    const moved = shapes[0].replace('<a:off x="914400"', '<a:off x="1828800"');
    assert.notEqual(moved, shapes[0]);
    return xml.replace(shapes[0], '__FIRST_SHAPE__').replace(shapes[1], moved).replace('__FIRST_SHAPE__', shapes[1]);
  });
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.ok(has(report, 'OBJECT_GEOMETRY_CHANGED'), JSON.stringify(report));
    assert.ok(has(report, 'OBJECT_Z_ORDER_CHANGED'), JSON.stringify(report));
  });
});

test('duplicate object names are explicitly marked for review', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addText('One', {x:1,y:1,w:2,h:1,objectName:'duplicate'});
  slide.addText('Two', {x:2,y:2,w:2,h:1,objectName:'duplicate'});
  const source = await pptxBytes(ppt);
  await withPair(source, source, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'warning');
    assert.ok(has(report, 'AMBIGUOUS_OBJECT_NAME'), JSON.stringify(report));
  });
});

test('unreadable comparison input reports not_run instead of success', async () => {
  const source = await fixture();
  await withPair(source, source, async (compare, a, b) => {
    await rm(b);
    const report = await compare(a,b);
    assert.equal(report.status, 'not_run');
    assert.ok(has(report, 'COMPARISON_NOT_RUN'));
  });
});

test('values exchanged between named objects are not hidden by equal slide totals', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addText('First', {x:1,y:1,w:2,h:1,objectName:'one'});
  slide.addText('Second', {x:3,y:1,w:2,h:1,objectName:'two'});
  slide.addChart(ppt.ChartType.bar, [{name:'First series',labels:['A'],values:[12]}], {x:1,y:3,w:3,h:2});
  slide.addChart(ppt.ChartType.bar, [{name:'Second series',labels:['B'],values:[99]}], {x:5,y:3,w:3,h:2});
  const source = await pptxBytes(ppt), parts = unzipSync(source);
  const chartFiles = Object.keys(parts).filter(name => /^ppt\/charts\/chart\d+\.xml$/.test(name));
  assert.equal(chartFiles.length, 2);
  const xml = strFromU8(parts['ppt/slides/slide1.xml']);
  parts['ppt/slides/slide1.xml'] = strToU8(xml.replace('First</a:t>','__FIRST__</a:t>').replace('Second</a:t>','First</a:t>').replace('__FIRST__</a:t>','Second</a:t>'));
  [parts[chartFiles[0]],parts[chartFiles[1]]] = [parts[chartFiles[1]],parts[chartFiles[0]]];
  await withPair(source, zipSync(parts), async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure', JSON.stringify(report));
    assert.ok(has(report, 'TEXT_CONTENT_CHANGED'), JSON.stringify(report));
    assert.ok(has(report, 'CHART_VALUES_CHANGED'), JSON.stringify(report));
  });
});

test('removing a group while retaining its child requires review', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addText('Child', {x:1,y:1,w:2,h:1,objectName:'child'});
  const ungrouped = await pptxBytes(ppt);
  const grouped = rewrite(ungrouped, 'ppt/slides/slide1.xml', xml => {
    const shape = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/)[0];
    return xml.replace(shape, `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="5143500"/><a:chOff x="0" y="0"/><a:chExt cx="9144000" cy="5143500"/></a:xfrm></p:grpSpPr>${shape}</p:grpSp>`);
  });
  await withPair(grouped, ungrouped, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.ok(has(report, 'OBJECT_GROUP_CHANGED'), JSON.stringify(report));
  });
});

test('a chart reference without cached series data cannot silently pass', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addChart(ppt.ChartType.bar, [{name:'Sales',labels:['A'],values:[12]}], {x:1,y:1,w:3,h:2});
  const source = await pptxBytes(ppt);
  const chartFile = Object.keys(unzipSync(source)).find(name => /^ppt\/charts\/chart\d+\.xml$/.test(name));
  const missing = rewrite(source, chartFile, xml => xml.replace(/<c:numCache>[\s\S]*?<\/c:numCache>/, ''));
  await withPair(missing, missing, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.ok(has(report, 'CHART_DATA_UNAVAILABLE'), JSON.stringify(report));
  });
});

test('chart category cache changes are compared even in multi-level caches', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addChart(ppt.ChartType.bar, [{name:'Sales',labels:['North','South'],values:[12,17]}], {x:1,y:1,w:3,h:2});
  const source = await pptxBytes(ppt);
  const chartFile = Object.keys(unzipSync(source)).find(name => /^ppt\/charts\/chart\d+\.xml$/.test(name));
  const changed = rewrite(source, chartFile, xml => xml.replace('<c:v>South</c:v>', '<c:v>West</c:v>'));
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure', JSON.stringify(report));
    assert.ok(has(report, 'CHART_VALUES_CHANGED'), JSON.stringify(report));
  });
});

test('an adjacent background merged into its matching editable text is flagged for review', async () => {
  const before = new PptxGenJS(), after = new PptxGenJS();
  const box = {x:1,y:1,w:3,h:1};
  const appearance = {fill:{color:'00B050'},line:{color:'4472C4',width:1,dashType:'solid'}};
  const slide = before.addSlide();
  slide.addShape(before.ShapeType.rect, {...box,...appearance,objectName:'label::background'});
  slide.addText('Revenue 12', {...box,objectName:'label'});
  after.addSlide().addText('Revenue 12', {...box,...appearance,objectName:'label'});
  await withPair(await pptxBytes(before),await pptxBytes(after),async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(has(report,'EDITABLE_OBJECT_MERGED'),JSON.stringify(report));
    assert.ok(!has(report,'EDITABLE_OBJECT_LOSS'),JSON.stringify(report));
  });
});

test('a merged background inset by half the stroke is reported with its original bounds', async () => {
  const before = new PptxGenJS(), after = new PptxGenJS(), slide = before.addSlide();
  const box = {x:1,y:1,w:3,h:1}, inset = 6350/914400;
  const appearance = {fill:{color:'00B050'},line:{color:'4472C4',width:1,dashType:'solid'}};
  slide.addShape(before.ShapeType.rect, {x:box.x+inset,y:box.y+inset,w:box.w-2*inset,h:box.h-2*inset,...appearance,objectName:'label::background'});
  slide.addText('Revenue 12', {...box,objectName:'label'});
  after.addSlide().addText('Revenue 12', {...box,...appearance,objectName:'label'});
  await withPair(await pptxBytes(before),await pptxBytes(after),async (compare,a,b) => {
    const report = await compare(a,b), merged = report.findings.find(f=>f.code==='EDITABLE_OBJECT_MERGED');
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(merged,JSON.stringify(report));
    assert.notDeepEqual(merged.source.value.background.boxEmu,merged.result.value.text.boxEmu);
    assert.ok(!has(report,'EDITABLE_OBJECT_LOSS'),JSON.stringify(report));
  });
});

test('a fully transparent outline can change width when the background is merged', async () => {
  const before = new PptxGenJS(), after = new PptxGenJS(), slide = before.addSlide();
  const box = {x:1,y:1,w:3,h:1};
  const appearance = {fill:{color:'00B050'},line:{color:'FFFFFF',width:1,transparency:100,dashType:'solid'}};
  slide.addShape(before.ShapeType.rect, {...box,...appearance,objectName:'label::background'});
  slide.addText('Revenue 12', {...box,objectName:'label'});
  after.addSlide().addText('Revenue 12', {...box,...appearance,objectName:'label'});
  const result = rewrite(await pptxBytes(after),'ppt/slides/slide1.xml',xml => xml.replace('<a:ln w="12700">','<a:ln>'));
  await withPair(await pptxBytes(before),result,async (compare,a,b) => {
    const report = await compare(a,b), merged = report.findings.find(f=>f.code==='EDITABLE_OBJECT_MERGED');
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(merged,JSON.stringify(report));
    assert.equal(merged.source.value.appearance.lineWidth,12700);
    assert.equal(merged.result.value.appearance.lineWidth,null);
  });
});

test('a background is still a loss when the result does not retain its fill or outline', async () => {
  const before = new PptxGenJS(), slide = before.addSlide();
  const box = {x:1,y:1,w:3,h:1};
  slide.addShape(before.ShapeType.rect, {...box,fill:{color:'00B050'},line:{color:'4472C4',width:1,dashType:'solid'},objectName:'label::background'});
  slide.addText('Revenue 12', {...box,objectName:'label'});
  const source = await pptxBytes(before);
  for (const appearance of [
    {fill:{color:'FFFFFF'},line:{color:'4472C4',width:1,dashType:'solid'}},
    {fill:{color:'00B050'},line:{color:'FF0000',width:1,dashType:'solid'}},
  ]) {
    const after = new PptxGenJS();
    after.addSlide().addText('Revenue 12', {...box,...appearance,objectName:'label'});
    await withPair(source,await pptxBytes(after),async (compare,a,b) => {
      const report = await compare(a,b);
      assert.equal(report.status,'quality_failure',JSON.stringify(report));
      assert.ok(has(report,'EDITABLE_OBJECT_LOSS'),JSON.stringify(report));
    });
  }
});

test('a changed text format does not prove that a background was safely merged', async () => {
  const before = new PptxGenJS(), after = new PptxGenJS(), slide = before.addSlide();
  const box = {x:1,y:1,w:3,h:1};
  const appearance = {fill:{color:'00B050'},line:{color:'4472C4',width:1,dashType:'solid'}};
  slide.addShape(before.ShapeType.rect, {...box,...appearance,objectName:'label::background'});
  slide.addText('Revenue 12', {...box,fontSize:14,objectName:'label'});
  after.addSlide().addText('Revenue 12', {...box,...appearance,fontSize:15,objectName:'label'});
  await withPair(await pptxBytes(before),await pptxBytes(after),async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(has(report,'EDITABLE_OBJECT_LOSS'),JSON.stringify(report));
  });
});

test('similarly named but distant shapes are not presumed to have merged', async () => {
  const before = new PptxGenJS(), after = new PptxGenJS(), slide = before.addSlide();
  const box = {x:1,y:1,w:3,h:1};
  const appearance = {fill:{color:'00B050'},line:{color:'4472C4',width:1,dashType:'solid'}};
  slide.addShape(before.ShapeType.rect, {...box,x:5,...appearance,objectName:'label::background'});
  slide.addText('Revenue 12', {...box,objectName:'label'});
  after.addSlide().addText('Revenue 12', {...box,...appearance,objectName:'label'});
  await withPair(await pptxBytes(before),await pptxBytes(after),async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(has(report,'EDITABLE_OBJECT_LOSS'),JSON.stringify(report));
  });
});

test('merging a background does not hide an unrelated missing shape', async () => {
  const before = new PptxGenJS(), after = new PptxGenJS(), slide = before.addSlide();
  const box = {x:1,y:1,w:3,h:1};
  const appearance = {fill:{color:'00B050'},line:{color:'4472C4',width:1,dashType:'solid'}};
  slide.addShape(before.ShapeType.rect, {...box,...appearance,objectName:'label::background'});
  slide.addText('Revenue 12', {...box,objectName:'label'});
  slide.addShape(before.ShapeType.rect, {x:5,y:1,w:1,h:1,objectName:'lost'});
  after.addSlide().addText('Revenue 12', {...box,...appearance,objectName:'label'});
  await withPair(await pptxBytes(before),await pptxBytes(after),async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'quality_failure',JSON.stringify(report));
    assert.ok(has(report,'EDITABLE_OBJECT_MERGED'),JSON.stringify(report));
    assert.ok(report.findings.some(f=>f.code==='EDITABLE_OBJECT_LOSS'&&JSON.stringify(f.source).includes('lost')),JSON.stringify(report));
  });
});

test('a vanished editable shape is a failure even when another shape remains', async () => {
  const ppt = new PptxGenJS(), slide = ppt.addSlide();
  slide.addShape(ppt.ShapeType.rect, {x:1,y:1,w:1,h:1,objectName:'lost'});
  slide.addShape(ppt.ShapeType.rect, {x:3,y:1,w:1,h:1,objectName:'retained'});
  const source = await pptxBytes(ppt);
  const changed = rewrite(source, 'ppt/slides/slide1.xml', xml => {
    const shape = [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map(m => m[0]).find(s => s.includes('name="lost"'));
    assert.ok(shape);
    return xml.replace(shape, '');
  });
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'quality_failure', JSON.stringify(report));
    assert.ok(has(report, 'EDITABLE_OBJECT_LOSS'), JSON.stringify(report));
    assert.ok(report.findings.some(f => f.code === 'EDITABLE_OBJECT_LOSS' && JSON.stringify(f.source).includes('lost')));
  });
});

test('a moved group records the changed effective position of its child', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addShape(ppt.ShapeType.rect, {x:1,y:1,w:1,h:1,objectName:'child'});
  const ungrouped = await pptxBytes(ppt);
  const grouped = rewrite(ungrouped, 'ppt/slides/slide1.xml', xml => {
    const shape = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/)[0];
    return xml.replace(shape, `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="5143500"/><a:chOff x="0" y="0"/><a:chExt cx="9144000" cy="5143500"/></a:xfrm></p:grpSpPr>${shape}</p:grpSp>`);
  });
  const moved = rewrite(grouped, 'ppt/slides/slide1.xml', xml => {
    const groupAt = xml.indexOf('name="group"');
    assert.ok(groupAt >= 0);
    return xml.slice(0,groupAt) + xml.slice(groupAt).replace('<a:off x="0" y="0"/>', '<a:off x="914400" y="0"/>');
  });
  await withPair(grouped, moved, async (compare, a, b) => {
    const report = await compare(a,b);
    const childFinding = report.findings.find(f => f.code === 'OBJECT_GEOMETRY_CHANGED' && f.source?.value?.name === 'child');
    assert.ok(childFinding, JSON.stringify(report));
    assert.equal(childFinding.source.value.slideBoxEmu.x, 914400);
    assert.equal(childFinding.result.value.slideBoxEmu.x, 1828800);
  });
});

test('a changed preset shape is recorded when geometry and names stay equal', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addShape(ppt.ShapeType.rect, {x:1,y:1,w:1,h:1,objectName:'shape'});
  const source = await pptxBytes(ppt);
  const changed = rewrite(source, 'ppt/slides/slide1.xml', xml => xml.replace('prst="rect"', 'prst="ellipse"'));
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.notEqual(report.status, 'success', JSON.stringify(report));
    assert.ok(has(report, 'OBJECT_SHAPE_CHANGED'), JSON.stringify(report));
  });
});

test('equivalent decimal spellings in chart caches preserve numeric values', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addChart(ppt.ChartType.bar, [{name:'Sales',labels:['A'],values:[0.5]}], {x:1,y:1,w:3,h:2});
  const source = await pptxBytes(ppt);
  const chartFile = Object.keys(unzipSync(source)).find(name => /^ppt\/charts\/chart\d+\.xml$/.test(name));
  const changed = rewrite(source, chartFile, xml => xml.replace('<c:v>0.5</c:v>', '<c:v>.500</c:v>'));
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'success', JSON.stringify(report));
  });
});

test('carriage returns and line feeds compare as the same text line ending', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addText('AB', {x:1,y:1,w:3,h:1,objectName:'lines'});
  const original = await pptxBytes(ppt);
  const source = rewrite(original, 'ppt/slides/slide1.xml', xml => xml.replace('<a:t>AB</a:t>', '<a:t>A&#13;B</a:t>'));
  const result = rewrite(original, 'ppt/slides/slide1.xml', xml => xml.replace('<a:t>AB</a:t>', '<a:t>A&#10;B</a:t>'));
  await withPair(source, result, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'success', JSON.stringify(report));
  });
});

test('exactly preserved text split across editable objects is a review item', async () => {
  const before = new PptxGenJS();
  before.addSlide().addText('Hello world', {x:1,y:1,w:3,h:1,objectName:'first'});
  const after = new PptxGenJS(), slide = after.addSlide();
  slide.addText('Hello ', {x:1,y:1,w:1.5,h:1,objectName:'first'});
  slide.addText('world', {x:2.5,y:1,w:1.5,h:1,objectName:'second'});
  const source = await pptxBytes(before), result = await pptxBytes(after);
  for (const [a,b] of [[source,result],[result,source]]) await withPair(a,b,async (compare, x, y) => {
    const report = await compare(x,y);
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.ok(has(report, 'TEXT_SEGMENTATION_CHANGED'), JSON.stringify(report));
  });
});

test('a missing chart cache is uncertain rather than proof of changed values', async () => {
  const ppt = new PptxGenJS();
  ppt.addSlide().addChart(ppt.ChartType.bar, [{name:'Sales',labels:['A'],values:[12]}], {x:1,y:1,w:3,h:2});
  const source = await pptxBytes(ppt);
  const chartFile = Object.keys(unzipSync(source)).find(name => /^ppt\/charts\/chart\d+\.xml$/.test(name));
  const missing = rewrite(source, chartFile, xml => xml.replace(/<c:numCache>[\s\S]*?<\/c:numCache>/, ''));
  await withPair(source, missing, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.ok(has(report, 'CHART_DATA_UNAVAILABLE'), JSON.stringify(report));
  });
});

test('a valid nonstandard slide part name is resolved through relationships', async () => {
  const source = await fixture(), parts = unzipSync(source);
  parts['ppt/slides/custom.xml'] = parts['ppt/slides/slide1.xml'];
  delete parts['ppt/slides/slide1.xml'];
  if (parts['ppt/slides/_rels/slide1.xml.rels']) {
    parts['ppt/slides/_rels/custom.xml.rels'] = parts['ppt/slides/_rels/slide1.xml.rels'];
    delete parts['ppt/slides/_rels/slide1.xml.rels'];
  }
  for (const name of ['ppt/_rels/presentation.xml.rels','[Content_Types].xml']) {
    parts[name] = strToU8(strFromU8(parts[name]).replaceAll('slide1.xml', 'custom.xml'));
  }
  await withPair(source, zipSync(parts), async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'success', JSON.stringify(report));
    assert.equal(report.result.slides[0].file, 'ppt/slides/custom.xml');
  });
});

test('a different valid image at the same location requires review', async () => {
  const source = await imageFixture(pngPixel([255,0,0,255]));
  const result = replaceImage(source, pngPixel([0,0,255,255]));
  await accepted(source); await accepted(result);
  await withPair(source, result, async (compare, a, b) => {
    const report = await compare(a,b), finding = report.findings.find(f => f.code === 'IMAGE_DATA_CHANGED');
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.equal(finding?.slide, 1);
    assert.notEqual(finding.source.value.image.sha256, finding.result.value.image.sha256);
    assert.ok(finding.source.value.image.file.startsWith('ppt/media/'));
  });
});

test('image re-encoding remains a warning because bytes alone do not establish visual loss', async () => {
  const uncompressed = pngPixel([4,5,6,255],0), compressed = pngPixel([4,5,6,255],9);
  assert.notDeepEqual(uncompressed, compressed);
  const source = await imageFixture(uncompressed), result = replaceImage(source, compressed);
  await accepted(source); await accepted(result);
  await withPair(source, result, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.ok(has(report, 'IMAGE_DATA_CHANGED'), JSON.stringify(report));
  });
});

test('image content is found through arbitrary relationship IDs and part names', async () => {
  const source = await imageFixture(pngPixel([255,0,0,255])), parts = unzipSync(source);
  const slideName = 'ppt/slides/slide1.xml', relName = 'ppt/slides/_rels/slide1.xml.rels';
  const slide = strFromU8(parts[slideName]), rel = strFromU8(parts[relName]);
  const id = slide.match(/<a:blip[^>]*r:embed="([^"]+)"/)[1];
  const image = Object.keys(parts).find(name => /^ppt\/media\/.*\.png$/i.test(name));
  const oldName = image.slice('ppt/media/'.length);
  parts[slideName] = strToU8(slide.replace(`r:embed="${id}"`, 'r:embed="rIdCustomImage"'));
  parts[relName] = strToU8(rel.replace(`Id="${id}"`, 'Id="rIdCustomImage"').replace(oldName, 'unusual-name.png'));
  parts['ppt/media/unusual-name.png'] = parts[image]; delete parts[image];
  const relocated = zipSync(parts), changed = replaceImage(relocated, pngPixel([0,255,0,255]));
  await accepted(source); await accepted(relocated); await accepted(changed);
  await withPair(source, relocated, async (compare, a, b) => {
    const report = await compare(a,b);
    assert.equal(report.status, 'success', JSON.stringify(report));
  });
  await withPair(source, changed, async (compare, a, b) => {
    const report = await compare(a,b), finding = report.findings.find(f => f.code === 'IMAGE_DATA_CHANGED');
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.equal(finding?.result.value.image.file, 'ppt/media/unusual-name.png');
  });
});

test('a changed picture crop is recorded independently of image bytes', async () => {
  const source = await imageFixture(pngPixel([255,0,0,255]));
  const result = rewrite(source, 'ppt/slides/slide1.xml', xml => xml.replace('</a:blip>', '</a:blip><a:srcRect l="10000"/>'));
  await accepted(source); await accepted(result);
  await withPair(source, result, async (compare, a, b) => {
    const report = await compare(a,b), finding = report.findings.find(f => f.code === 'IMAGE_CROP_CHANGED');
    assert.equal(report.status, 'warning', JSON.stringify(report));
    assert.equal(finding?.source.value.image.crop.l, 0);
    assert.equal(finding.result.value.image.crop.l, 10000);
  });
});

test('pictures exchanged between slides do not prove the slides were reordered', async () => {
  const ppt = new PptxGenJS();
  for (const pixel of [[255,0,0,255],[0,0,255,255]]) {
    ppt.addSlide().addImage({data:`data:image/png;base64,${pngPixel(pixel).toString('base64')}`,x:1,y:1,w:2,h:2,objectName:'photo'});
  }
  const source = await pptxBytes(ppt), parts = unzipSync(source);
  const files = Object.keys(parts).filter(name => /^ppt\/media\/.*\.png$/i.test(name));
  assert.equal(files.length,2);
  [parts[files[0]],parts[files[1]]] = [parts[files[1]],parts[files[0]]];
  const result = zipSync(parts);
  await accepted(source); await accepted(result);
  await withPair(source, result, async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.equal(report.findings.filter(f => f.code === 'IMAGE_DATA_CHANGED').length,2);
    assert.ok(!has(report,'SLIDE_ORDER_CHANGED'),JSON.stringify(report));
  });
});

test('a picture effect change is recorded even when the image bytes stay equal', async () => {
  const source = await imageFixture(pngPixel([255,0,0,255]));
  const result = rewrite(source,'ppt/slides/slide1.xml',xml => xml.replace('</a:blip>','<a:alphaModFix amt="50000"/></a:blip>'));
  await accepted(source); await accepted(result);
  await withPair(source,result,async (compare,a,b) => {
    const report = await compare(a,b);
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(has(report,'IMAGE_RENDERING_CHANGED'),JSON.stringify(report));
  });
});

test('a changed SVG alternative is reported when its PNG fallback is unchanged', async () => {
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="40" height="40"><rect width="40" height="40" fill="#4499ff"/></svg>';
  const ppt = new PptxGenJS();
  ppt.addSlide().addImage({data:`data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')}`,x:1,y:1,w:2,h:2,objectName:'vector'});
  const parts = unzipSync(await pptxBytes(ppt));
  const pngFile = Object.keys(parts).find(name => /^ppt\/media\/.*\.png$/i.test(name));
  const svgFile = Object.keys(parts).find(name => /^ppt\/media\/.*\.svg$/i.test(name));
  assert.ok(pngFile && svgFile);
  parts[pngFile] = pngPixel([255,0,0,255]);
  const source = zipSync(parts);
  parts[svgFile] = strToU8(svg.replace('#4499ff','#ff0000'));
  const result = zipSync(parts);
  await accepted(source); await accepted(result);
  await withPair(source,result,async (compare,a,b) => {
    const report = await compare(a,b), finding = report.findings.find(f => f.code === 'IMAGE_DATA_CHANGED');
    assert.equal(report.status,'warning',JSON.stringify(report));
    assert.ok(finding?.source.value.image.references.some(ref => ref.file === svgFile),JSON.stringify(report));
    assert.equal(finding.source.value.image.sha256,finding.result.value.image.sha256);
  });
});
