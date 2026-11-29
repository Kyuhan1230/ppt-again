// Both files must already have passed the conversion path's PPTX safety checks.
import {readFile} from 'node:fs/promises';
import {createHash} from 'node:crypto';
import {posix} from 'node:path';
import {DOMParser} from '@xmldom/xmldom';
import {unzipSync,zipSync,strFromU8} from 'fflate';
import {inspectPptxIndependently} from '../tests/inspect-pptx.mjs';

const descendants = (node, name) => [...node.getElementsByTagNameNS('*', name)];
const children = (node, name) => [...node.childNodes].filter(n => n.localName === name);
const child = (node, name) => children(node, name)[0];
const normalized = value => value.normalize('NFC').replace(/\r\n?/g, '\n');
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const counts = objects => Object.fromEntries([...new Set(objects.map(o => o.kind))].sort().map(kind => [kind, objects.filter(o => o.kind === kind).length]));
const evidence = object => object && ({id:object.id,name:object.name,kind:object.kind,shape:object.shape ?? null,parentId:object.parentId,order:object.order,boxEmu:object.boxEmu,slideBoxEmu:object.slideBoxEmu});
const bag = values => values.map(value => JSON.stringify(value)).sort();

function xml(parts, file) {
  if (!parts[file]) throw new Error(`PPTX part is missing: ${file}`);
  return new DOMParser({onError:() => {throw new Error(`Invalid XML in ${file}`);}}).parseFromString(strFromU8(parts[file]), 'application/xml');
}

function relationships(parts, owner) {
  const relFile = posix.join(posix.dirname(owner), '_rels', `${posix.basename(owner)}.rels`);
  if (!parts[relFile]) return new Map();
  return new Map(descendants(xml(parts, relFile), 'Relationship').filter(r => r.getAttribute('TargetMode') !== 'External').map(r => {
    const target = decodeURI(r.getAttribute('Target'));
    return [r.getAttribute('Id'), target.startsWith('/') ? target.slice(1) : posix.normalize(posix.join(posix.dirname(owner), target))];
  }));
}

function imageData(node, parts, rels, hashes) {
  const fill = child(node, 'blipFill'), blip = fill && child(fill, 'blip');
  const relationNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const references = [];
  if (blip) for (const element of [blip,...descendants(blip, '*')]) {
    for (const attribute of [...element.attributes]) {
      if (attribute.namespaceURI !== relationNS || !['embed','link'].includes(attribute.localName)) continue;
      const file = rels.get(attribute.value) || null, bytes = file && parts[file];
      if (bytes?.length && !hashes.has(file)) hashes.set(file,createHash('sha256').update(bytes).digest('hex'));
      references.push({role:`${element.localName}:${attribute.localName}`,relationshipId:attribute.value,file,sha256:bytes?.length ? hashes.get(file) : null,bytes:bytes?.length ?? null});
    }
  }
  const canonical = element => ({
    name:`${element.namespaceURI || ''}:${element.localName}`,
    attributes:[...element.attributes].filter(a => a.namespaceURI !== 'http://www.w3.org/2000/xmlns/' && a.namespaceURI !== relationNS).map(a => [`${a.namespaceURI || ''}:${a.localName}`,a.value]).sort((a,b) => a[0].localeCompare(b[0])),
    children:[...element.childNodes].filter(n => n.nodeType === 1).map(canonical),
  });
  const rectangle = element => Object.fromEntries(['l','t','r','b'].map(side => [side,Number(element?.getAttribute(side) || 0)]));
  const stretch = fill && child(fill, 'stretch'), tile = fill && child(fill, 'tile');
  const rendering = {
    mode:tile ? 'tile' : stretch ? 'stretch' : null,
    tile:tile ? canonical(tile) : null,
    fillRect:rectangle(stretch && child(stretch, 'fillRect')),
    effects:blip ? [...blip.childNodes].filter(n => n.nodeType === 1).map(canonical) : [],
  };
  const primary = references.find(reference => reference.role === 'blip:embed') || references[0];
  return {file:primary?.file ?? null,sha256:primary?.sha256 ?? null,bytes:primary?.bytes ?? null,crop:rectangle(fill && child(fill,'srcRect')),rendering,references};
}

const imageSignature = image => image?.references.map(reference => ({role:reference.role,sha256:reference.sha256}));

// Restrict merge recognition to simple, directly specified native shapes.
// Unknown effects, style references, gradients and picture fills remain losses.
function shapeAppearance(node) {
  const props = child(node,'spPr');
  const nv = child(node,'nvSpPr'), nonvisual = nv && child(nv,'cNvPr');
  if (!props || !nonvisual || descendants(nv,'ph').length || !['','0','false'].includes(nonvisual.getAttribute('hidden') ?? '') || [...nonvisual.childNodes].some(n => n.nodeType === 1)) return null;
  if ([...node.childNodes].some(n => n.nodeType === 1 && !['nvSpPr','spPr','txBody'].includes(n.localName))) return null;
  if ([...props.attributes].some(a => a.namespaceURI !== 'http://www.w3.org/2000/xmlns/')) return null;
  const elements = [...props.childNodes].filter(n => n.nodeType === 1);
  if (elements.some(n => !['xfrm','prstGeom','solidFill','noFill','ln'].includes(n.localName))) return null;
  const geometry = child(props,'prstGeom'), fills = elements.filter(n => ['solidFill','noFill'].includes(n.localName));
  if (!geometry || fills.length !== 1 || children(props,'prstGeom').length !== 1 || children(props,'xfrm').length !== 1 || children(props,'ln').length > 1) return null;
  const canonical = element => element && ({
    name:`${element.namespaceURI || ''}:${element.localName}`,
    attributes:[...element.attributes].filter(a => a.namespaceURI !== 'http://www.w3.org/2000/xmlns/').map(a => [`${a.namespaceURI || ''}:${a.localName}`,a.value]).sort((a,b) => a[0].localeCompare(b[0])),
    children:[...element.childNodes].filter(n => n.nodeType === 1).map(canonical),
    text:[...element.childNodes].filter(n => n.nodeType === 3 && (element.localName === 't' || n.data.trim())).map(n => n.data).join(''),
  });
  const line = child(props,'ln'), lineFill = line && child(line,'solidFill');
  const colors = lineFill ? [...lineFill.childNodes].filter(n => n.nodeType === 1) : [];
  const alpha = colors.length === 1 && children(colors[0],'alpha').length === 1 && child(colors[0],'alpha');
  const transparentLine = Boolean(alpha && alpha.getAttribute('val') === '0' && !descendants(colors[0],'alphaMod').length && !descendants(colors[0],'alphaOff').length);
  const emptyLine = !line || (!line.attributes.length && ![...line.childNodes].some(n => n.nodeType === 1)) || Boolean(child(line,'noFill'));
  const body = child(node,'txBody');
  const textBodyHash = body ? createHash('sha256').update(JSON.stringify(canonical(body))).digest('hex') : null;
  return {fill:canonical(fills[0]),geometry:canonical(geometry),line:canonical(line),lineWidth:line?.hasAttribute('w') ? Number(line.getAttribute('w')) : null,transparentLine,emptyLine,textBodyHash};
}

function textBody(body) {
  if (!body) return '';
  return normalized(children(body, 'p').map(p => [...p.childNodes].map(node => {
    if (node.localName === 'br') return '\n';
    if (node.localName === 'tab') return '\t';
    if (node.localName === 'r' || node.localName === 'fld') return descendants(node, 't').map(t => t.textContent).join('');
    return '';
  }).join('')).join('\n'));
}
const tableCells = table => children(table, 'tr').map(row => children(row, 'tc').map(cell => textBody(child(cell, 'txBody'))));

// Template shapes are not slide objects, but their visible text is still part
// of the slide. Follow the actual relationships instead of scanning every
// layout/master, and keep this separate from editable slide-object matching.
function inheritedText(parts, slideFile, slideDoc) {
  const texts = [], tables = [], issues = [];
  function booleanAttribute(node, name, fallback, location) {
    if (!node?.hasAttribute(name)) return fallback;
    const value = node.getAttribute(name);
    if (value === '1' || value === 'true') return true;
    if (value === '0' || value === 'false') return false;
    issues.push(`${location}: invalid ${name} value ${value}`);
    return null;
  }
  function relatedPart(owner, type) {
    const relFile = posix.join(posix.dirname(owner), '_rels', `${posix.basename(owner)}.rels`);
    if (!parts[relFile]) {issues.push(`${owner}: missing ${type} relationship`); return null;}
    const rels = descendants(xml(parts, relFile), 'Relationship').filter(r => {
      const relType = r.getAttribute('Type');
      return relType === `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}` || relType === `http://purl.oclc.org/ooxml/officeDocument/relationships/${type}`;
    });
    if (rels.length !== 1 || rels[0].getAttribute('TargetMode') === 'External') {
      issues.push(`${owner}: missing, external, or ambiguous ${type} relationship`); return null;
    }
    const target = decodeURI(rels[0].getAttribute('Target'));
    const file = target.startsWith('/') ? target.slice(1) : posix.normalize(posix.join(posix.dirname(owner), target));
    if (!target || !parts[file]) {issues.push(`${owner}: missing ${type} part ${target}`); return null;}
    return file;
  }
  function layerDocument(file, rootName) {
    const doc = xml(parts, file), root = doc.documentElement;
    const trees = descendants(root, 'spTree');
    if (root.localName !== rootName || trees.length !== 1) {
      issues.push(`${file}: invalid ${rootName} shape tree`); return null;
    }
    return {doc,tree:trees[0]};
  }
  function visit(parent, layer, file, showShapes) {
    for (const node of [...parent.childNodes]) {
      if (node.nodeType !== 1 || ['nvGrpSpPr','grpSpPr','extLst'].includes(node.localName)) continue;
      const nvName = {sp:'nvSpPr',pic:'nvPicPr',graphicFrame:'nvGraphicFramePr',cxnSp:'nvCxnSpPr',grpSp:'nvGrpSpPr'}[node.localName];
      if (!nvName) {
        issues.push(`${file}: unsupported inherited object ${node.localName}`); continue;
      }
      const nv = child(node,nvName), properties = nv && child(nv,'cNvPr');
      if (!nv || !properties) {issues.push(`${file}: inherited ${node.localName} lacks nonvisual properties`); continue;}
      const hidden = booleanAttribute(properties,'hidden',false,file);
      if (hidden === null || hidden) continue;
      const placeholder = child(child(nv,'nvPr'), 'ph');
      if (placeholder) {
        const type = placeholder.getAttribute('type');
        if (['dt','ftr','hdr','sldNum'].includes(type)) issues.push(`${file}: ${type} placeholder visibility or dynamic text is unresolved`);
        continue;
      }
      if (node.localName === 'grpSp') {visit(node,layer,file,showShapes); continue;}
      if (!showShapes) continue;
      if (node.localName === 'sp') {
        const body = child(node,'txBody'), value = textBody(body);
        if (body && descendants(body,'fld').length) issues.push(`${file}: inherited text contains a dynamic field`);
        if (value.length) texts.push({name:properties.getAttribute('name'),id:properties.getAttribute('id'),text:value,layer,file});
      } else if (node.localName === 'graphicFrame') {
        const found = descendants(node,'tbl');
        if (found.length !== 1) issues.push(`${file}: inherited graphic frame text cannot be fully inspected`);
        else {
          if (descendants(found[0],'fld').length) issues.push(`${file}: inherited table contains a dynamic field`);
          tables.push({name:properties.getAttribute('name'),id:properties.getAttribute('id'),cells:tableCells(found[0]),layer,file});
        }
      }
    }
  }
  const showSlide = booleanAttribute(slideDoc.documentElement,'showMasterSp',true,slideFile);
  const layoutFile = relatedPart(slideFile,'slideLayout');
  if (!layoutFile) return {texts,tables,issues};
  const layout = layerDocument(layoutFile,'sldLayout');
  if (!layout) return {texts,tables,issues};
  const showMaster = booleanAttribute(layout.doc.documentElement,'showMasterSp',true,layoutFile);
  const masterFile = relatedPart(layoutFile,'slideMaster');
  if (masterFile) {
    const master = layerDocument(masterFile,'sldMaster');
    if (master) visit(master.tree,'master',masterFile,showSlide === true && showMaster === true);
  }
  visit(layout.tree,'layout',layoutFile,showSlide === true);
  return {texts,tables,issues};
}

// Compare decimal chart values mathematically without rounding long integers.
function numeric(value) {
  const match = value.trim().match(/^([+-]?)(?:(\d+)(?:\.(\d*))?|\.(\d+))(?:[eE]([+-]?\d+))?$/);
  if (!match) return value;
  const fraction = match[3] ?? match[4] ?? '';
  let digits = ((match[2] || '') + fraction).replace(/^0+/, '');
  if (!digits) return '0';
  let exponent = BigInt(match[5] || 0) - BigInt(fraction.length);
  while (digits.endsWith('0')) {digits = digits.slice(0, -1); exponent++;}
  return `${match[1] === '-' ? '-' : ''}${digits}e${exponent}`;
}

function chartData(parts, file) {
  const doc = xml(parts, file), issues = [];
  const series = descendants(doc, 'ser').map((ser, index) => {
    const fields = {};
    for (const name of ['tx','cat','val','xVal','yVal','bubbleSize']) {
      const field = child(ser, name);
      if (!field) continue;
      const cache = ['numCache','strCache','numLit','strLit','multiLvlStrCache'].map(n => descendants(field, n)[0]).find(Boolean);
      if (cache) {
        const isNumeric = cache.localName.startsWith('num');
        const levels = cache.localName === 'multiLvlStrCache' ? children(cache, 'lvl') : [cache];
        fields[name] = levels.flatMap((level,levelIndex) => children(level, 'pt').map(pt => ({level:levelIndex,index:pt.getAttribute('idx'),value:normalized(child(pt, 'v')?.textContent ?? ''),numeric:isNumeric})).sort((a,b) => Number(a.index)-Number(b.index)));
        if (!fields[name].length && Number(child(cache, 'ptCount')?.getAttribute('val') || 0) > 0) issues.push({series:index+1,field:name});
      } else if (child(field, 'v')) {
        fields[name] = [{level:0,index:'0',value:normalized(child(field, 'v').textContent),numeric:false}];
      } else if (descendants(field, 'f').length) {
        issues.push({series:index+1,field:name});
      }
    }
    return {type:ser.parentNode?.localName ?? '',fields};
  });
  if (!series.length) issues.push({reason:'no series found'});
  return {file,series,issues};
}

function chartSignature(chart) {
  return chart?.series.map(series => ({type:series.type,fields:Object.fromEntries(Object.entries(series.fields).map(([name,points]) => [name, points.map(point => ({level:point.level,index:point.index,value:point.numeric ? numeric(point.value) : point.value}))]))}));
}

function chartChanged(before, after) {
  if ([...before.issues,...after.issues].some(issue => !issue.field)) return false;
  const a = chartSignature(before), b = chartSignature(after);
  if (a.length !== b.length) return true;
  for (let i=0;i<a.length;i++) {
    if (a[i].type !== b[i].type) return true;
    for (const field of new Set([...Object.keys(a[i].fields),...Object.keys(b[i].fields)])) {
      if ([...before.issues,...after.issues].some(issue => issue.series === i+1 && issue.field === field)) continue;
      if (!same(a[i].fields[field],b[i].fields[field])) return true;
    }
  }
  return false;
}

async function readDeck(bytes) {
  const audit = await inspectPptxIndependently(bytes), parts = unzipSync(bytes);
  const imageHashes = new Map();
  const presentation = xml(parts, 'ppt/presentation.xml'), rels = relationships(parts, 'ppt/presentation.xml');
  const inspected = new Map(audit.slides.map(slide => [slide.file, slide]));
  const slideRefs = descendants(presentation, 'sldId');
  for (const id of slideRefs) {
    const rid = id.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || id.getAttribute('r:id');
    const file = rels.get(rid);
    if (!file || inspected.has(file) || !parts[file]) continue;
    // The independent inspector scans conventional names. A tiny in-memory
    // package lets it inspect a relationship target with any valid part name.
    const single = zipSync({'ppt/presentation.xml':parts['ppt/presentation.xml'],'ppt/slides/slide1.xml':parts[file]}, {level:0});
    const slide = (await inspectPptxIndependently(single)).slides[0];
    if (slide) inspected.set(file, {...slide,file});
  }
  const slides = slideRefs.map((id, index) => {
    const rid = id.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || id.getAttribute('r:id');
    const file = rels.get(rid), inspectedSlide = inspected.get(file);
    if (!file || !inspectedSlide) throw new Error(`Cannot inspect presentation slide relationship ${rid || index+1}: ${file || 'missing target'}`);
    const doc = xml(parts, file), tree = descendants(doc, 'spTree')[0], slideRels = relationships(parts, file);
    if (!tree) throw new Error(`Slide has no shape tree: ${file}`);
    let position = 0;
    const objects = inspectedSlide.objects.map(object => ({...object}));
    const unsupported = [];
    function visit(parent) {
      for (const node of [...parent.childNodes]) {
        if (!['sp','cxnSp','pic','grpSp','graphicFrame'].includes(node.localName)) {
          if (['AlternateContent','contentPart','oleObj'].includes(node.localName)) unsupported.push(node.localName);
          continue;
        }
        const object = objects[position++];
        if (!object) throw new Error(`Cannot align inspected objects in ${file}`);
        const body = child(node, 'txBody');
        if (body) {
          object.text = textBody(body);
          if (node.localName === 'sp' && object.text.length) object.kind = 'text';
        }
        if (object.kind === 'table') {
          const table = descendants(node, 'tbl')[0];
          object.cells = tableCells(table);
        }
        if (object.kind === 'chart') {
          const chart = descendants(node, 'chart')[0];
          const chartRid = chart.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || chart.getAttribute('r:id');
          const chartFile = slideRels.get(chartRid);
          if (!chartFile) object.chart = {file:null,series:[],issues:[{reason:`missing chart relationship ${chartRid}`}]};
          else object.chart = chartData(parts, chartFile);
        }
        if (object.kind === 'image') object.image = imageData(node,parts,slideRels,imageHashes);
        if (node.localName === 'sp') object.appearance = shapeAppearance(node);
        if (node.localName === 'graphicFrame' && !['table','chart'].includes(object.kind)) unsupported.push('graphicFrame');
        const props = child(node, node.localName === 'grpSp' ? 'grpSpPr' : 'spPr');
        const transform = node.localName === 'graphicFrame' ? child(node, 'xfrm') : props && descendants(props, 'xfrm')[0];
        if (transform) {
          const point = name => {const p = child(transform, name); return p ? {x:p.getAttribute('x'),y:p.getAttribute('y'),cx:p.getAttribute('cx'),cy:p.getAttribute('cy')} : null;};
          object.transform = {rot:transform.getAttribute('rot') || '0',flipH:transform.getAttribute('flipH') || '0',flipV:transform.getAttribute('flipV') || '0',childOffset:point('chOff'),childExtent:point('chExt')};
        }
        if (object.kind === 'group') visit(node);
      }
    }
    visit(tree);
    const groupMaps = new Map();
    for (const object of objects) {
      const map = object.parentId === null ? {x:0,y:0,sx:1,sy:1} : groupMaps.get(object.parentId);
      const box = object.boxEmu;
      object.slideBoxEmu = map && box ? {x:map.x+box.x*map.sx,y:map.y+box.y*map.sy,w:box.w*map.sx,h:box.h*map.sy} : null;
      if (object.kind !== 'group') continue;
      const t = object.transform, offset = t?.childOffset, extent = t?.childExtent;
      const ox = Number(offset?.x), oy = Number(offset?.y), ex = Number(extent?.cx), ey = Number(extent?.cy);
      if (!map || !box || !offset || !extent || !ex || !ey || Number(t.rot) !== 0 || ['1','true'].includes(t.flipH) || ['1','true'].includes(t.flipV)) {
        unsupported.push(`group transform: ${object.name || object.id}`);
        groupMaps.set(object.id, null);
      } else {
        const sx = map.sx*box.w/ex, sy = map.sy*box.h/ey;
        groupMaps.set(object.id, {x:map.x+box.x*map.sx-ox*sx,y:map.y+box.y*map.sy-oy*sy,sx,sy});
      }
    }
    const inherited = inheritedText(parts,file,doc);
    return {number:index+1,file,objects,unsupported,inheritedText:inherited.texts,inheritedTables:inherited.tables,inheritedIssues:inherited.issues};
  });
  return {widthEmu:audit.widthEmu,heightEmu:audit.heightEmu,slides};
}

const summary = deck => ({slideCount:deck.slides.length,widthEmu:deck.widthEmu,heightEmu:deck.heightEmu,slides:deck.slides.map(slide => ({number:slide.number,file:slide.file,objectCounts:counts(slide.objects)}))});
const visibleText = slide => [...slide.inheritedText,...slide.objects.filter(o => o.kind === 'text').map(o => ({name:o.name,id:o.id,text:o.text}))];
const visibleTables = slide => [...slide.inheritedTables,...slide.objects.filter(o => o.kind === 'table').map(o => ({name:o.name,id:o.id,cells:o.cells}))];
const slideSignature = slide => JSON.stringify({counts:counts(slide.objects),text:bag(visibleText(slide).map(o => o.text)),tables:bag(visibleTables(slide).map(o => o.cells)),charts:bag(slide.objects.filter(o => o.kind === 'chart').map(o => chartSignature(o.chart)))});
const objectSignature = o => JSON.stringify([o.kind, o.kind === 'text' ? o.text : o.kind === 'table' ? o.cells : o.kind === 'chart' ? chartSignature(o.chart) : o.kind === 'image' ? imageSignature(o.image) : null]);

function matchObjects(before, after) {
  const pairs = [], left = new Set(before), right = new Set(after);
  function unique(key) {
    const leftKeys = new Map(), rightKeys = new Map();
    for (const object of left) {const k = key(object); if (k !== null) {if (!leftKeys.has(k)) leftKeys.set(k, []); leftKeys.get(k).push(object);}}
    for (const object of right) {const k = key(object); if (k !== null) {if (!rightKeys.has(k)) rightKeys.set(k, []); rightKeys.get(k).push(object);}}
    for (const [k, candidates] of leftKeys) {
      if (candidates.length !== 1 || rightKeys.get(k)?.length !== 1) continue;
      const a = candidates[0], b = rightKeys.get(k)[0];
      pairs.push([a,b]); left.delete(a); right.delete(b);
    }
  }
  unique(o => o.name || null);
  unique(objectSignature);
  unique(o => o.kind);
  return {pairs,left:[...left],right:[...right]};
}

function compareSlides(source, result, add) {
  const slide = source.number, context = {sourceSlide:source.number,resultSlide:result.number};
  const finding = (severity, code, a, b, message) => add(severity,code,slide,{...context,value:a},{...context,value:b},message);
  const sourceCounts = counts(source.objects), resultCounts = counts(result.objects);
  if (!same(sourceCounts, resultCounts)) finding('warning','OBJECT_COUNTS_CHANGED',sourceCounts,resultCounts,'Object type counts differ.');
  for (const kind of ['table','chart']) {
    if ((sourceCounts[kind] || 0) > (resultCounts[kind] || 0)) finding('quality_failure','EDITABLE_OBJECT_LOSS',{kind,count:sourceCounts[kind]},{kind,count:resultCounts[kind] || 0},`Editable ${kind} objects were lost.`);
  }
  const sourceText = visibleText(source), resultText = visibleText(result);
  const textDiffers = !same(bag(sourceText.map(x => x.text)), bag(resultText.map(x => x.text)));
  const textSegmented = textDiffers && sourceText.map(x => x.text).join('') === resultText.map(x => x.text).join('');
  if (textDiffers) {
    finding(textSegmented ? 'warning' : 'quality_failure',textSegmented ? 'TEXT_SEGMENTATION_CHANGED' : 'TEXT_CONTENT_CHANGED',sourceText,resultText,textSegmented ? 'Text may have been split or merged; review the objects.' : 'Slide text differs.');
  }
  if (source.inheritedIssues.length || result.inheritedIssues.length) finding('warning','INHERITED_TEXT_UNAVAILABLE',source.inheritedIssues,result.inheritedIssues,'Some inherited text or visibility could not be determined.');
  const sourceTables = visibleTables(source), resultTables = visibleTables(result);
  if (!same(bag(sourceTables.map(t => t.cells)), bag(resultTables.map(t => t.cells)))) finding('quality_failure','TABLE_CELLS_CHANGED',sourceTables,resultTables,'Table cell values differ.');
  // An equal slide-wide multiset must not hide values exchanged between
  // unambiguously named template objects. Never guess among duplicates.
  function compareInheritedObjects(before, after, field, code) {
    const grouped = (items,key) => {
      const groups = new Map();
      for (const item of items) {
        const value = key(item);
        if (value === null) continue;
        if (!groups.has(value)) groups.set(value,[]);
        groups.get(value).push(item);
      }
      return groups;
    };
    const namesA = grouped(before,item => item.name || null), namesB = grouped(after,item => item.name || null);
    for (const [name, left] of namesA) {
      const right = namesB.get(name);
      if (left.length !== 1 || right?.length !== 1 || !(left[0].layer || right[0].layer)) continue;
      if (!same(left[0][field],right[0][field]) && !(field === 'text' && textSegmented)) finding('quality_failure',code,left[0],right[0],`Matched inherited object ${field} differs.`);
    }
    for (const [side,items,names] of [['source',before,namesA],['result',after,namesB]]) {
      const repeatedNames = [...names.entries()].filter(([,group]) => group.length > 1 && group.some(item => item.layer)).map(([name]) => name);
      const values = grouped(items,item => JSON.stringify(item[field]));
      const repeatedValues = [...values.values()].filter(group => group.length > 1 && group.some(item => item.layer)).map(group => group.map(item => ({name:item.name,layer:item.layer || 'slide'})));
      if (repeatedNames.length || repeatedValues.length) finding('warning','AMBIGUOUS_INHERITED_OBJECT',side === 'source' ? {repeatedNames,repeatedValues} : null,side === 'result' ? {repeatedNames,repeatedValues} : null,'Repeated inherited names or values cannot be matched unambiguously.');
    }
  }
  compareInheritedObjects(sourceText,resultText,'text','TEXT_CONTENT_CHANGED');
  compareInheritedObjects(sourceTables,resultTables,'cells','TABLE_CELLS_CHANGED');
  const charts = s => s.objects.filter(o => o.kind === 'chart').map(o => ({name:o.name,id:o.id,file:o.chart.file,series:o.chart.series,issues:o.chart.issues}));
  const sourceCharts = charts(source), resultCharts = charts(result);
  if (![...sourceCharts,...resultCharts].some(chart => chart.issues.length) && !same(bag(source.objects.filter(o => o.kind === 'chart').map(o => chartSignature(o.chart))), bag(result.objects.filter(o => o.kind === 'chart').map(o => chartSignature(o.chart))))) finding('quality_failure','CHART_VALUES_CHANGED',sourceCharts,resultCharts,'Chart series or cached values differ.');
  if ([...sourceCharts,...resultCharts].some(chart => chart.issues.length)) finding('warning','CHART_DATA_UNAVAILABLE',sourceCharts,resultCharts,'Some chart series values are not available in the chart XML cache.');
  if (source.unsupported.length || result.unsupported.length) finding('warning','UNSUPPORTED_OBJECT',source.unsupported,result.unsupported,'An object cannot be fully inspected.');
  if (result.objects.length === 1 && result.objects[0].kind === 'image' && source.objects.some(o => o.kind !== 'image' && o.kind !== 'group')) finding('quality_failure','IMAGE_ONLY_SLIDE',source.objects.map(evidence),result.objects.map(evidence),'Editable slide content became a single picture.');

  for (const [side, objects] of [['source',source.objects],['result',result.objects]]) {
    const names = new Map();
    for (const object of objects) if (object.name) {if (!names.has(object.name)) names.set(object.name, []); names.get(object.name).push(evidence(object));}
    for (const [name, list] of names) if (list.length > 1) finding('warning','AMBIGUOUS_OBJECT_NAME',side === 'source' ? list : null,side === 'result' ? list : null,`Object name ${name} occurs more than once.`);
  }
  const {pairs,left,right} = matchObjects(source.objects, result.objects);
  const merged = new Set();
  for (const background of left) {
    if (background.kind !== 'shape' || !background.name?.endsWith('::background') || !background.appearance) continue;
    const name = background.name.slice(0,-'::background'.length);
    const candidates = pairs.filter(([a,b]) => a.name === name && b.name === name && a.kind === 'text' && b.kind === 'text');
    if (candidates.length !== 1 || source.objects.filter(o => o.name === background.name).length !== 1 || source.objects.filter(o => o.name === name).length !== 1 || result.objects.filter(o => o.name === name).length !== 1) continue;
    const [textBefore,textAfter] = candidates[0], a = background.appearance, b = textAfter.appearance, t = textBefore.appearance;
    if (!b || !t || background.parentId !== textBefore.parentId || background.order+1 !== textBefore.order || background.shape !== textAfter.shape || textBefore.text !== textAfter.text || !same(textBefore.boxEmu,textAfter.boxEmu) || !same(textBefore.transform,textAfter.transform) || !same(background.transform,textAfter.transform)) continue;
    if ((textBefore.parentId === null ? null : pairs.find(([object]) => object.id === textBefore.parentId)?.[1].id) !== textAfter.parentId) continue;
    if (!a.fill || !same(a.fill,b.fill) || t.fill?.name !== 'http://schemas.openxmlformats.org/drawingml/2006/main:noFill' || !t.emptyLine || !t.textBodyHash || t.textBodyHash !== b.textBodyHash) continue;
    const withoutWidth = line => line && {...line,attributes:line.attributes.filter(([name]) => name !== ':w')};
    const sameLine = same(a.line,b.line) || (a.transparentLine && b.transparentLine && same(withoutWidth(a.line),withoutWidth(b.line)));
    if (!sameLine || !background.boxEmu || !textAfter.boxEmu) continue;
    const x = textAfter.boxEmu.x-background.boxEmu.x, y = textAfter.boxEmu.y-background.boxEmu.y;
    const w = textAfter.boxEmu.w-background.boxEmu.w, h = textAfter.boxEmu.h-background.boxEmu.h;
    if (Math.abs(2*x+w)>2 || Math.abs(2*y+h)>2 || Math.abs(w-h)>2 || (Math.abs(w)>2 && (!Number.isFinite(a.lineWidth) || Math.abs(w-a.lineWidth)>2))) continue;
    merged.add(background);
    finding('warning','EDITABLE_OBJECT_MERGED',{background:evidence(background),text:evidence(textBefore),appearance:a},{text:evidence(textAfter),appearance:b},'A background and text appear combined in one native shape; independent positioning and appearance require review.');
  }
  for (const object of left) if (!merged.has(object)) finding('warning','UNMATCHED_SOURCE_OBJECT',evidence(object),null,'Source object could not be matched unambiguously.');
  for (const object of right) finding('warning','UNMATCHED_RESULT_OBJECT',null,evidence(object),'Result object could not be matched unambiguously.');
  const missingEditable = left.filter(o => !merged.has(o) && o.kind !== 'image' && o.kind !== 'group' && !(textSegmented && o.kind === 'text'));
  const possibleEditable = right.filter(o => o.kind !== 'image' && o.kind !== 'group');
  if (missingEditable.length > possibleEditable.length) finding('quality_failure','EDITABLE_OBJECT_LOSS',missingEditable.map(evidence),possibleEditable.map(evidence),'There are fewer unmatched editable result objects than unmatched editable source objects.');
  const matches = new Map(pairs.map(([a,b]) => [a.id,b.id]));
  for (const [a,b] of pairs) {
    if (!textSegmented && a.kind === 'text' && b.kind === 'text' && a.text !== b.text) finding('quality_failure','TEXT_CONTENT_CHANGED',{...evidence(a),text:a.text},{...evidence(b),text:b.text},'Matched object text differs.');
    if (a.kind === 'table' && b.kind === 'table' && !same(a.cells,b.cells)) finding('quality_failure','TABLE_CELLS_CHANGED',{...evidence(a),cells:a.cells},{...evidence(b),cells:b.cells},'Matched table cells differ.');
    if (a.kind === 'chart' && b.kind === 'chart' && chartChanged(a.chart,b.chart)) finding('quality_failure','CHART_VALUES_CHANGED',{...evidence(a),chart:a.chart},{...evidence(b),chart:b.chart},'Matched chart series or cached values differ.');
    if (a.kind === 'image' && b.kind === 'image') {
      const before = {...evidence(a),image:a.image}, after = {...evidence(b),image:b.image};
      if (!a.image.references.length || !b.image.references.length || [...a.image.references,...b.image.references].some(reference => !reference.sha256)) finding('warning','IMAGE_DATA_UNAVAILABLE',before,after,'At least one picture relationship or image part could not be inspected.');
      else if (!same(imageSignature(a.image),imageSignature(b.image))) finding('warning','IMAGE_DATA_CHANGED',before,after,'Image bytes differ; visual review is needed to distinguish replacement from re-encoding.');
      if (!same(a.image.crop,b.image.crop)) finding('warning','IMAGE_CROP_CHANGED',before,after,'Picture crop values differ.');
      if (!same(a.image.rendering,b.image.rendering)) finding('warning','IMAGE_RENDERING_CHANGED',before,after,'Picture rendering or effects differ.');
    }
    if (a.shape !== b.shape) finding('warning','OBJECT_SHAPE_CHANGED',evidence(a),evidence(b),'Matched object preset shapes differ.');
    if (a.kind !== b.kind && a.kind !== 'image' && b.kind === 'image') finding('quality_failure','EDITABLE_REPLACED_BY_IMAGE',evidence(a),evidence(b),'An editable object was replaced by an image.');
    if (a.kind !== b.kind) finding('warning','OBJECT_KIND_CHANGED',evidence(a),evidence(b),'Matched object types differ.');
    if (!same(a.boxEmu,b.boxEmu) || !same(a.slideBoxEmu,b.slideBoxEmu) || !same(a.transform,b.transform)) finding('warning','OBJECT_GEOMETRY_CHANGED',{...evidence(a),transform:a.transform ?? null},{...evidence(b),transform:b.transform ?? null},'Object position, size, or transform differs.');
    else if (!a.boxEmu) finding('warning','OBJECT_GEOMETRY_UNAVAILABLE',evidence(a),evidence(b),'Object geometry is unavailable for comparison.');
    if ((a.parentId === null ? null : matches.get(a.parentId)) !== b.parentId) finding('warning','OBJECT_GROUP_CHANGED',evidence(a),evidence(b),'The object group or its membership differs or cannot be matched.');
  }
  const siblings = new Map();
  for (const pair of pairs) {
    const key = JSON.stringify([pair[0].parentId,pair[1].parentId]);
    if (!siblings.has(key)) siblings.set(key, []);
    siblings.get(key).push(pair);
  }
  for (const group of siblings.values()) {
    const before = [...group].sort((a,b) => a[0].order-b[0].order);
    const after = [...group].sort((a,b) => a[1].order-b[1].order);
    if (before.some((pair,index) => pair !== after[index])) finding('warning','OBJECT_Z_ORDER_CHANGED',before.map(([a]) => evidence(a)),after.map(([,b]) => evidence(b)),'Matched sibling objects changed stacking order.');
  }
}

export async function comparePptx(sourcePath, resultPath) {
  try {
    const [sourceBytes,resultBytes] = await Promise.all([readFile(sourcePath),readFile(resultPath)]);
    const [source,result] = await Promise.all([readDeck(sourceBytes),readDeck(resultBytes)]);
    const findings = [];
    const add = (severity,code,slide,before,after,message) => findings.push({severity,code,slide,source:before,result:after,message});
    if (source.slides.length !== result.slides.length) add('quality_failure','SLIDE_COUNT_CHANGED',null,source.slides.length,result.slides.length,'Slide counts differ.');
    if (source.widthEmu !== result.widthEmu || source.heightEmu !== result.heightEmu) add('warning','SLIDE_SIZE_CHANGED',null,{widthEmu:source.widthEmu,heightEmu:source.heightEmu},{widthEmu:result.widthEmu,heightEmu:result.heightEmu},'Presentation dimensions differ.');
    const sourceKeys = source.slides.map(slideSignature), resultKeys = result.slides.map(slideSignature);
    const remainingSource = new Set(source.slides.map((_,i) => i)), remainingResult = new Set(result.slides.map((_,i) => i));
    const matched = [];
    for (let i=0;i<sourceKeys.length;i++) {
      const key = sourceKeys[i], j = resultKeys.indexOf(key);
      if (j < 0 || sourceKeys.indexOf(key) !== sourceKeys.lastIndexOf(key) || j !== resultKeys.lastIndexOf(key)) continue;
      matched.push([i,j]); remainingSource.delete(i); remainingResult.delete(j);
    }
    if (matched.some(([a,b],i) => matched.slice(i+1).some(([c,d]) => (a-c)*(b-d)<0))) {
      add('quality_failure','SLIDE_ORDER_CHANGED',null,matched.map(([i]) => ({number:source.slides[i].number,file:source.slides[i].file})),matched.map(([,j]) => ({number:result.slides[j].number,file:result.slides[j].file})),'Slide content appears in a different order.');
    }
    if (remainingSource.size > 1 && remainingResult.size > 1) {
      add('warning','SLIDE_ORDER_AMBIGUOUS',null,[...remainingSource].map(i => source.slides[i].number),[...remainingResult].map(i => result.slides[i].number),'Remaining slides cannot be matched unambiguously; they are compared in presentation order.');
    }
    const left = [...remainingSource], right = [...remainingResult];
    while (left.length && right.length) matched.push([left.shift(),right.shift()]);
    for (const [i,j] of matched.sort((a,b) => a[0]-b[0])) compareSlides(source.slides[i],result.slides[j],add);
    for (const i of left) add('quality_failure','SLIDE_MISSING',i+1,{number:source.slides[i].number,file:source.slides[i].file},null,'Source slide has no result slide.');
    for (const i of right) add('warning','SLIDE_ADDED',i+1,null,{number:result.slides[i].number,file:result.slides[i].file},'Result has an extra slide.');
    const status = findings.some(f => f.severity === 'quality_failure') ? 'quality_failure' : findings.length ? 'warning' : 'success';
    return {status,source:summary(source),result:summary(result),findings};
  } catch (error) {
    return {status:'not_run',source:null,result:null,findings:[{severity:'warning',code:'COMPARISON_NOT_RUN',slide:null,source:sourcePath,result:resultPath,message:error.message}]};
  }
}
