import test from 'node:test';
import assert from 'node:assert/strict';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';
import {createTestSession} from './http-session.mjs';
import {unzipSync,strFromU8} from 'fflate';
import {DOMParser} from '@xmldom/xmldom';
import {posix} from 'node:path';
import {inflateSync} from 'node:zlib';

test('download only supported slides while retaining failed slide diagnostics',async()=>{
 const server=await createHtmlServer({port:0});try{const request=await createTestSession(server.url);const post=(route,body)=>request(route,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
 const html='<section data-slide style="width:800px;height:600px;font:20px Arial"><p>First slide</p></section><section data-slide style="width:800px;height:600px;font:20px Arial"><p style="filter:blur(2px)">Unsupported slide</p></section><section data-slide style="width:800px;height:600px;font:20px Arial"><p>Last slide</p></section>';
 const response=await post('/api/analyze',{html,fileName:'sample.html'}),job=await response.json();assert.equal(response.status,422);assert.equal(job.exportAvailable,false);assert.equal(job.partialExportAvailable,true);assert.equal(job.partialSlideCount,2);assert.deepEqual(job.excludedSlideNumbers,[2]);
 assert.equal((await post('/api/export',{jobId:job.id})).status,422);
 const exported=await post('/api/export',{jobId:job.id,partial:true}),result=await exported.json();assert.equal(exported.status,200,JSON.stringify(result));assert.equal(result.exportStatus,'generated');assert.equal(result.slideCount,3);assert.equal(result.downloadSlideCount,2);assert.match(result.downloadFileName,/partial/);assert.ok(result.diagnostics.some(d=>d.severity==='error'&&d.slideNumber===2));
 const file=await request(result.downloadUrl);const zip=unzipSync(new Uint8Array(await file.arrayBuffer()));const xml=Object.keys(zip).filter(x=>/^ppt\/slides\/slide\d+\.xml$/.test(x)).map(x=>strFromU8(zip[x])).join('');assert.match(xml,/First slide/);assert.match(xml,/Last slide/);assert.doesNotMatch(xml,/Unsupported slide/);
 }finally{await server.close();}
});

test('global analysis errors cannot be bypassed with a partial download',async()=>{
 const server=await createHtmlServer({port:0});try{const request=await createTestSession(server.url);const post=(route,body)=>request(route,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
 const response=await post('/api/analyze',{html:'<p>No slide root</p>',fileName:'sample.html'}),job=await response.json();assert.equal(response.status,422);assert.equal(job.partialExportAvailable,false);assert.equal((await post('/api/export',{jobId:job.id,partial:true})).status,422);
 }finally{await server.close();}
});

test('partial download captures gradients on valid slides around an invalid slide',async()=>{
 const server=await createHtmlServer({port:0});try{const request=await createTestSession(server.url);const post=(route,body)=>request(route,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
 const html=`<style>section{width:800px;height:600px;position:relative;font:20px Arial}p{position:absolute;left:20px;top:20px;margin:0}.decor{position:absolute;left:80px;top:100px;width:200px;height:100px;background:linear-gradient(to right,#ff0000,#ffff00)}</style>
 <section data-slide style="background:linear-gradient(to right,#101010,#303030)"><p>First valid</p><div class="decor"></div></section>
 <section data-slide><p style="filter:blur(2px)">Invalid</p></section>
 <section data-slide style="background:linear-gradient(to right,#004080,#0080c0)"><p>Last valid</p><div class="decor"></div></section>`;
 const response=await post('/api/analyze',{html,fileName:'gradients.html'}),job=await response.json();assert.equal(response.status,422);assert.equal(job.partialExportAvailable,true);assert.deepEqual(job.excludedSlideNumbers,[2]);
 const exported=await post('/api/export',{jobId:job.id,partial:true}),result=await exported.json();assert.equal(exported.status,200,JSON.stringify(result));assert.equal(result.downloadSlideCount,2);
 const file=await request(result.downloadUrl),zip=unzipSync(new Uint8Array(await file.arrayBuffer()));
 const slides=Object.keys(zip).filter(x=>/^ppt\/slides\/slide\d+\.xml$/.test(x)).sort().map(x=>strFromU8(zip[x]));assert.equal(slides.length,2);
 assert.match(slides[0],/First valid/);assert.match(slides[1],/Last valid/);for(const slide of slides)assert.ok((slide.match(/<a:blip\b/g)??[]).length>=2,'both slide and shape gradients are present');
 assert.ok(Object.keys(zip).filter(x=>/^ppt\/media\//.test(x)).length>=2,'captured gradient assets are embedded');
 const imageAssets=(xml,index)=>{
  const parser=new DOMParser(),doc=parser.parseFromString(xml,'application/xml'),rels=parser.parseFromString(strFromU8(zip[`ppt/slides/_rels/slide${index+1}.xml.rels`]),'application/xml');
  const targets=new Map([...rels.getElementsByTagNameNS('*','Relationship')].map(rel=>[rel.getAttribute('Id'),rel.getAttribute('Target')]));
  return [...doc.getElementsByTagNameNS('*','blip')].map(blip=>{
   const target=targets.get(blip.getAttribute('r:embed'));assert.ok(target,'gradient image relationship is present');
   const bytes=zip[posix.normalize(posix.join('ppt/slides',target))];assert.ok(bytes,'gradient image is embedded');
   const png=Buffer.from(bytes);return {bytes:png,width:png.readUInt32BE(16),height:png.readUInt32BE(20)};
  });
 };
 const captured=slides.map(imageAssets),backgrounds=captured.map(images=>images.find(image=>image.width===800&&image.height===600)),shapes=captured.map(images=>images.find(image=>image.width===200&&image.height===100));
 assert.ok(backgrounds.every(Boolean),'both slide-sized gradients are embedded');
 assert.ok(shapes.every(Boolean),'both shape-sized gradients are embedded');
 assert.ok(!backgrounds[0].bytes.equals(backgrounds[1].bytes),'the two slides keep their different background gradients');
 assert.ok(shapes[0].bytes.equals(shapes[1].bytes),'the repeated shape gradient is attached to both slides');
 const firstPixel=png=>{
  assert.equal(png[24],8);assert.ok([2,6].includes(png[25]));assert.equal(png[28],0);
  const chunks=[];for(let offset=8;offset<png.length;){const size=png.readUInt32BE(offset),type=png.toString('ascii',offset+4,offset+8);if(type==='IDAT')chunks.push(png.subarray(offset+8,offset+8+size));offset+=size+12;}
  const row=inflateSync(Buffer.concat(chunks));assert.ok(row[0]<=4);return [...row.subarray(1,4)];
 };
 for(const [image,expected] of [[backgrounds[0],[16,16,16]],[backgrounds[1],[0,64,128]],[shapes[0],[255,0,0]]]){
  const actual=firstPixel(image.bytes);assert.ok(actual.every((channel,i)=>Math.abs(channel-expected[i])<=2),`unexpected gradient start: ${actual}`);
 }
 }finally{await server.close();}
});

test('a slide with invalid object identifiers cannot be bypassed by partial download',async()=>{
 const server=await createHtmlServer({port:0});try{const request=await createTestSession(server.url);const post=(route,body)=>request(route,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
 const html='<section data-slide style="width:800px;height:600px;font:20px Arial"><p>Valid</p></section><section data-slide style="width:800px;height:600px;font:20px Arial"><p id="duplicate">One</p><p id="duplicate">Two</p></section>';
 const response=await post('/api/analyze',{html,fileName:'invalid-ids.html'}),job=await response.json();assert.equal(response.status,422);assert.ok(job.diagnostics.some(d=>d.code==='INPUT_INVALID'));assert.equal(job.partialExportAvailable,false);
 assert.equal((await post('/api/export',{jobId:job.id,partial:true})).status,422);
 }finally{await server.close();}
});

test('duplicate slide identifiers cannot be hidden by excluding both slides',async()=>{
 const server=await createHtmlServer({port:0});try{const request=await createTestSession(server.url);const post=(route,body)=>request(route,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
 const html='<section data-slide id="same" style="width:800px;height:600px;font:20px Arial"><p>First</p></section><section data-slide id="same" style="width:800px;height:600px;font:20px Arial"><p style="filter:blur(2px)">Blocked</p></section><section data-slide id="last" style="width:800px;height:600px;font:20px Arial"><p>Last</p></section>';
 const response=await post('/api/analyze',{html,fileName:'duplicate-slides.html'}),job=await response.json();assert.equal(response.status,422);assert.equal(job.partialExportAvailable,false);
 assert.equal((await post('/api/export',{jobId:job.id,partial:true})).status,422);
 }finally{await server.close();}
});
