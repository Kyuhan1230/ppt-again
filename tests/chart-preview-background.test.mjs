import test from 'node:test';
import assert from 'node:assert/strict';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';

test('chart previews use the visible solid background or reject an ambiguous one without losing edits',async t=>{
  const calls=[],errors=[];
  const chartActionRunner=async({input})=>{calls.push(input.geometry.backgroundColor);return {html:'unused',changedCells:0,changedPoints:0};};
  const app=await createHtmlServer({port:0,chartActionRunner,errorLogger:async event=>{errors.push(event);return true;},conversionLogger:async()=>true});
  t.after(()=>app.close());
  const session=await fetch(app.url+'/api/session'),cookie=session.headers.get('set-cookie').split(';')[0],{csrfToken}=await session.json();
  const ownerId=cookie.split('=')[1].split('.')[0],headers={cookie,'x-csrf-token':csrfToken,'content-type':'application/json'};
  const fit=(background)=>({boxCssPx:{x:0,y:90,w:960,h:540},background});
  const cases=[
    {name:'plain translucent background',background:{color:'rgba(10, 20, 30, 0.5)',image:'none'},box:{x:96,y:96,w:400,h:300},color:'rgba(10, 20, 30, 0.5)'},
    {name:'original content over colored margins',background:{color:'#123456'},fitBackground:fit({color:'#FFFFFF',image:'none'}),box:{x:96,y:186,w:400,h:300},color:'#FFFFFF'},
    {name:'translucent content over opaque margins',background:{color:'#0000FF'},fitBackground:fit({color:'rgba(255, 0, 0, 0.5)',image:'none'}),box:{x:96,y:186,w:400,h:300},color:'rgba(128, 0, 128, 1)'},
    {name:'two translucent layers',background:{color:'rgba(0, 0, 200, 0.5)'},fitBackground:fit({color:'rgba(200, 0, 0, 0.5)',image:'none'}),box:{x:96,y:186,w:400,h:300},color:'rgba(133, 0, 67, 0.75)'},
    {name:'transparent content over translucent margins',background:{color:'rgba(10, 20, 30, 0.5)'},fitBackground:fit({color:'transparent',image:'none'}),box:{x:96,y:186,w:400,h:300},color:'rgba(10, 20, 30, 0.5)'},
    {name:'outside content region',background:{color:'#123456'},fitBackground:fit({color:'#FFFFFF'}),box:{x:96,y:10,w:100,h:50},color:'#123456'},
    {name:'straddling content and margin',background:{color:'#123456'},fitBackground:fit({color:'#FFFFFF'}),box:{x:96,y:60,w:100,h:50},error:true},
    {name:'image content background',background:{color:'#123456'},fitBackground:fit({color:'#FFFFFF',image:'linear-gradient(red,blue)',assetId:'image'}),box:{x:96,y:186,w:400,h:300},error:true},
    {name:'image slide background',background:{color:'#FFFFFF',image:'url(data:image/png;base64,AA==)',assetId:'image'},box:{x:96,y:96,w:400,h:300},error:true},
    {name:'missing fitted background',background:{color:'#123456'},fitBackground:{boxCssPx:{x:0,y:90,w:960,h:540}},box:{x:96,y:186,w:400,h:300},error:true},
  ];
  for(const item of cases){
    const before='<html>applied</html>',slide={id:'slide-1',widthCssPx:960,heightCssPx:720,background:item.background,...(item.fitBackground?{fitBackground:item.fitBackground}:{}),nodes:[{id:'chart',kind:'image',boxCssPx:item.box,content:{preservedNative:{kind:'chart'}}}]};
    const id=app.jobs.create(ownerId,{sourceType:'html',targetType:'pptx',fileName:'synthetic.html',chartEdited:true,sourceInput:{html:before,assets:[]},input:{profile:'test',source:{html:before,sha256:'test'},assets:[]},measured:{model:{assets:[],slides:[slide]},previews:[],diagnostics:[]},exportResult:null});
    const count=calls.length,response=await fetch(app.url+'/api/chart-edit',{method:'POST',headers,body:JSON.stringify({jobId:id,chartIndex:0,expectedFingerprint:'a'.repeat(64),edits:[]})}),body=await response.json();
    if(item.error){
      assert.equal(response.status,409,item.name+JSON.stringify(body));
      assert.equal(body.code,'CHART_PREVIEW_BACKGROUND_UNSUPPORTED',item.name);
      assert.equal(errors.at(-1)?.error.code,'CHART_PREVIEW_BACKGROUND_UNSUPPORTED',item.name);
      assert.equal(calls.length,count,item.name);
      const retained=await fetch(`${app.url}/api/jobs/${id}/edited-html`,{headers:{cookie}});assert.equal(retained.status,200,item.name);assert.equal(await retained.text(),before,item.name);
    }else{
      assert.equal(response.status,200,item.name+JSON.stringify(body));
      assert.equal(calls.at(-1),item.color,item.name);
    }
  }
});
