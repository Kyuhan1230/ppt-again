import test from 'node:test';
import assert from 'node:assert/strict';
import {randomUUID} from 'node:crypto';
import {createHtmlServer} from '../src/html-to-pptx/server.mjs';

async function session(base){
  const response=await fetch(base+'/api/session');
  const cookie=response.headers.get('set-cookie').split(';')[0],{csrfToken}=await response.json();
  const ownerId=cookie.split('=')[1].split('.')[0];
  const request=(route,{method='GET',body,csrf=true}={})=>fetch(base+route,{
    method,headers:{cookie,'content-type':'application/json',...(csrf?{'x-csrf-token':csrfToken}:{})},
    body:body===undefined?undefined:JSON.stringify(body)
  });
  return {ownerId,request};
}

test('a delayed cancellation cannot stop a newer chart operation',{timeout:20000},async()=>{
  let startedFirst,startedSecond,calls=0;
  const firstStarted=new Promise(resolve=>{startedFirst=resolve;});
  const secondStarted=new Promise(resolve=>{startedSecond=resolve;});
  const aborted=[];
  const chartActionRunner=async({signal})=>{
    const number=++calls;(number===1?startedFirst:startedSecond)();
    await new Promise((resolve,reject)=>{
      const abort=()=>{aborted.push(number);reject(Object.assign(new Error('cancelled'),{code:'JOB_CANCELLED'}));};
      if(signal.aborted)abort();else signal.addEventListener('abort',abort,{once:true});
    });
  };
  const app=await createHtmlServer({port:0,chartActionRunner,errorLogger:async()=>{},conversionLogger:async()=>{}});
  let first,second;
  try{
    const owner=await session(app.url),other=await session(app.url);
    const id=app.jobs.create(owner.ownerId,{
      sourceType:'html',targetType:'pptx',fileName:'synthetic.html',sourceAssets:[],chartEdited:true,
      sourceInput:{html:'<html>applied</html>',assets:[],slideSelector:null,allowTableOverlay:true},
      input:{profile:'test',source:{html:'<html>applied</html>',sha256:'test'},assets:[]},
      measured:{model:{assets:[],slides:[{id:'slide-1',widthCssPx:960,heightCssPx:540,nodes:[{
        id:'chart',kind:'image',boxCssPx:{x:0,y:0,w:100,h:100},content:{preservedNative:{kind:'chart'}}
      }]}]},previews:[],diagnostics:[]},exportResult:null
    });
    const cancel=`/api/jobs/${id}/cancel`,firstId=randomUUID(),secondId=randomUUID();
    const body=operationId=>({jobId:id,chartIndex:0,operationId,expectedFingerprint:'a'.repeat(64),edits:[]});
    first=owner.request('/api/chart-edit',{method:'POST',body:body(firstId)});await firstStarted;
    const foreign=await other.request(cancel,{method:'POST',body:{operationId:firstId}});assert.equal(foreign.status,404);
    const noCsrf=await owner.request(cancel,{method:'POST',body:{operationId:firstId},csrf:false});assert.equal(noCsrf.status,403);
    const stopFirst=await owner.request(cancel,{method:'POST',body:{operationId:firstId}});assert.equal(stopFirst.status,200);
    await first;assert.deepEqual(aborted,[1]);
    second=owner.request('/api/chart-edit',{method:'POST',body:body(secondId)});await secondStarted;
    const stale=await owner.request(cancel,{method:'POST',body:{operationId:firstId}});
    assert.equal(stale.status,409);assert.deepEqual(aborted,[1]);
    const stopSecond=await owner.request(cancel,{method:'POST',body:{operationId:secondId}});
    assert.equal(stopSecond.status,200);await second;assert.deepEqual(aborted,[1,2]);
    const retained=await owner.request(`/api/jobs/${id}/edited-html`);assert.equal(retained.status,200);
  }finally{
    await app.close();await first?.catch(()=>{});await second?.catch(()=>{});
  }
});
