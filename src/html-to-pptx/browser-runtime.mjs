import {findSlideDeck} from './html-slide-deck.mjs';
import {chromium} from 'playwright-core';
import os from 'node:os';
import {renderInput} from './render-input.mjs';
import {sha256} from './assets.mjs';

export function renderNavigationTimeout(byteLength,explicit){
  if(explicit!==undefined)return explicit;
  return Math.min(30000,5000+Math.max(0,Math.ceil(byteLength/(1024*1024))-1)*1500);
}

export async function createBrowserRuntime(configuration={}) {
  const {channel='msedge',executablePath,capture=true,timeoutMs=5000,checkLimits=false,onBrowserProcess}=configuration;
  const navigationTimeout=Object.hasOwn(configuration,'timeoutMs')?timeoutMs:undefined;
  const options={headless:true,...(executablePath?{executablePath}:{channel})};
  const owned=onBrowserProcess?await chromium.launchServer({...options,host:'127.0.0.1'}):null;
  if(owned)onBrowserProcess(owned.process().pid);
  let browser;
  try{browser=owned?await chromium.connect(owned.wsEndpoint()):await chromium.launch(options);}catch(error){await owned?.close();throw error;}
  let closing,limitExceeded=false;
  const environment={node:process.version,os:{platform:os.platform(),release:os.release()},browser:browser.version(),channel:executablePath?'explicit executable':channel,dpr:1,sourceScriptsExecuted:false,networkPolicy:'document and verified supplied fonts only; external requests blocked'};
  return {capture,timeoutMs,environment,get limitExceeded(){return limitExceeded;},
    async render(input,{viewport={width:1280,height:960}}={}){
      if(!viewport||!Number.isSafeInteger(viewport.width)||!Number.isSafeInteger(viewport.height)||viewport.width<1||viewport.height<1||viewport.width>8192||viewport.height>8192)throw Object.assign(new Error('INPUT_INVALID'),{code:'INPUT_INVALID'});
      const fontUrls=new Map();
      for(const ref of input.assetRefs.filter(r=>r.usage==='font')){
        const asset=input.assets.find(a=>a.id===ref.assetId);
        if(!asset||!['font/woff','font/woff2','font/ttf','font/otf'].includes(asset.mime)||asset.id!==`asset-${asset.sha256}`||sha256(asset.bytes)!==asset.sha256)throw new Error('글꼴 자산의 형식 또는 무결성을 확인할 수 없습니다.');
        fontUrls.set(`https://html-input.invalid/fonts/${asset.id}`,asset);
      }
      const rendered=renderInput(input,{fontAssetUrl:asset=>fontUrls.has(`https://html-input.invalid/fonts/${asset.id}`)?`https://html-input.invalid/fonts/${asset.id}`:null});
      const context=await browser.newContext({viewport,deviceScaleFactor:1,javaScriptEnabled:false,serviceWorkers:'block'});
      const page=await context.newPage();
      const blocked=[];
      await context.route('**/*',route=>{
        if(route.request().url()==='https://html-input.invalid/document'&&route.request().isNavigationRequest()&&route.request().frame()===page.mainFrame()) return route.fulfill({status:200,contentType:'text/html; charset=utf-8',headers:{'Content-Security-Policy':"default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src 'self' data:; script-src 'none'; connect-src 'none'; frame-src 'none'; object-src 'none'; base-uri 'none'"},body:rendered.html});
        const asset=fontUrls.get(route.request().url());
        if(asset&&route.request().method()==='GET'&&route.request().resourceType()==='font')return route.fulfill({status:200,contentType:asset.mime,headers:{'cache-control':'no-store','x-content-type-options':'nosniff'},body:Buffer.from(asset.bytes)});
        blocked.push(route.request().url());return route.abort();
      });
      try{
        try{
          await page.goto('https://html-input.invalid/document',{waitUntil:'load',timeout:renderNavigationTimeout(Buffer.byteLength(rendered.html),navigationTimeout)});
        }catch(error){
          const timedOut=error?.name==='TimeoutError',code=timedOut?'BROWSER_LOAD_TIMEOUT':'BROWSER_NAVIGATION_FAILED';
          throw Object.assign(new Error(timedOut?'브라우저에서 장표를 불러오는 시간이 초과됐습니다.':'브라우저에서 장표를 열지 못했습니다.',{cause:error}),{code,reasonKey:code});
        }
        let usedPrintLayout=false;
        // A deck can provide an explicit, script-free print layout for its
        // normally navigated slides. Use it only when it exposes every marked
        // slide; otherwise preserve the ordinary screen rendering and errors.
        if(input.profile==='static-slides-v1'&&rendered.sourceHadScripts&&!input.source.slideSelector&&!await findSlideDeck(page)&&!await page.evaluate(()=>{const roots=[...document.querySelectorAll('[data-slide]')];return roots.length>1&&roots.every(root=>root.parentElement===roots[0].parentElement&&getComputedStyle(root).position==='absolute');})){
          const states=requireComplete=>{
            const roots=[...document.querySelectorAll('[data-slide]')];
            if(roots.length>200)return [];
            return roots.map(root=>{
              const style=getComputedStyle(root),rect=root.getBoundingClientRect();
              let visible=style.visibility==='visible'&&style.display!=='none'&&root.getClientRects().length>0&&rect.width>0&&rect.height>0;
              for(let el=root;visible&&el;el=el.parentElement){
                const st=getComputedStyle(el);
                if(Number(st.opacity)===0||st.display==='none'||st.visibility!=='visible'){visible=false;break;}
                if(el!==root){
                  if(st.clipPath!=='none'){visible=false;break;}
                  const box=el.getBoundingClientRect(),clipped=axis=>['hidden','clip','scroll','auto'].includes(st[axis]);
                  const hiddenX=requireComplete?(rect.left<box.left-.05||rect.right>box.right+.05):(rect.right<=box.left||rect.left>=box.right);
                  const hiddenY=requireComplete?(rect.top<box.top-.05||rect.bottom>box.bottom+.05):(rect.bottom<=box.top||rect.top>=box.bottom);
                  if(clipped('overflowX')&&hiddenX||clipped('overflowY')&&hiddenY)visible=false;
                }
              }
              return {visible,left:rect.left,right:rect.right,top:rect.top,bottom:rect.bottom};
            });
          };
          const screen=await page.evaluate(states,false);
          if(screen.length>1&&screen.some(state=>state.visible)&&screen.some(state=>!state.visible)){
            await page.emulateMedia({media:'print'});
            const printed=await page.evaluate(states,true);
            const overlaps=printed.some((a,i)=>printed.slice(i+1).some(b=>Math.min(a.right,b.right)-Math.max(a.left,b.left)>.05&&Math.min(a.bottom,b.bottom)-Math.max(a.top,b.top)>.05));
            usedPrintLayout=printed.length===screen.length&&printed.every(state=>state.visible)&&!overlaps;
            if(!usedPrintLayout)await page.emulateMedia({media:'screen'});
          }
        }
        if(checkLimits){
          const exceeds=await page.evaluate(({selector,svgPaths})=>{
            const elements=document.body.querySelectorAll('*');if(elements.length>100000)return true;
            let roots;try{roots=svgPaths?[...document.querySelectorAll('svg')].filter(root=>svgPaths.includes(root.dataset.sourcePath)):document.querySelectorAll(selector);}catch{return false;}
            if(roots.length>200||[...roots].some(root=>root.querySelectorAll('*').length>10000))return true;
            const walker=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);let node,total=0;
            while((node=walker.nextNode())){if(['SCRIPT','STYLE'].includes(node.parentElement?.tagName))continue;const length=node.textContent.length;if(length>100000||(total+=length)>2000000)return true;}
            return false;
          },{selector:input.source.slideSelector??'[data-slide]',svgPaths:input.profile==='svg-slides-v1'?input.svgRootPaths:null});
          if(exceeds){limitExceeded=true;throw Object.assign(new Error('INPUT_LIMIT'),{code:'INPUT_LIMIT'});}
        }
        return {page,context,sourceHadScripts:rendered.sourceHadScripts,usedPrintLayout,blocked};
      }
      catch(e){await context.close();throw e;}
    },
    close:()=>closing??=(owned?owned.close():browser.close())
  };
}
