// Runs inside a script-disabled browser. This is repository-owned measurement code.
export async function measurePage({selector,profile,timeoutMs,sourceHadScripts,allowTableOverlay=false,nativeAliases=[],charts=[],lineEffects=[],triangleTemplates={},tablesOnly=false,slideOffset=0,rootDecorationPaths=[]}) {
  const editable=['editable-slides-v1','editable-slides-v2'].includes(profile),declared=editable||profile==='project-data-v1';
  const diagnostics=[];
  const issue=(code,message,slideId=null,nodeId=null,sourceRef=null)=>diagnostics.push({code,severity:'error',slideId,nodeId,sourceRef,message});
  const timeout=(promise)=>Promise.race([promise,new Promise((_,reject)=>setTimeout(()=>reject(new Error('loading timeout')),timeoutMs))]);
  try { await timeout(document.fonts.ready); }catch {issue('RENDER_INCOMPLETE','글꼴 로딩이 끝나지 않았습니다.');}
  try { await timeout(Promise.all([...document.images].map(img=>img.decode()))); }catch {issue('RENDER_INCOMPLETE','이미지 디코딩이 완료되지 않았습니다.');}
  const backgroundUrls=new Set();
  for(const el of document.querySelectorAll('*'))for(const match of getComputedStyle(el).backgroundImage.matchAll(/url\((?:"([^"]*)"|'([^']*)'|([^)]*))\)/g))backgroundUrls.add(match[1]??match[2]??match[3]);
  for(const url of backgroundUrls){try{const img=new Image();img.src=url;await timeout(img.decode());}catch{issue('RENDER_INCOMPLETE','CSS 배경 이미지 디코딩이 완료되지 않았습니다.');}}
  let roots;
  try{roots=[...document.querySelectorAll(selector)];}catch{issue('SLIDE_ROOT_REQUIRED','올바른 장표 선택자가 필요합니다.');return {slides:[],measurements:[],diagnostics};}
  if(!roots.length){issue(sourceHadScripts&&!document.body.innerText.trim()?'SCRIPT_REQUIRED':'SLIDE_ROOT_REQUIRED','장표 영역을 자동으로 찾지 못했습니다. 고정 크기의 HTML 장표 또는 SVG 장표인지 확인해 주세요.');return {slides:[],measurements:[],diagnostics};}
  const round=v=>Math.round(v*10000)/10000;
  const visibleColor=c=>c!=='transparent'&&!/^rgba\(.*[, /]0\)$/.test(c);
  const visibleOutline=st=>st.outlineStyle!=='none'&&parseFloat(st.outlineWidth)>0&&visibleColor(st.outlineColor);
  const fontAvailability=new Map(),customFonts=new Set();
  const familyName=s=>s.split(',')[0].trim().replace(/^["']|["']$/g,'');
  const fontAvailable=async(family)=>{
    if(fontAvailability.has(family))return fontAvailability.get(family);
    let ok=['serif','sans-serif','monospace','system-ui','cursive','fantasy'].includes(family);
    if(!ok){
      const faces=[...document.fonts].filter(f=>f.family.replace(/^["']|["']$/g,'')===family);
      if(faces.length){customFonts.add(family);try{await timeout(document.fonts.load(`20px "${family.replaceAll('"','\\"')}"`));ok=faces.every(f=>f.status==='loaded');}catch{ok=false;}}
      else{
        for(const localName of [family,...nativeAliases.filter(a=>a.family===family).map(a=>a.localName)]){
          try{const face=new FontFace('__availability_probe',`local(${JSON.stringify(localName)})`);await timeout(face.load());ok=true;break;}catch{ok=false;}
        }
      }
    }
    fontAvailability.set(family,ok);return ok;
  };
  const slides=[],measurements=[];let tableCells=0;
  for(const [slideIndex,root] of roots.entries()) {
    if(editable)for(const mark of root.querySelectorAll('span[data-pptx-hanging-punct]')){
      const run=mark.parentElement,paragraph=run?.parentElement,cell=paragraph?.parentElement;
      const generated=paragraph?.hasAttribute('data-pptx-paragraph')&&['TD','TH'].includes(cell?.tagName);
      const current=mark.textContent==='.'&&paragraph?.lastChild===run&&run?.lastChild===mark;
      const presentationOnly=mark.style.display==='inline-block'&&parseFloat(mark.style.width)===0&&parseFloat(mark.style.lineHeight)===0&&mark.style.whiteSpace==='nowrap';
      // A user may edit or append text after the original final period. Remove
      // only our own zero-width presentation hint before measuring that edit.
      if(generated&&!current&&presentationOnly){mark.removeAttribute('data-pptx-hanging-punct');for(const property of ['display','width','line-height','white-space'])mark.style.removeProperty(property);if(parseFloat(mark.style.textIndent)===0)mark.style.removeProperty('text-indent');}
    }
    const id=(declared?root.dataset.slideId:null)||root.id||`slide-${slideOffset+slideIndex+1}`;
    const rootStyle=getComputedStyle(root),before=root.getBoundingClientRect();
    const width=!declared?before.width:parseFloat(rootStyle.width),height=!declared?before.height:parseFloat(rootStyle.height);
    if(profile==='static-slides-v1'&&root.hasAttribute('data-slide')&&
       !root.checkVisibility({opacityProperty:true,visibilityProperty:true})){
      diagnostics.push({code:'SLIDE_ROOT_REQUIRED',severity:'error',reasonKey:'HTML_DECLARED_SLIDE_HIDDEN',
        slideId:id,slideNumber:slideOffset+slideIndex+1,nodeId:null,sourceRef:{slideId:id,path:root.dataset.sourcePath??selector},
        message:'장표 표식은 있지만 현재 화면에서 장표를 열 수 없습니다.'});
      if(sourceHadScripts)issue('SCRIPT_REQUIRED','스크립트 없이 표시되는 장표 콘텐츠가 없습니다.',id);
      continue;
    }
      if(!width||!height) {issue('SLIDE_ROOT_REQUIRED','장표의 너비와 높이를 확인할 수 없습니다.',id,null,{slideId:id,path:root.dataset.sourcePath??selector});diagnostics.at(-1).slideNumber=slideOffset+slideIndex+1;continue;}
    if(roots.some(r=>r!==root&&r.contains(root))){issue('SLIDE_ROOT_REQUIRED','장표 루트가 중첩됩니다.',id);continue;}
    if(rootStyle.transform!=='none') {const m=new DOMMatrix(rootStyle.transform);if(!editable||m.b!==0||m.c!==0||m.a<=0||Math.abs(m.a-m.d)>.0001){issue('UNSUPPORTED_OBJECT','장표 루트의 변환은 현재 화면 크기에서 지원하지 않습니다.',id);continue;}}
    const sourceTransformScale=before.width/width;
    if(editable&&(Math.abs(before.height/height-sourceTransformScale)>.0001||(()=>{for(let p=root.parentElement;p;p=p.parentElement)if(getComputedStyle(p).transform!=='none'||getComputedStyle(p).perspective!=='none')return true;return false;})())){issue('UNSUPPORTED_OBJECT','장표 부모의 변환 또는 비균일 축척은 지원하지 않습니다.',id);continue;}
    const renderScale=editable?sourceTransformScale:1,referenceSize={width:Math.round(width*renderScale),height:Math.round(height*renderScale)};
    const rr=root.getBoundingClientRect();
    const boxOf=el=>{const r=el.getBoundingClientRect();return {x:round((r.x-rr.x)/renderScale),y:round((r.y-rr.y)/renderScale),w:round(r.width/renderScale),h:round(r.height/renderScale)};};
    const nodes=[],objects=[],seen=new Set(),textOwners=new Set(),domOrder=new WeakMap(),orderKeys=new Map();let order=0,domIndex=0;
    const domWalker=document.createTreeWalker(root,NodeFilter.SHOW_ELEMENT|NodeFilter.SHOW_TEXT);domOrder.set(root,domIndex++);
    while(domWalker.nextNode())domOrder.set(domWalker.currentNode,domIndex++);
    const elements=tablesOnly?[...root.children].filter(element=>element.tagName==='TABLE'):declared?[...root.querySelectorAll('[data-source-id]')]:[root,...root.querySelectorAll('*')];
    // Relation data may suggest that one PPT object produced this element;
    // it never supplies text or appearance, and is not proof of provenance.
    const originDocument=document.documentElement.getAttribute('data-pptx-origin-document');
    const originClaims=new Map();
    if(editable)for(const element of root.querySelectorAll('[data-pptx-origin]')){
      try{
        const claim=JSON.parse(element.getAttribute('data-pptx-origin'));
        if(typeof claim?.documentId==='string'&&typeof claim.slideId==='string'&&typeof claim.objectId==='string'){
          const key=JSON.stringify([claim.documentId,claim.slideId,claim.objectId]);originClaims.set(key,(originClaims.get(key)??0)+1);
        }
      }catch{}
    }
    const relationFor=(el,nodeId,kind)=>{
      if(!editable||!el.hasAttribute('data-pptx-origin'))return null;
      let relation;
      try{
        const raw=el.getAttribute('data-pptx-origin');
        if(raw.length>4096)throw new Error();
        relation=JSON.parse(raw);
        const keys=['version','documentId','slideId','objectId','parentId','role','textBox'];
        const valid=relation&&typeof relation==='object'&&!Array.isArray(relation)&&Object.keys(relation).length===keys.length&&keys.every(key=>Object.hasOwn(relation,key))&&
          relation.version===1&&/^[a-f0-9]{64}$/.test(originDocument??'')&&relation.documentId===originDocument&&relation.slideId===id&&
          relation.objectId===nodeId&&relation.parentId===(el.dataset.parentId??null)&&relation.role==='text-shape'&&typeof relation.textBox==='boolean'&&
          kind==='text'&&el.parentElement===root&&originClaims.get(JSON.stringify([relation.documentId,relation.slideId,relation.objectId]))===1;
        if(!valid)throw new Error();
        return relation;
      }catch{
        diagnostics.push({code:'PPTX_OBJECT_SPLIT',severity:'warning',slideId:id,nodeId,sourceRef:{slideId:id,elementId:nodeId},message:'원래 하나였던 도형과 글자를 현재 배치대로 별도 객체로 저장합니다.'});
        return null;
      }
    };
    if(root.hasAttribute('data-animation-omitted'))diagnostics.push({code:'PPTX_ANIMATION_OMITTED',severity:'warning',slideId:id,nodeId:null,sourceRef:null,message:'애니메이션과 화면 전환은 정적 HTML에서 재현되지 않습니다.'});
    if(root.hasAttribute('data-pptx-transition'))diagnostics.push({code:'PPTX_TRANSITION_NATIVE_PRESERVED',severity:'warning',slideId:id,nodeId:null,sourceRef:null,message:'화면 전환은 HTML에서 재생되지 않지만 PowerPoint로 다시 저장하면 복원됩니다.'});
    if(editable&&[...root.children].some(e=>!e.hasAttribute('data-source-id')))issue('UNSUPPORTED_OBJECT','객체 표식이 없는 장표 콘텐츠가 있습니다.',id);
    const hiddenByOpacity=el=>{for(let p=el;p;p=p.parentElement)if(Number(getComputedStyle(p).opacity)===0)return true;return false;};
    const plainStyle=st=>({fontFamily:familyName(st.fontFamily),fontSize:parseFloat(st.fontSize),fontWeight:Number(st.fontWeight)||400,fontStyle:st.fontStyle,...(st.fontKerning==='none'?{disableKerning:true}:{}),color:st.color,align:st.textAlign,lineHeight:st.lineHeight,whiteSpace:st.whiteSpace,
      fill:st.backgroundColor,backgroundImage:st.backgroundImage,stroke:st.borderTopColor,strokeWidth:parseFloat(st.borderTopWidth)||0,borderStyle:st.borderTopStyle,radius:parseFloat(st.borderTopLeftRadius)||0,opacity:Number(st.opacity),padding:{top:parseFloat(st.paddingTop),right:parseFloat(st.paddingRight),bottom:parseFloat(st.paddingBottom),left:parseFloat(st.paddingLeft)}});
    const textRuns=(el,ownListOnly=false)=>{
      const runs=[],walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT|NodeFilter.SHOW_ELEMENT);let child;
      while((child=walker.nextNode())){
        if(child.nodeType!==3&&child.tagName!=='BR')continue;
        if(child.tagName==='BR'&&child.hasAttribute('data-pptx-empty'))continue;
        const parent=child.nodeType===3?child.parentElement:child;
        if(ownListOnly&&parent.closest('li')!==el)continue;
        if(parent.closest('svg'))continue;
        const cs=getComputedStyle(parent);
        if(hiddenByOpacity(parent)||cs.visibility==='hidden'||!parent.getClientRects().length)continue;
        let text=child.nodeType===3?child.data:'\n';
        if(child.nodeType===3&&!['pre','pre-wrap','break-spaces'].includes(cs.whiteSpace))text=text.replace(cs.whiteSpace==='pre-line'?/[\t\r\f ]+/g:/[\t\r\n\f ]+/g,' ');
        const style={fontFamily:familyName(cs.fontFamily),fontSize:parseFloat(cs.fontSize),fontWeight:Number(cs.fontWeight)||400,fontStyle:cs.fontStyle,color:cs.color,textDecoration:cs.textDecorationLine,letterSpacing:cs.letterSpacing};
        if(cs.fontKerning==='none')style.disableKerning=true;
        const baselineElement=parent.closest('[data-pptx-baseline]');
        if(baselineElement&&el.contains(baselineElement)){
          const baseline=Number(baselineElement.getAttribute('data-pptx-baseline'));
          if(Number.isInteger(baseline)&&baseline!==0&&Math.abs(baseline)<=100000){style.fontSize*=1.5;style.baseline=baseline;}
        }
        const highlightElement=parent.closest('[data-pptx-highlight]');
        if(highlightElement&&el.contains(highlightElement))style.highlight=getComputedStyle(highlightElement).backgroundColor;
        if(parseFloat(cs.webkitTextStrokeWidth)>0)style.outline={color:cs.webkitTextStrokeColor,width:parseFloat(cs.webkitTextStrokeWidth)};
        const marker=parent.closest('[data-pptx-list-marker]');
        if(text)runs.push({text,style,...(marker&&el.contains(marker)?{marker:true}:{})});
      }
      if(profile!=='project-data-v1'&&!['pre','pre-wrap','break-spaces'].includes(getComputedStyle(el).whiteSpace)){
        for(let i=1;i<runs.length;i++)if(runs[i-1].text.endsWith(' '))runs[i].text=runs[i].text.replace(/^ +/,'');
        if(runs.length){runs[0].text=runs[0].text.replace(/^ +/,'');runs.at(-1).text=runs.at(-1).text.replace(/ +$/,'');}
      }
      return runs.filter(r=>r.text.length);
    };
    const latinBreakFromDom=async(element,text)=>{
      if(!editable)return undefined;
      const encoded=element.getAttribute('data-pptx-latin-line-break');
      if(!encoded||encoded.length>4096||typeof text!=='string'||text.length>32768||!globalThis.crypto?.subtle)return undefined;
      try{
        const source=JSON.parse(encoded),keys=['version','value','textHash','whiteSpace'];
        if(!source||typeof source!=='object'||Array.isArray(source)||Object.keys(source).length!==keys.length||!keys.every(key=>Object.hasOwn(source,key))||source.version!==2||typeof source.value!=='boolean'||!/^[a-f0-9]{64}$/.test(source.textHash??'')||!['pre','pre-wrap'].includes(source.whiteSpace))return undefined;
        const elements=[element,...element.querySelectorAll('*')].filter(item=>!item.closest('[data-pptx-list-marker],[data-pptx-hanging-punct],[data-pptx-empty]'));
        if(elements.some(item=>{const css=getComputedStyle(item);return css.whiteSpace!==source.whiteSpace||css.wordBreak!=='normal'||css.overflowWrap!=='normal'||css.lineBreak!=='auto'||css.hyphens!=='manual'||css.textWrapStyle&&css.textWrapStyle!=='auto';}))return undefined;
        const digest=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(text));
        if([...new Uint8Array(digest)].map(byte=>byte.toString(16).padStart(2,'0')).join('')!==source.textHash)return undefined;
        return source.value;
      }catch{return undefined;}
    };
    const paragraphFromDom=async(element,items,{first,last})=>{
      const cs=getComputedStyle(element),type=element.dataset.pptxBulletType,marker=items.find(r=>r.marker);
      let bullet;
      const hasText=items.some(r=>!r.marker&&r.text.trim());
      if((marker||!hasText)&&type==='char')bullet={type,char:marker?.text.trim()||element.dataset.pptxBulletChar||'',level:Number(element.dataset.pptxBulletLevel??0)};
      else if((marker||!hasText)&&type==='number'){
        const original=Number(element.dataset.pptxBulletStart??1),label=marker?.text.trim().match(/^(\d+)\.$/),edited=label?Number(label[1]):NaN;
        const changed=marker&&Number.isInteger(original)&&Number.isInteger(edited)&&edited!==original;
        bullet={type,format:element.dataset.pptxBulletFormat,start:marker&&!label?NaN:changed?edited:original,restart:changed||element.dataset.pptxBulletRestart!=='0',level:Number(element.dataset.pptxBulletLevel??0)};
      }
      else if(marker&&!type&&[...marker.text.trim()].length===1)bullet={type:'char',char:marker.text.trim(),level:0};
      else if(marker&&type)bullet={type,level:Number(element.dataset.pptxBulletLevel??0)};
      if(bullet){
        const textStyle=items.find(r=>!r.marker&&r.text.trim())?.style??items.find(r=>!r.marker)?.style;
        if(element.dataset.pptxBulletFollowTextColor==='1'&&(!marker||marker.style.color===textStyle?.color))bullet.followTextColor=true;
        if(element.dataset.pptxBulletFollowTextFont==='1'&&(!marker||marker.style.fontFamily===textStyle?.fontFamily))bullet.followTextFont=true;
      }
      if(bullet&&element.dataset.pptxSourceBulletSize){try{
        const original=JSON.parse(element.dataset.pptxSourceBulletSize),textSize=items.find(r=>!r.marker&&r.text.trim())?.style.fontSize??parseFloat(cs.fontSize),markerSize=marker?.style.fontSize??textSize;
        if(Number.isFinite(original.markerSize)&&Number.isFinite(original.textSize)&&Math.abs(original.markerSize-markerSize)<.05&&Math.abs(original.textSize-textSize)<.05)bullet.sourceSize=original.size;
      }catch{}}
      let sourceSpacing;const encoded=element.dataset.pptxSourceSpacing;
      if(encoded){try{
        const original=JSON.parse(encoded),currentFont=Math.max(...items.filter(r=>!r.marker).map(r=>r.style.fontSize),parseFloat(cs.fontSize));
        if(Number.isFinite(original.fontSize)&&Math.abs(original.fontSize-currentFont)<.05&&original.values&&typeof original.values==='object'){
          const values={};for(const [name,actual,snapshot] of [['lnSpc',parseFloat(cs.lineHeight),original.linePx],['spcBef',parseFloat(cs.paddingTop),original.beforePx],['spcAft',parseFloat(cs.paddingBottom),original.afterPx]]){
            const value=original.values[name],limit=value?.kind==='spcPct'?13200000:value?.kind==='spcPts'?158400:-1;
            const hiddenEdgeChanged=snapshot===0&&value?.value>0&&(name==='spcBef'&&!first||name==='spcAft'&&!last);
            if(!hiddenEdgeChanged&&(value?.kind==='default'&&name==='lnSpc'||Number.isInteger(value?.value)&&value.value>=0&&value.value<=limit)&&Number.isFinite(snapshot)&&Math.abs(actual-snapshot)<.05)values[name]=value;
          }if(Object.keys(values).length)sourceSpacing=values;
        }
      }catch{}}
      let sourceEnd;if(element.dataset.pptxSourceEnd){try{sourceEnd=JSON.parse(element.dataset.pptxSourceEnd);}catch{sourceEnd={mode:'invalid'};}}
      const latinLineBreak=await latinBreakFromDom(element,items.map(item=>item.text).join(''));
      return {beforePx:parseFloat(cs.paddingTop),afterPx:parseFloat(cs.paddingBottom),leftPx:parseFloat(cs.paddingLeft),rightPx:parseFloat(cs.paddingRight),indentPx:parseFloat(cs.textIndent),lineHeight:cs.lineHeight,align:({start:'left',end:'right'})[cs.textAlign]??cs.textAlign,runs:items,...(bullet?{bullet}:{}),...(sourceSpacing?{sourceSpacing}:{}),...(sourceEnd?{sourceEnd}:{}),...(latinLineBreak!==undefined?{latinLineBreak}:{}),...(element.dataset.pptxHangingPunctuation==='1'?{hangingPunct:true}:{})};
    };
    const simpleListBefore=element=>{
      if(element.tagName!=='LI'||getComputedStyle(element).listStyleType!=='none')return null;
      const ps=getComputedStyle(element,'::before');let char='';try{char=JSON.parse(ps.content);}catch{}
      if(typeof char!=='string'||[...char].length!==1||/[\s\u0000-\u001f]/u.test(char)||ps.position!=='absolute'||ps.display!=='block'||!Number.isFinite(parseFloat(ps.left))||ps.transform!=='none'||ps.filter!=='none'||ps.clipPath!=='none'||ps.textShadow!=='none'||Number(ps.opacity)!==1||visibleColor(ps.backgroundColor)||ps.backgroundImage!=='none'||['Top','Right','Bottom','Left'].some(side=>parseFloat(ps[`padding${side}`])!==0||parseFloat(ps[`border${side}Width`])!==0||parseFloat(ps[`margin${side}`])!==0))return null;
      return {char,style:ps,left:parseFloat(ps.left)};
    };
    const measureNativeList=(el,at)=>{
      const listRect=el.getBoundingClientRect(),symbols={disc:'•',circle:'◦',square:'▪'},listItems=[];let tightLine=false,wrappedLine=false;
      const collect=(list,level)=>{
        let number=Number(list.getAttribute('start')??1);
        if(level>8||list.hasAttribute('reversed')||!Number.isInteger(number)||number<1||number>32767){at('UNSUPPORTED_OBJECT','목록 단계 또는 시작 번호를 변환할 수 없습니다.');return;}
        for(const [index,item] of [...list.children].entries()){
          if(item.tagName!=='LI'){at('UNSUPPORTED_OBJECT','목록에는 항목만 넣어 주세요.');continue;}
          if(item.hasAttribute('value'))number=Number(item.getAttribute('value'));
          listItems.push({item,level,number,restart:index===0||item.hasAttribute('value')});number++;
          for(const nested of item.children)if(['UL','OL'].includes(nested.tagName))collect(nested,level+1);
        }
      };
      collect(el,0);
      const paragraphs=listItems.map(({item,level,number,restart},index)=>{
        const cs=getComputedStyle(item),custom=simpleListBefore(item),markerStyle=custom?.style??getComputedStyle(item,'::marker'),r=item.getBoundingClientRect();
        const next=listItems[index+1]?.item.getBoundingClientRect();
        const left=(r.left-listRect.left)/renderScale+parseFloat(cs.paddingLeft),right=Math.max(0,(listRect.right-r.right)/renderScale+parseFloat(cs.paddingRight));
        const size=parseFloat(markerStyle.fontSize)||parseFloat(cs.fontSize),type=cs.listStyleType;let markerContent=!custom&&markerStyle.content==='none'?'':null;
        if(!custom&&!['normal','none'].includes(markerStyle.content)){
          try{markerContent=JSON.parse(markerStyle.content);}catch{}
          if(typeof markerContent!=='string'||([...markerContent.trim()].length!==1&&markerContent!==''))at('UNSUPPORTED_OBJECT','이 CSS 글머리 내용은 아직 변환할 수 없습니다.');
        }
        const bullet=custom?{type:'char',char:custom.char,level}:markerContent===''?null:typeof markerContent==='string'&&[...markerContent.trim()].length===1?{type:'char',char:markerContent.trim(),level}:type==='none'?null:symbols[type]?{type:'char',char:symbols[type],level}:type==='decimal'?{type:'number',format:'arabicPeriod',start:number,restart,level}:null;
        if(!bullet&&type!=='none'&&markerContent!=='')at('UNSUPPORTED_OBJECT',`HTML 목록 형식 ${type}은 아직 지원하지 않습니다.`);
        if(cs.listStylePosition!=='outside'||cs.listStyleImage!=='none')at('UNSUPPORTED_OBJECT','그림·내부 기호를 사용하는 HTML 목록은 아직 지원하지 않습니다.');
        const items=textRuns(item,true),base=items.find(part=>part.text.trim())?.style??{fontFamily:familyName(cs.fontFamily),fontSize:parseFloat(cs.fontSize),fontWeight:Number(cs.fontWeight)||400,fontStyle:cs.fontStyle,color:cs.color,textDecoration:cs.textDecorationLine,letterSpacing:cs.letterSpacing};
        if(bullet)items.unshift({text:(bullet.type==='number'?`${number}.`:bullet.char)+' ',style:{...base,fontFamily:familyName(markerStyle.fontFamily)||base.fontFamily,fontSize:size,fontWeight:Number(markerStyle.fontWeight)||base.fontWeight,fontStyle:markerStyle.fontStyle||base.fontStyle,color:markerStyle.color||base.color},marker:true});
        if(!items.length)items.push({text:'',style:base});
        const measuredLines=lineMetrics(item,true).lines,lines=measuredLines.length||1,textRight=(r.right-rr.x)/renderScale-parseFloat(cs.paddingRight);
        if(measuredLines.length>1)wrappedLine=true;
        if(measuredLines.some(line=>Math.abs(textRight-(line.x+line.w))<.2))tightLine=true;
        let lineHeight=parseFloat(cs.lineHeight);
        if(!Number.isFinite(lineHeight)){
          const probe=document.createElement('span');probe.style.cssText='position:fixed;visibility:hidden;display:block;white-space:pre';
          for(const key of ['font-family','font-size','font-weight','font-style','line-height'])probe.style.setProperty(key,cs.getPropertyValue(key),'important');
          probe.textContent='M';document.body.append(probe);lineHeight=probe.getBoundingClientRect().height;probe.remove();
        }
        const contentBottom=r.top+(parseFloat(cs.paddingTop)+lineHeight*lines+parseFloat(cs.paddingBottom))*renderScale;
        const gap=next?(next.top-contentBottom)/renderScale:parseFloat(cs.marginBottom);
        if(!Number.isFinite(gap)||gap<-.1)at('UNSUPPORTED_OBJECT','겹치는 HTML 목록 항목은 아직 지원하지 않습니다.');
        let markerAdvance=size*.875;
        if(bullet&&!custom&&(typeof markerContent==='string'||bullet.type==='number')){
          const canvas=document.createElement('canvas'),ctx=canvas.getContext('2d');
          ctx.font=`${markerStyle.fontStyle} ${markerStyle.fontWeight} ${size}px ${markerStyle.fontFamily}`;
          markerAdvance=ctx.measureText(typeof markerContent==='string'?markerContent:`${number}. `).width;
        }
        const indent=custom?(r.left-listRect.left)/renderScale+custom.left+parseFloat(cs.borderLeftWidth)-left:bullet?-markerAdvance:0;
        return {beforePx:index===0?Math.max(0,(r.top-listRect.top)/renderScale):0,afterPx:Math.max(0,gap),leftPx:left,rightPx:right,indentPx:indent,lineHeight:`${lineHeight}px`,align:({start:'left',end:'right'})[cs.textAlign]??cs.textAlign,runs:items,...(bullet?{bullet}:{})};
      });
      const reserve=Math.max(0,...paragraphs.map(p=>p.bullet?-(p.leftPx+p.indentPx):0));
      return {paragraphs,listRect,reserve,tightLine:tightLine&&!wrappedLine};
    };
    const measureTable=async(table,box,at)=>{
      const rows=[...table.rows],tableStyle=getComputedStyle(table);
      // A stylesheet !important rule can override an unchanged inline width
      // even when both values are rounded to the same computed pixel width.
      const widthRules=[],tableRules=[],ancestorRules=[];let inaccessibleRules=false,customFontFace=false;
      // Only the non-text layout declarations emitted by exportHtml are safe
      // on ancestors. Any other declaration may affect inherited rendering.
      const generatedAncestorRule=rule=>{
        const selector=rule.selectorText.replace(/\s+/g,''),names=[...rule.style];
        const allowed=selector==='html,body'?/^(?:margin|padding)(?:-|$)/:selector==='body'?/^(?:padding|background)(?:-|$)/:selector==='.slide-view'?/^(?:width$|margin(?:-|$)|overflow(?:-|$))/:selector==='section[data-slide]'?/^will-change$/:null;
        return Boolean(allowed)&&names.every(name=>allowed.test(name));
      };
      const generatedAncestorInline=element=>{
        const names=[...element.style];if(!names.length)return true;
        if(element===root)return names.every(name=>/^(?:position$|width$|height$|background(?:-|$)|transform(?:-origin)?$|overflow(?:-|$))/.test(name));
        if(element.classList.contains('slide-view')&&element.parentElement===document.body)return names.every(name=>['max-width','aspect-ratio'].includes(name));
        return false;
      };
      const scanRules=rules=>{for(const rule of rules){
        if(rule.constructor.name==='CSSMediaRule'&&!matchMedia(rule.conditionText).matches)continue;
        if(rule.constructor.name==='CSSSupportsRule'&&!CSS.supports(rule.conditionText))continue;
        if(rule.style&&rule.selectorText){
          const logical={top:'block-start',bottom:'block-end',left:'inline-start',right:'inline-end'};
          const sides=['top','right','bottom','left'].filter(name=>['all',`border-${name}-width`,`border-${logical[name]}-width`].some(prop=>rule.style.getPropertyPriority(prop)==='important'));
          if(sides.length)widthRules.push({selector:rule.selectorText,sides});
          const generatedDefault=rule.selectorText==='*'&&rule.style.cssText.replace(/\s+/g,'')==='font-synthesis:weightstyle;';
          if(rule.style.length&&!generatedDefault){tableRules.push(rule.selectorText);if(!generatedAncestorRule(rule))ancestorRules.push(rule.selectorText);}
        }
        if(rule.constructor.name==='CSSFontFaceRule'){
          const face=rule.style.getPropertyValue('font-family'),src=rule.style.getPropertyValue('src');
          const selfLocal=face&&src===`local(${face})`&&['400','normal'].includes(rule.style.getPropertyValue('font-weight'))&&rule.style.getPropertyValue('font-style')==='normal'&&[...rule.style].every(name=>['font-family','src','font-weight','font-style'].includes(name));
          if(!selfLocal)customFontFace=true;
        }
        if(rule.cssRules)scanRules(rule.cssRules);
        if(rule.styleSheet)scanRules(rule.styleSheet.cssRules);
      }};
      for(const sheet of document.styleSheets)try{scanRules(sheet.cssRules);}catch{inaccessibleRules=true;}
      const inlineBorderWidthWins=(cell,name)=>{
        if(cell.style.getPropertyPriority(`border-${name}-width`)==='important')return true;
        if(inaccessibleRules)return false;
        return widthRules.every(rule=>{if(!rule.sides.includes(name))return true;try{return !cell.matches(rule.selector);}catch{return false;}});
      };
      const nativeCellList=cell=>cell&&['TD','TH'].includes(cell.tagName)&&cell.children.length===1&&['UL','OL'].includes(cell.firstElementChild.tagName)&&![...cell.childNodes].some(node=>node.nodeType===3&&node.textContent.trim())?cell.firstElementChild:null;
      if(!rows.length||rows.length>100||rows.reduce((n,row)=>n+row.cells.length,0)>2000){at('INPUT_INVALID','표는 100행·50열·2000셀, 문서는 10000셀 이내여야 합니다.');return null;}
      if(table.querySelector('table')||[...table.querySelectorAll('*')].some(e=>!['THEAD','TBODY','TFOOT','TR','TH','TD','COLGROUP','COL','DIV','SPAN','BR','B','I','STRONG','EM','U','SMALL','UL','OL','LI'].includes(e.tagName)||['UL','OL','LI'].includes(e.tagName)&&!nativeCellList(e.closest('td,th'))?.contains(e))){at('UNSUPPORTED_OBJECT','중첩 표·그림·입력 요소·캡션은 일반 표에 넣을 수 없습니다.');return null;}
      if(!['table','inline-table'].includes(tableStyle.display)||tableStyle.direction!=='ltr'||tableStyle.emptyCells!=='show'||tableStyle.borderCollapse!=='collapse'&&tableStyle.borderSpacing.split(' ').some(v=>parseFloat(v)!==0)){at('UNSUPPORTED_OBJECT','표의 방향·빈 셀 숨김·셀 사이 간격은 아직 지원하지 않습니다.');return null;}
      const sides=['Top','Right','Bottom','Left'];
      const ruledRows=rows.filter(row=>sides.some(side=>parseFloat(getComputedStyle(row)[`border${side}Width`])>0));
      const simpleRowRules=tableStyle.borderCollapse==='collapse'&&ruledRows.length===1&&ruledRows[0]===rows[0]&&[table,...table.querySelectorAll('thead,tbody,tfoot,colgroup,col')].every(e=>sides.every(side=>parseFloat(getComputedStyle(e)[`border${side}Width`])===0))&&[...rows[0].cells].every(e=>e.rowSpan===1&&sides.every(side=>parseFloat(getComputedStyle(e)[`border${side}Width`])===0))&&(!rows[1]||[...rows[1].cells].every(e=>parseFloat(getComputedStyle(e).borderTopWidth)===0))&&['Left','Right'].every(side=>parseFloat(getComputedStyle(rows[0])[`border${side}Width`])===0)&&['Top','Bottom'].every(side=>['none','solid'].includes(getComputedStyle(rows[0])[`border${side}Style`]));
      const simpleCellBlocks=cell=>{
        if(!cell||!['TD','TH'].includes(cell.tagName)||cell.children.length<2||[...cell.childNodes].some(n=>n.nodeType===3&&n.textContent.trim()))return false;
        const base=getComputedStyle(cell);
        return [...cell.children].every(e=>{
          const cs=getComputedStyle(e),range=document.createRange();range.selectNodeContents(e);
          const lines=new Set([...range.getClientRects()].filter(r=>r.width>0&&r.height>0).map(r=>Math.round(r.top*2)));
          const bounds=e.getBoundingClientRect(),ink=range.getBoundingClientRect();
          const inline=[...e.querySelectorAll('*')].every(child=>{const s=getComputedStyle(child);return ['SPAN','B','I','STRONG','EM','U'].includes(child.tagName)&&s.display==='inline'&&s.fontSize===cs.fontSize&&s.lineHeight===cs.lineHeight&&!visibleColor(s.backgroundColor)&&['Top','Right','Bottom','Left'].every(side=>parseFloat(s[`margin${side}`])===0&&parseFloat(s[`padding${side}`])===0&&parseFloat(s[`border${side}Width`])===0);});
          return e.tagName==='SPAN'&&inline&&cs.display==='block'&&!visibleColor(cs.backgroundColor)&&['Top','Right','Bottom','Left'].every(side=>parseFloat(cs[`margin${side}`])===0&&parseFloat(cs[`padding${side}`])===0&&parseFloat(cs[`border${side}Width`])===0)&&cs.textAlign===base.textAlign&&cs.lineHeight===base.lineHeight&&(cs.whiteSpace===base.whiteSpace||cs.whiteSpace==='nowrap'&&base.whiteSpace==='normal'&&ink.left>=bounds.left-.1&&ink.right<=bounds.right+.1)&&Number.isFinite(parseFloat(cs.lineHeight))&&Math.abs(parseFloat(cs.height)-parseFloat(cs.lineHeight))<.1&&lines.size===1;
        });
      };
      const paragraphCellCache=new WeakMap();
      const generatedCellParagraphs=cell=>{
        if(!cell||!['TD','TH'].includes(cell.tagName))return false;
        if(paragraphCellCache.has(cell))return paragraphCellCache.get(cell);
        const blocks=[...cell.children],valid=editable&&blocks.length>0&&blocks.every(el=>el.tagName==='SPAN'&&el.hasAttribute('data-pptx-paragraph'))&&
          ![...cell.childNodes].some(node=>node.nodeType===3&&node.textContent.trim());
        paragraphCellCache.set(cell,valid);return valid;
      };
      for(const element of [table,...table.querySelectorAll('*')]){
        const cs=getComputedStyle(element);
        const cell=element.closest('td,th'),paragraph=element.closest('[data-pptx-paragraph]'),generated=generatedCellParagraphs(cell);
        const paragraphBlock=generated&&element===paragraph&&paragraph.parentElement===cell;
        const paragraphMarker=generated&&element.hasAttribute('data-pptx-list-marker')&&element.parentElement===paragraph&&paragraph.parentElement===cell;
        const paragraphPeriod=generated&&element.hasAttribute('data-pptx-hanging-punct')&&element.textContent==='.'&&element.parentElement?.parentElement===paragraph&&paragraph.parentElement===cell&&paragraph.lastChild===element.parentElement&&element.parentElement.lastChild===element;
        const relativeCell=['TD','TH'].includes(element.tagName)&&cs.position==='relative'&&['top','right','bottom','left'].every(side=>cs[side]==='auto'||parseFloat(cs[side])===0);
        if(cs.display==='none'||cs.visibility!=='visible'||hiddenByOpacity(element)||cs.transform!=='none'||cs.filter!=='none'||cs.clipPath!=='none'||cs.perspective!=='none'||cs.animationName!=='none'||cs.writingMode!=='horizontal-tb'||cs.direction!=='ltr'||Number(cs.opacity)!==1||cs.backgroundImage!=='none'||cs.boxShadow!=='none'||cs.textShadow!=='none'||['hidden','clip','scroll','auto'].includes(cs.overflowX)||['hidden','clip','scroll','auto'].includes(cs.overflowY)||element!==table&&cs.position!=='static'&&!relativeCell)at('UNSUPPORTED_OBJECT','표 안의 숨김·변환·이미지 배경·효과는 아직 지원하지 않습니다.');
        if(['UL','OL','LI'].includes(element.tagName)&&(visibleColor(cs.backgroundColor)||element.tagName==='LI'&&cs.display!=='list-item'||element.tagName!=='LI'&&cs.display!=='block'))at('UNSUPPORTED_OBJECT','표 목록의 별도 배경이나 배치는 아직 지원하지 않습니다.');
        if(element.tagName==='DIV'){
          const cell=element.parentElement,cellStyle=getComputedStyle(cell);
          const range=document.createRange();range.selectNodeContents(element);
          const lines=new Set([...range.getClientRects()].filter(rect=>rect.width>0&&rect.height>0).map(rect=>Math.round(rect.top*2)));
          if(!['TD','TH'].includes(cell.tagName)||cell.children.length!==1||[...cell.childNodes].some(n=>n.nodeType===3&&n.textContent.trim())||cs.display!=='block'||visibleColor(cs.backgroundColor)||sides.some(side=>parseFloat(cs[`margin${side}`])!==0||parseFloat(cs[`padding${side}`])!==0)||cs.textAlign!==cellStyle.textAlign||cs.lineHeight!==cellStyle.lineHeight||cs.whiteSpace!==cellStyle.whiteSpace||lines.size!==1||!Number.isFinite(parseFloat(cs.lineHeight))||Math.abs(parseFloat(cs.height)-parseFloat(cs.lineHeight))>.1||Math.abs(element.getBoundingClientRect().width/renderScale-(cell.clientWidth-parseFloat(cellStyle.paddingLeft)-parseFloat(cellStyle.paddingRight)))>1.1)at('UNSUPPORTED_OBJECT','셀 안 블록은 여백이나 별도 배치가 없는 한 줄 문구만 지원합니다.');
        }
        if(['TD','TH'].includes(element.tagName)&&tableStyle.borderCollapse!=='collapse'&&sides.some(side=>parseFloat(cs[`border${side}Width`])>0)){at('UNSUPPORTED_OBJECT','셀 테두리가 있는 표는 border-collapse:collapse로 지정해 주세요.');return null;}
        if(!['TD','TH'].includes(element.tagName)&&sides.some(side=>parseFloat(cs[`border${side}Width`])>0)&&!(simpleRowRules&&element===ruledRows[0]))at('UNSUPPORTED_OBJECT','표 테두리는 각 셀에 지정해 주세요.');
        const highlightedRun=element.tagName==='SPAN'&&element.hasAttribute('data-pptx-highlight')&&/^rgb\(\s*\d+\s*,\s*\d+\s*,\s*\d+\s*\)$/.test(cs.backgroundColor);
        const validParagraph=paragraphBlock&&cs.display==='block'&&!visibleColor(cs.backgroundColor)&&sides.every(side=>parseFloat(cs[`margin${side}`])===0&&Number.isFinite(parseFloat(cs[`padding${side}`]))&&parseFloat(cs[`padding${side}`])>=0&&parseFloat(cs[`padding${side}`])<=20000)&&Number.isFinite(parseFloat(cs.textIndent))&&Math.abs(parseFloat(cs.textIndent))<=5000&&['left','right','center','justify','start','end'].includes(cs.textAlign);
        const validMarker=paragraphMarker&&cs.display==='inline-block'&&!visibleColor(cs.backgroundColor)&&sides.every(side=>parseFloat(cs[`padding${side}`])===0&&parseFloat(cs[`margin${side}`])===0)&&Number.isFinite(parseFloat(cs.width))&&parseFloat(cs.width)>=0&&parseFloat(cs.width)<=5000&&parseFloat(cs.textIndent)===0;
        const validPeriod=paragraphPeriod&&cs.display==='inline-block'&&parseFloat(cs.width)===0&&!visibleColor(cs.backgroundColor)&&sides.every(side=>parseFloat(cs[`padding${side}`])===0&&parseFloat(cs[`margin${side}`])===0);
        if(['SPAN','B','I','STRONG','EM','U','SMALL'].includes(element.tagName)&&!validParagraph&&!validMarker&&!validPeriod&&(visibleColor(cs.backgroundColor)&&!highlightedRun||sides.some(side=>parseFloat(cs[`padding${side}`])>0||parseFloat(cs[`margin${side}`])!==0)||cs.display!=='inline'&&!simpleCellBlocks(element.parentElement)))at('UNSUPPORTED_OBJECT','셀 안의 별도 배경·여백·블록 배치는 아직 지원하지 않습니다.');
        if(['COL','COLGROUP'].includes(element.tagName)&&visibleColor(cs.backgroundColor))at('UNSUPPORTED_OBJECT','열 배경은 셀 배경으로 지정해 주세요.');
        for(const pseudo of ['::before','::after']){const ps=getComputedStyle(element,pseudo);if(['none','normal'].includes(ps.content)||ps.display==='none'||ps.visibility==='hidden'||Number(ps.opacity)===0)continue;if(ps.content==='""'&&!visibleColor(ps.backgroundColor)&&ps.backgroundImage==='none'&&ps.borderImageSource==='none'&&!visibleOutline(ps)&&ps.boxShadow==='none'&&sides.every(side=>!parseFloat(ps[`border${side}Width`])||!visibleColor(ps[`border${side}Color`])))continue;let glyph='';try{glyph=JSON.parse(ps.content);}catch{}const arrow=['TD','TH'].includes(element.tagName)&&/^[→←↑↓❯❮]$/u.test(glyph)&&ps.position==='absolute'&&ps.display==='block'&&ps.transform==='none'&&ps.filter==='none'&&ps.clipPath==='none'&&ps.textShadow==='none'&&Number(ps.opacity)===1&&!visibleColor(ps.backgroundColor)&&ps.backgroundImage==='none'&&ps.borderImageSource==='none'&&!visibleOutline(ps)&&sides.every(side=>parseFloat(ps[`padding${side}`])===0&&parseFloat(ps[`border${side}Width`])===0);at('UNSUPPORTED_OBJECT',arrow?'표의 장식 화살표는 배경 그림에 보존합니다.':'표의 생성 콘텐츠를 명시적인 셀 문구로 넣어 주세요.');}
      }
      const occupied=Array.from({length:rows.length},()=>Array(50).fill(false)),starts=[];let columns=0;
      for(const [row,tr] of rows.entries()){
        if(getComputedStyle(tr).display!=='table-row'){at('UNSUPPORTED_OBJECT','표의 각 행은 실제 table-row여야 합니다.');return null;}
        let col=0;
        for(const cell of tr.cells){
          while(occupied[row][col])col++;
          const rowSpan=cell.rowSpan,colSpan=cell.colSpan;
          if(rowSpan<1||row+rowSpan>rows.length||colSpan<1||col+colSpan>50){at('UNSUPPORTED_OBJECT','병합 범위가 표 밖이거나 rowspan=0입니다.');return null;}
          for(let r=row;r<row+rowSpan;r++)for(let c=col;c<col+colSpan;c++){
            if(occupied[r][c]){at('UNSUPPORTED_OBJECT','표의 병합 범위가 겹칩니다.');return null;}occupied[r][c]=true;
          }
          starts.push({row,col,rowSpan,colSpan,cell});col+=colSpan;columns=Math.max(columns,col);
        }
      }
      if(!columns||rows.length*columns>2000||(tableCells+=rows.length*columns)>10000){at('INPUT_INVALID','표는 100행·50열·2000셀, 문서는 10000셀 이내여야 합니다.');return null;}
      if(occupied.some(row=>row.slice(0,columns).some(value=>!value))){at('UNSUPPORTED_OBJECT','시작 셀과 병합 범위가 전체 표 격자를 덮어야 합니다.');return null;}
      const rowBoxes=rows.map(boxOf),edges=new Map(),cells=[];let consistent=true;
      const boundary=(index,x)=>{if(index<=0||index>=columns)return;if(edges.has(index)&&Math.abs(edges.get(index)-x)>.05)consistent=false;else edges.set(index,x);};
      for(const {col,colSpan,cell} of starts){const bounds=boxOf(cell);boundary(col,bounds.x);boundary(col+colSpan,bounds.x+bounds.w);}
      let colIndex=0;
      for(const group of table.querySelectorAll('colgroup'))for(const col of group.children.length?[...group.children]:[group]){
        const bounds=boxOf(col);boundary(colIndex,bounds.x);colIndex+=col.span;boundary(colIndex,bounds.x+bounds.w);
      }
      if(colIndex>columns){at('UNSUPPORTED_OBJECT','명시 열에 대응하는 셀 또는 병합 범위가 없습니다.');return null;}
      const xCuts=Array.from({length:columns+1},(_,i)=>i===0?box.x:i===columns?box.x+box.w:edges.get(i)),yCuts=[box.y,...rowBoxes.slice(1).map(b=>b.y),box.y+box.h];
      if(!consistent||xCuts.some(x=>!Number.isFinite(x))){at('UNSUPPORTED_OBJECT','모든 행과 명시 열에서 표의 열 경계를 확정할 수 없습니다.');return null;}
      for(const {row,col,rowSpan,colSpan,cell} of starts){
          const cs=getComputedStyle(cell),bounds=boxOf(cell);
          const end=rowBoxes[row+rowSpan-1];
          if(cs.display!=='table-cell'||Math.abs(bounds.y-rowBoxes[row].y)>.05||Math.abs(bounds.y+bounds.h-end.y-end.h)>.05){at('UNSUPPORTED_OBJECT','표의 셀 경계를 하나의 격자로 확정할 수 없습니다.');return null;}
          const style=plainStyle(cs),generatedParagraphs=generatedCellParagraphs(cell),list=nativeCellList(cell);
          const listMeasure=list?measureNativeList(list,at):null;
          if(listMeasure){
            const cellRect=cell.getBoundingClientRect(),listRect=listMeasure.listRect;
            const left=(listRect.left-cellRect.left)/renderScale-parseFloat(cs.paddingLeft)-parseFloat(cs.borderLeftWidth)/2;
            const right=(cellRect.right-listRect.right)/renderScale-parseFloat(cs.paddingRight)-parseFloat(cs.borderRightWidth)/2;
            const top=(listRect.top-cellRect.top)/renderScale-parseFloat(cs.paddingTop)-parseFloat(cs.borderTopWidth)/2;
            if([left,right,top].some(value=>value<-.1))at('UNSUPPORTED_OBJECT','표 셀 밖으로 벗어난 목록은 아직 지원하지 않습니다.');
            for(const paragraph of listMeasure.paragraphs){paragraph.leftPx+=Math.max(0,left);paragraph.rightPx+=Math.max(0,right);}
            if(listMeasure.paragraphs.length)listMeasure.paragraphs[0].beforePx+=Math.max(0,top);
            const reserve=Math.max(0,...listMeasure.paragraphs.map(p=>p.bullet?-(p.leftPx+p.indentPx):0));
            if(reserve>style.padding.left+.1)at('UNSUPPORTED_OBJECT','표 셀의 글머리 위치를 표시할 여백이 부족합니다.');
            else if(reserve>0){style.padding.left-=reserve;for(const p of listMeasure.paragraphs)p.leftPx+=reserve;}
          }
          const paragraphs=generatedParagraphs?await Promise.all([...cell.children].map(async(e,index,all)=>{
            const parts=textRuns(e),placeholder=e.lastElementChild;let value=e.innerText;
            if(placeholder?.tagName==='BR'&&placeholder.hasAttribute('data-pptx-empty')&&value.endsWith('\n'))value=value.slice(0,-1);
            const items=parts.length?parts:[{text:'',style:plainStyle(getComputedStyle(e))}];
            return {element:e,parts,text:value,format:await paragraphFromDom(e,items,{first:index===0,last:index===all.length-1})};
          })):listMeasure?listMeasure.paragraphs.map(format=>({element:list,parts:format.runs,text:format.runs.map(part=>part.text).join(''),format})):null;
          const runs=paragraphs?paragraphs.flatMap(({element,parts},i)=>{const separator={text:'\n',style:parts[0]?.style??plainStyle(getComputedStyle(element))};return i?[separator,...parts]:parts;}):simpleCellBlocks(cell)?[...cell.children].flatMap((e,i)=>{const parts=textRuns(e);return i&&parts.length?[{text:'\n',style:parts[0].style},...parts]:parts;}):textRuns(cell);
          const text=paragraphs?paragraphs.map(p=>p.text).join('\n'):cell.innerText;
          if(generatedParagraphs&&!diagnostics.some(d=>d.code==='PARAGRAPH_SPACING_APPROXIMATED'&&d.slideId===id&&d.nodeId===table.dataset.sourceId))diagnostics.push({code:'PARAGRAPH_SPACING_APPROXIMATED',reasonKey:'HTML_PPTX_PARAGRAPH_LAYOUT_APPROXIMATED',severity:'warning',slideId:id,nodeId:table.dataset.sourceId,sourceRef:{slideId:id,elementId:table.dataset.sourceId},message:'표 문단의 들여쓰기와 간격은 PPT로 다시 저장할 때 일부 달라질 수 있습니다.'});
          for(const side of ['top','right','bottom','left']){
            const encoded=cell.getAttribute(`data-pptx-inset-${side}`);if(encoded===null)continue;
            const sideName=side[0].toUpperCase()+side.slice(1),inset=Number(encoded),borderWidth=parseFloat(cs[`border${sideName}Width`]);
            const original=/^(\d+(?:\.\d+)?) #[a-f\d]{6}$/i.exec(cell.getAttribute(`data-pptx-native-border-${side}`)??'');
            if(borderWidth===0&&cs[`border${sideName}Style`]==='none'&&original&&Number(original[1])>0&&Number(original[1])<=2112&&Number.isFinite(inset)&&inset>=0&&inset<=Math.max(1,Math.floor(Number(original[1])))/2)continue;
            if(!Number.isFinite(inset)||inset<0||inset>borderWidth/2){at('INPUT_INVALID','표 셀의 테두리 보정 값이 잘못되었습니다.');continue;}
            style.padding[side]+=inset;
          }
          if(!list&&['normal','nowrap'].includes(cs.whiteSpace)&&[...cell.querySelectorAll('*')].every(e=>['normal','nowrap'].includes(getComputedStyle(e).whiteSpace))){
            for(let i=0;i<runs.length;i++)if(runs[i].text==='\n'){
              if(i>0)runs[i-1].text=runs[i-1].text.replace(/ +$/,'');
              if(i+1<runs.length)runs[i+1].text=runs[i+1].text.replace(/^ +/,'');
            }
          }
          style.align=({start:'left',end:'right'})[style.align]??style.align;style.valign=({top:'top',middle:'mid',bottom:'bottom'})[cs.verticalAlign];
          if(!style.valign)at('UNSUPPORTED_OBJECT','셀 세로 정렬은 top·middle·bottom만 지원합니다.');
          if(runs.map(r=>r.text).join('')!==text)at('UNSUPPORTED_OBJECT','현재 셀 문구와 텍스트 조각의 공백·줄바꿈을 일치시킬 수 없습니다.');
          let translucent=false;
          for(let ancestor=cell;ancestor&&table.contains(ancestor);ancestor=ancestor.parentElement){
            const color=getComputedStyle(ancestor).backgroundColor;if(!visibleColor(color))continue;
            if(translucent){at('UNSUPPORTED_OBJECT','겹친 표 배경의 반투명 합성은 아직 지원하지 않습니다.');break;}
            style.fill=color;const rgb=color.match(/^rgba?\(([^)]+)\)$/),alpha=rgb?Number(rgb[1].split(/[, /]+/)[3]??1):1;
            if(alpha>=1)break;translucent=true;
          }
          style.borders={};for(const [name,side] of [['top','Top'],['right','Right'],['bottom','Bottom'],['left','Left']]){
            const borderSource=simpleRowRules&&cell.parentElement===ruledRows[0]&&['Top','Bottom'].includes(side)?getComputedStyle(ruledRows[0]):cs;
            let width=parseFloat(borderSource[`border${side}Width`])||0,color=borderSource[`border${side}Color`];const borderStyle=borderSource[`border${side}Style`];
            if(!['none','solid'].includes(borderStyle))at('UNSUPPORTED_OBJECT','셀 테두리는 단색 실선만 지원합니다.');
            const encoded=cell.getAttribute(`data-pptx-native-border-${name}`);
            if(encoded!==null){
              const match=/^(\d+(?:\.\d+)?) (#[a-f\d]{6})$/i.exec(encoded),original=Number(match?.[1]);
              if(!match||!Number.isFinite(original)||original<=0||original>2112)at('INPUT_INVALID','표 원본 테두리 정보가 잘못되었습니다.');
              else if(borderStyle==='solid'){
                const authored=cell.style[`border${side}Width`],authoredPx=/^(?:\d+(?:\.\d+)?|\.\d+)px$/i.test(authored)?Number.parseFloat(authored):NaN;
                if(borderSource===cs&&Number.isFinite(authoredPx)&&Math.abs(authoredPx-original)<.00001&&inlineBorderWidthWins(cell,name))width=original;
                const actual=/^rgba\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*([\d.]+)\s*\)$/.exec(color),expected=[1,3,5].map(i=>parseInt(match[2].slice(i,i+2),16));
                if(original>=.25&&original<=.5&&actual&&expected.every((value,i)=>Number(actual[i+1])===value)&&Math.abs(Number(actual[4])-.5)<.00001)color=match[2].toLowerCase();
              }
            }
            style.borders[name]={color,width,style:width?'solid':'none'};
          }
          for(const family of new Set([style.fontFamily,...runs.map(r=>r.style.fontFamily)]))if(!await fontAvailable(family))at('FONT_UNAVAILABLE',`표 글꼴을 사용할 수 없습니다: ${family}`);
          const latinLineBreak=paragraphs?undefined:await latinBreakFromDom(cell,text);
          cells.push({row,col,rowSpan,colSpan,text,runs,...(paragraphs?{paragraphs:paragraphs.map(p=>p.format)}:{}),...(latinLineBreak!==undefined?{latinLineBreak}:{}),style});
      }
      let rowHeightsCssPx=yCuts.slice(1).map((v,i)=>round(v-yCuts[i]));
      // The browser can redistribute percentage row heights to meet its own
      // minimum content sizes even when the table's total height is unchanged.
      // Restore the original grid only while the rendered table is untouched.
      if(editable&&!inaccessibleRules&&!customFontFace&&table.hasAttribute('data-pptx-table-grid'))try{
        const saved=JSON.parse(table.getAttribute('data-pptx-table-grid'));
        const valid=saved?.version===1&&Number.isFinite(saved.width)&&Number.isFinite(saved.height)&&Array.isArray(saved.rows)&&saved.rows.length===rows.length&&saved.rows.every(value=>Number.isFinite(value)&&value>0)&&/^[a-f0-9]{64}$/.test(saved.fingerprint??'')&&Math.abs(saved.width-box.w)<=.05&&Math.abs(saved.height-box.h)<=.05&&Math.abs(saved.rows.reduce((a,b)=>a+b,0)-box.h)<=.05;
        const ancestors=[];for(let parent=table.parentElement;parent;parent=parent.parentElement)ancestors.push(parent);
        const affected=ancestors.some(element=>!generatedAncestorInline(element))||tableRules.some(selector=>{
          const pseudo=/::[a-z-]+|:(?:before|after|first-line|first-letter)\b/i.test(selector);
          const target=pseudo?selector.replace(/::[a-z-]+(?:\([^)]*\))?|:(?:before|after|first-line|first-letter)\b/gi,'').trim():selector;
          if(!target)return true;
          try{return [table,...table.querySelectorAll('*'),...(pseudo?ancestors:[])].some(element=>element.matches(target));}catch{return true;}
        })||ancestorRules.some(selector=>{try{return ancestors.some(element=>element.matches(selector));}catch{return true;}});
        if(valid&&!affected){
          const copy=table.cloneNode(true);for(const element of copy.querySelectorAll('[data-source-path]'))element.removeAttribute('data-source-path');
          const grid={version:saved.version,width:saved.width,height:saved.height,rows:saved.rows};
          const bytes=new TextEncoder().encode(`${JSON.stringify(grid)}\n${table.getAttribute('style')}\n${copy.innerHTML}`),digest=await crypto.subtle.digest('SHA-256',bytes);
          const actual=[...new Uint8Array(digest)].map(value=>value.toString(16).padStart(2,'0')).join('');
          if(actual===saved.fingerprint)rowHeightsCssPx=saved.rows;
        }
      }catch{/* Unverifiable metadata never overrides the visible table. */}
      return {rows:rows.length,columns,columnWidthsCssPx:xCuts.slice(1).map((v,i)=>round(v-xCuts[i])),rowHeightsCssPx,cells};
    };
    const initialLayout=elements.map(boxOf);
    const lineMetrics=(el,ownListOnly=false)=>{
      const walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT);const chars=[];let tn;
      while((tn=walker.nextNode())) {
        if(tn.parentElement.closest('svg')||ownListOnly&&tn.parentElement.closest('li')!==el)continue;
        for(let i=0;i<tn.length;i++){
          const range=document.createRange();range.setStart(tn,i);range.setEnd(tn,i+1);
          const r=range.getBoundingClientRect(),char=tn.data[i];
          if(r.height>0&&r.width>0&&char!=='\n'&&char!=='\r')chars.push({text:char,x:round((r.x-rr.x)/renderScale),y:round((r.y-rr.y)/renderScale),w:round(r.width/renderScale),h:round(r.height/renderScale)});
        }
      }
      const lines=[];
      for(const c of chars){let line=lines.find(l=>Math.abs(l.y-c.y)<.5);if(!line){line={text:'',x:c.x,y:c.y,w:0,h:c.h};lines.push(line);}line.text+=c.text;line.w=round(Math.max(line.x+line.w,c.x+c.w)-Math.min(line.x,c.x));line.x=Math.min(line.x,c.x);line.h=Math.max(line.h,c.h);}
      const marker=document.createElement('span');marker.style.cssText='display:inline-block;width:0;height:0;vertical-align:baseline;padding:0;border:0;margin:0';el.prepend(marker);
      const baseline=round((marker.getBoundingClientRect().top-rr.y)/renderScale);marker.remove();
      return {lines,baseline,baselineMethod:'zero-size inline baseline marker',lineAdvance:lines.length>1?round(lines[1].y-lines[0].y):null};
    };
    const directBaseline=(value,st,rect)=>{
      const probe=document.createElement('span');probe.style.cssText='all:initial!important;position:fixed!important;top:0!important;left:0!important;visibility:hidden!important;display:inline-block!important;white-space:pre!important';
      for(const key of ['font-family','font-size','font-weight','font-style','font-stretch','line-height','letter-spacing','word-spacing'])probe.style.setProperty(key,st.getPropertyValue(key),'important');
      const text=document.createTextNode(value),marker=document.createElement('span');marker.style.cssText='all:initial!important;display:inline-block!important;width:0!important;height:0!important;vertical-align:baseline!important';probe.append(text,marker);document.body.append(probe);
      const range=document.createRange();range.selectNode(text);const result=round((rect.top-rr.top)/renderScale+marker.getBoundingClientRect().top-range.getBoundingClientRect().top);probe.remove();return result;
    };
    for(const [index,el] of elements.entries()) {
      if(['STYLE','SCRIPT','LINK','META','BR'].includes(el.tagName)||el.parentElement?.closest('svg')||el.closest('svg')&&el.tagName.toLowerCase()!=='svg')continue;
      if(el.closest('table')&&el.closest('table')!==el)continue;
      if(el.closest('figure[data-chart-id]')&&el.closest('figure[data-chart-id]')!==el)continue;
      const st=getComputedStyle(el);if(st.display==='none'||st.visibility==='hidden'||hiddenByOpacity(el))continue;
      const sourceId=declared?el.dataset.sourceId:null;
      const nodeId=sourceId||el.id||`node-${index+1}`,sourceRef={slideId:id,...(sourceId?{elementId:sourceId}:{path:el.dataset.sourcePath??`node[${index}]`})};
      const at=(code,msg)=>issue(code,msg,id,nodeId,sourceRef);
      const warnBulletLayout=()=>diagnostics.push({code:'PARAGRAPH_SPACING_APPROXIMATED',reasonKey:'HTML_PPTX_BULLET_LAYOUT_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'브라우저와 PowerPoint의 글머리 모양·크기·위치가 다를 수 있습니다. PPT에서 확인해 주세요.'});
      if(el.hasAttribute('data-placeholder-marker'))diagnostics.push({code:'SOURCE_PLACEHOLDER_PRESENT',severity:'warning',slideId:id,nodeId,sourceRef,message:'이 HTML에는 원본에서 변환하지 못한 객체의 표시가 있습니다. 다시 만든 PPT에는 상세 설명이 포함되지 않으므로 원본과 비교해 보완해 주세요.'});
      if(el.hasAttribute('data-duotone-baked'))diagnostics.push({code:'PPTX_IMAGE_DUOTONE_BAKED',severity:'warning',slideId:id,nodeId,sourceRef,message:'듀오톤 색상 효과를 그림에 적용했습니다. 효과를 별도 설정으로 편집할 수 없습니다.'});
      if(el.hasAttribute('data-snip-background'))diagnostics.push({code:'PPTX_SHAPE_IMAGE_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'잘린 모서리 배경은 그림이며 글자는 별도로 편집할 수 있습니다.'});
      if(el.hasAttribute('data-pptx-outer-shadow')&&st.boxShadow!=='none')diagnostics.push({code:'PPTX_SHADOW_OMITTED',reasonKey:'HTML_PPTX_SHADOW_OMITTED',severity:'warning',slideId:id,nodeId,sourceRef,message:'HTML의 바깥 그림자는 PPT로 다시 저장할 때 빠집니다.'});
      if(el.hasAttribute('data-preset-vector'))diagnostics.push({code:'PPTX_SHAPE_IMAGE_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'HTML에서는 SVG 도형을 편집할 수 있지만, 다시 만든 PPT에서는 그림으로 저장되어 개별 편집할 수 없습니다.'});
      if(el.dataset.kind==='text'&&el.querySelector('[data-pptx-paragraph]'))diagnostics.push({code:'PARAGRAPH_SPACING_APPROXIMATED',reasonKey:'HTML_PPTX_PARAGRAPH_LAYOUT_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'HTML의 문단별 간격과 정렬은 PPT로 다시 저장할 때 일부 달라질 수 있습니다.'});
      if(['CANVAS','IFRAME','VIDEO','AUDIO','OBJECT','EMBED'].includes(el.tagName)){at('UNSUPPORTED_OBJECT',`${el.tagName} 객체는 지원하지 않습니다.`);continue;}
      if(profile!=='project-data-v1'&&((el!==root&&st.transform!=='none')||st.filter!=='none'||st.perspective!=='none'||st.clipPath!=='none'||st.animationName!=='none'))at('UNSUPPORTED_OBJECT','객체의 CSS 변환·필터·클리핑·애니메이션을 지원하지 않습니다.');
      if(st.boxShadow!=='none'&&!el.hasAttribute('data-pptx-outer-shadow'))at('UNSUPPORTED_OBJECT','CSS 상자 그림자는 아직 보존할 수 없습니다.');
      // A rotated SVG image using lighten has a separately verified raster
      // fallback. Other blend and mask effects must not silently disappear.
      const svgChild=el.children.length===1&&el.firstElementChild?.localName==='svg'?el.firstElementChild:null;
      const svgImage=svgChild?.children.length===1&&svgChild.firstElementChild?.localName==='image'?svgChild.firstElementChild:null;
      const imageMatrix=svgImage?.getCTM();
      const svgBlend=st.mixBlendMode==='lighten'&&svgImage&&imageMatrix&&(Math.abs(imageMatrix.b)>1e-6||Math.abs(imageMatrix.c)>1e-6)&&!visibleColor(st.backgroundColor)&&st.backgroundImage==='none'&&!['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`border${side}Width`])>0)&&![...el.childNodes].some(node=>node.nodeType===Node.TEXT_NODE&&node.data.trim());
      if(st.mixBlendMode!=='normal'&&!svgBlend||st.maskImage&&st.maskImage!=='none'||st.webkitMaskImage&&st.webkitMaskImage!=='none'||st.backdropFilter&&st.backdropFilter!=='none'||st.webkitBackdropFilter&&st.webkitBackdropFilter!=='none'||st.backgroundBlendMode.split(',').some(value=>value.trim()!=='normal'))at('UNSUPPORTED_OBJECT','CSS 마스크 또는 합성 효과는 아직 보존할 수 없습니다.');
      // CSS applies opacity after composing direct text with the element's paint.
      // Separate PPT text and fill/outline alpha cannot reproduce that overlap.
      const paintedDirectText=[...el.childNodes].some(child=>child.nodeType===Node.TEXT_NODE&&child.data.trim())&&
        (visibleColor(st.backgroundColor)||st.backgroundImage!=='none'||visibleOutline(st)||
         ['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`border${side}Width`])>0&&!['none','hidden'].includes(st[`border${side}Style`])&&visibleColor(st[`border${side}Color`])));
      if(Number(st.opacity)<1&&(el.children.length||paintedDirectText))at('UNSUPPORTED_OBJECT','글자와 배경을 함께 합성하는 투명도는 지원하지 않습니다.');
      if(st.backgroundClip==='text')at('UNSUPPORTED_OBJECT','글자 윤곽으로 자르는 배경은 지원하지 않습니다.');
      for(const pseudo of ['::before','::after']){
        const ps=getComputedStyle(el,pseudo);if(['none','normal'].includes(ps.content)||ps.display==='none'||ps.visibility==='hidden'||Number(ps.opacity)===0)continue;
        if(el===root&&rootDecorationPaths.includes(root.dataset.sourcePath))continue;
        if(ps.content==='""'){
          const sides=['Top','Right','Bottom','Left'],hasPaint=visibleColor(ps.backgroundColor)||ps.backgroundImage!=='none'||ps.borderImageSource!=='none'||visibleOutline(ps)||ps.boxShadow!=='none'||sides.some(side=>parseFloat(ps[`border${side}Width`])>0&&visibleColor(ps[`border${side}Color`]));
          if(!hasPaint)continue;
          const ancestors=[];for(let parent=el;parent&&parent!==root.parentElement;parent=parent.parentElement)ancestors.push(parent);
          const borders=sides.map(side=>({side,width:parseFloat(ps[`border${side}Width`])||0,color:ps[`border${side}Color`],style:ps[`border${side}Style`]})),visible=borders.filter(border=>border.width>0&&visibleColor(border.color));
          const corners=['TopLeft','TopRight','BottomRight','BottomLeft'].map(corner=>ps[`border${corner}Radius`]),square=corners.every(radius=>parseFloat(radius)===0);
          const rectangle=square&&visibleColor(ps.backgroundColor)&&borders.every(border=>border.width===0);
          const ellipse=corners.every(radius=>radius==='50%')&&borders[0].width>0&&borders[0].style==='solid'&&visibleColor(borders[0].color)&&borders.every(border=>border.width===borders[0].width&&border.color===borders[0].color&&border.style===borders[0].style)&&(!visibleColor(ps.backgroundColor)||ps.backgroundClip==='border-box');
          const edge=square&&!visibleColor(ps.backgroundColor)&&visible.length===1&&visible[0].style==='solid'&&borders.every(border=>border===visible[0]||border.width===0)?visible[0]:null;
          const supported=!declared&&ps.position==='absolute'&&ps.display==='block'&&ps.transform==='none'&&ps.filter==='none'&&ps.clipPath==='none'&&ps.mixBlendMode==='normal'&&ps.boxShadow==='none'&&ps.backgroundImage==='none'&&ps.borderImageSource==='none'&&!visibleOutline(ps)&&['auto','0'].includes(ps.zIndex)&&Number(ps.opacity)===1&&(rectangle||ellipse||edge)&&sides.every(side=>parseFloat(ps[`padding${side}`])===0&&parseFloat(ps[`margin${side}`])===0)&&ancestors.every(parent=>Number(getComputedStyle(parent).opacity)===1);
          if(!supported){at('UNSUPPORTED_OBJECT',`CSS ${pseudo} 장식을 편집 가능한 도형으로 표현할 수 없습니다.`);continue;}
          const probe=document.createElement('span');probe.style.cssText='all:initial!important;position:absolute!important;display:block!important;pointer-events:none!important';
          for(const prop of ['top','right','bottom','left','width','height','box-sizing',...sides.flatMap(side=>[`border-${side.toLowerCase()}-width`,`border-${side.toLowerCase()}-style`])])probe.style.setProperty(prop,ps.getPropertyValue(prop),'important');
          el.append(probe);const rect=probe.getBoundingClientRect(),containingBlock=probe.offsetParent;let box={x:round((rect.x-rr.x)/renderScale),y:round((rect.y-rr.y)/renderScale),w:round(rect.width/renderScale),h:round(rect.height/renderScale)};probe.remove();
          // The slide itself clips native shapes. For nested rectangular clips,
          // capture only the isolated decoration on a transparent surface.
          const clip={left:rect.left,top:rect.top,right:rect.right,bottom:rect.bottom};let unsafeClip=false;
          if(!containingBlock||containingBlock!==root&&!root.contains(containingBlock)){at('UNSUPPORTED_OBJECT',`CSS ${pseudo}의 기준 위치를 확인할 수 없습니다.`);continue;}
          for(let parent=containingBlock;parent&&parent!==root;parent=parent.parentElement){
            const cs=getComputedStyle(parent),r=parent.getBoundingClientRect(),x=['hidden','clip','scroll','auto'].includes(cs.overflowX),y=['hidden','clip','scroll','auto'].includes(cs.overflowY);
            if(x){clip.left=Math.max(clip.left,r.left+parseFloat(cs.borderLeftWidth)*renderScale);clip.right=Math.min(clip.right,r.right-parseFloat(cs.borderRightWidth)*renderScale);}
            if(y){clip.top=Math.max(clip.top,r.top+parseFloat(cs.borderTopWidth)*renderScale);clip.bottom=Math.min(clip.bottom,r.bottom-parseFloat(cs.borderBottomWidth)*renderScale);}
            if((x||y)&&['TopLeft','TopRight','BottomRight','BottomLeft'].some(corner=>parseFloat(cs[`border${corner}Radius`])!==0))unsafeClip=true;
          }
          const clipped=clip.left>rect.left+.05||clip.top>rect.top+.05||clip.right<rect.right-.05||clip.bottom<rect.bottom-.05;
          if(box.w<=0||box.h<=0||ellipse&&(box.w<=borders[0].width||box.h<=borders[0].width)||clipped&&(!ellipse||unsafeClip)){at('UNSUPPORTED_OBJECT',`CSS ${pseudo} 장식의 크기나 잘린 영역을 표현할 수 없습니다.`);continue;}
          if(clip.right<=clip.left||clip.bottom<=clip.top)continue;
          if(edge)box=edge.side==='Top'?{x:box.x,y:box.y,w:box.w,h:edge.width}:edge.side==='Right'?{x:box.x+box.w-edge.width,y:box.y,w:edge.width,h:box.h}:edge.side==='Bottom'?{x:box.x,y:box.y+box.h-edge.width,w:box.w,h:edge.width}:{x:box.x,y:box.y,w:edge.width,h:box.h};
          const stacking=[];for(let parent=el;parent&&parent!==root;parent=parent.parentElement){const cs=getComputedStyle(parent),container=parent.parentElement&&getComputedStyle(parent.parentElement);if(cs.zIndex!=='auto'&&(cs.position!=='static'||/^(inline-)?(grid|flex)$/.test(container?.display)))stacking.push(Number(cs.zIndex));}
          if(stacking.length>1){at('UNSUPPORTED_OBJECT','중첩된 CSS 겹침 문맥은 지원하지 않습니다.');continue;}
          const pseudoId=`${nodeId}::generated-${pseudo.slice(2)}`;if(seen.has(pseudoId)){at('INPUT_INVALID','중복 객체 ID입니다.');continue;}seen.add(pseudoId);
          let lastOrder=domOrder.get(el),lastFlow=-1,firstPositioned=Infinity;const walker=document.createTreeWalker(el,NodeFilter.SHOW_ELEMENT|NodeFilter.SHOW_TEXT);
          const overlaps=r=>r.width>0&&r.height>0&&r.left<clip.right&&r.right>clip.left&&r.top<clip.bottom&&r.bottom>clip.top;
          while(walker.nextNode()){
            const current=walker.currentNode,index=domOrder.get(current);lastOrder=index??lastOrder;if(pseudo!=='::before'||index===undefined)continue;
            const child=current.nodeType===3?current.parentElement:current,cs=getComputedStyle(child);
            if(cs.display==='none'||cs.visibility!=='visible'||hiddenByOpacity(child))continue;
            let painted=false;
            if(current.nodeType===3){if(current.data.trim()){const range=document.createRange();range.selectNode(current);painted=[...range.getClientRects()].some(overlaps);}}
            else{painted=(visibleColor(cs.backgroundColor)||cs.backgroundImage!=='none'||['IMG','SVG','TABLE','HR'].includes(child.tagName.toUpperCase())||['Top','Right','Bottom','Left'].some(side=>parseFloat(cs[`border${side}Width`])>0&&visibleColor(cs[`border${side}Color`])))&&overlaps(child.getBoundingClientRect());}
            if(!painted)continue;
            let positioned=false;for(let parent=child;parent&&parent!==el;parent=parent.parentElement){const style=getComputedStyle(parent);if(style.position!=='static'||Number(style.opacity)<1||style.zIndex!=='auto'||style.transform!=='none'||style.filter!=='none'||style.isolation==='isolate'||/(?:paint|layout)/.test(style.contain)||style.willChange!=='auto'){positioned=true;break;}}
            if(positioned)firstPositioned=Math.min(firstPositioned,index);else lastFlow=Math.max(lastFlow,index);
          }
          if(pseudo==='::before'&&lastFlow>=firstPositioned){at('UNSUPPORTED_OBJECT','겹친 CSS 생성 장식과 자식의 그리기 순서를 보존할 수 없습니다.');continue;}
          orderKeys.set(pseudoId,pseudo==='::before'?Math.max(domOrder.get(el)+.25,lastFlow+.5):lastOrder+.5);
          const pseudoStyle={fill:edge?edge.color:ps.backgroundColor,backgroundImage:'none',stroke:ellipse?borders[0].color:'transparent',strokeWidth:ellipse?borders[0].width:0,...(ellipse?{shape:'ellipse'}:{}),radius:0,opacity:1,cssZIndex:stacking.at(-1)??0};
          if(clipped){
            const visibleBox={x:round((clip.left-rr.x)/renderScale),y:round((clip.top-rr.y)/renderScale),w:round((clip.right-clip.left)/renderScale),h:round((clip.bottom-clip.top)/renderScale)};
            nodes.push({id:pseudoId,kind:'image',boxCssPx:visibleBox,zOrder:order++,content:{assetId:'pending-decoration',artworkOnly:true,decorationCapture:{kind:'clipped-ellipse',pseudo,outerBox:box}},style:{opacity:1,cssZIndex:pseudoStyle.cssZIndex},sourceRef,parentId:null});objects.push({nodeId:pseudoId,kind:'image',boxCssPx:visibleBox});
            diagnostics.push({code:'PPTX_SHAPE_IMAGE_APPROXIMATED',reasonKey:'HTML_DECORATION_IMAGE_FALLBACK',severity:'warning',slideId:id,nodeId:pseudoId,sourceRef,message:'잘린 원형 장식을 그림으로 보존해 개별 도형으로 편집할 수 없습니다.'});
          }else{nodes.push({id:pseudoId,kind:'shape',boxCssPx:box,zOrder:order++,content:{},style:pseudoStyle,sourceRef,parentId:null});objects.push({nodeId:pseudoId,kind:'shape',boxCssPx:box});}continue;
        }
        let glyph='';try{glyph=JSON.parse(ps.content);}catch{}
        if(pseudo==='::before'&&simpleListBefore(el)&&[...textOwners].some(owner=>['UL','OL'].includes(owner.tagName)&&owner.contains(el)))continue;
        const supported=!declared&&!el.closest('table')&&typeof glyph==='string'&&/^[→←↑↓❯❮]$/u.test(glyph)&&ps.position==='absolute'&&ps.display==='block'&&ps.transform==='none'&&ps.filter==='none'&&ps.clipPath==='none'&&ps.mixBlendMode==='normal'&&ps.textShadow==='none'&&Number(ps.opacity)===1&&!visibleColor(ps.backgroundColor)&&ps.backgroundImage==='none'&&ps.borderImageSource==='none'&&!visibleOutline(ps)&&['Top','Right','Bottom','Left'].every(side=>parseFloat(ps[`padding${side}`])===0&&parseFloat(ps[`border${side}Width`])===0&&parseFloat(ps[`margin${side}`])===0);
        if(!supported){at('UNSUPPORTED_OBJECT',`CSS ${pseudo}의 생성 콘텐츠는 명시적인 HTML 요소로 넣어 주세요.`);continue;}
        const probe=document.createElement('span');probe.textContent=glyph;probe.style.cssText='all:initial!important;position:absolute!important;display:block!important;pointer-events:none!important';
        for(const prop of ['top','left','width','height','font-family','font-size','font-weight','font-style','font-stretch','line-height','letter-spacing','word-spacing','white-space','text-align','color'])probe.style.setProperty(prop,ps.getPropertyValue(prop),'important');
        el.append(probe);const rect=probe.getBoundingClientRect(),box={x:round((rect.x-rr.x)/renderScale),y:round((rect.y-rr.y)/renderScale),w:round(rect.width/renderScale),h:round(rect.height/renderScale)},baseline=directBaseline(glyph,ps,rect);probe.remove();
        if(box.w<=0||box.h<=0){at('UNSUPPORTED_OBJECT',`CSS ${pseudo}의 표시 위치를 확인할 수 없습니다.`);continue;}
        const pseudoId=`${nodeId}::generated-${pseudo.slice(2)}`,fontStyle={fontFamily:familyName(ps.fontFamily),fontSize:parseFloat(ps.fontSize),fontWeight:Number(ps.fontWeight)||400,fontStyle:ps.fontStyle,...(ps.fontKerning==='none'?{disableKerning:true}:{}),color:ps.color,textDecoration:ps.textDecorationLine,letterSpacing:ps.letterSpacing};
        if(seen.has(pseudoId)){at('INPUT_INVALID','중복 객체 ID입니다.');continue;}seen.add(pseudoId);if(!await fontAvailable(fontStyle.fontFamily))at('FONT_UNAVAILABLE',`글꼴을 사용할 수 없습니다: ${fontStyle.fontFamily}`);
        const pseudoStyle={...fontStyle,align:'left',lineHeight:ps.lineHeight,whiteSpace:ps.whiteSpace,opacity:1,padding:{top:0,right:0,bottom:0,left:0},cssZIndex:0};
        const afterOrder=Math.max(domOrder.get(el),...[...el.querySelectorAll('*')].map(child=>domOrder.get(child)??0));orderKeys.set(pseudoId,afterOrder+.5);
        nodes.push({id:pseudoId,kind:'text',boxCssPx:box,zOrder:order++,content:{text:glyph,runs:[{text:glyph,style:fontStyle}]},style:pseudoStyle,sourceRef,parentId:null});objects.push({nodeId:pseudoId,kind:'text',boxCssPx:box,lines:[{text:glyph,...box}],baseline,baselineMethod:'font-matched zero-size baseline probe',lineAdvance:null});
      }
      let kind=declared?el.dataset.kind:null;
      const chart=el.tagName==='FIGURE'?charts.find(c=>c.id===el.dataset.chartId):null;
      if(chart&&!declared)kind='chart';
      let box=boxOf(el);
      if(editable){
        if(!['text','shape','line','image','group','table','chart'].includes(kind)||['table','chart'].includes(kind)&&profile!=='editable-slides-v2'){at('UNSUPPORTED_OBJECT','지원하지 않는 편집 객체입니다.');continue;}
        const vectorSvg=kind==='image'&&el.tagName.toLowerCase()==='svg'&&el.hasAttribute('data-preset-vector');
        if(!['text','table','chart'].includes(kind)&&(el.textContent.trim()||kind!=='line'&&!vectorSvg&&el.children.length))at('UNSUPPORTED_OBJECT','이 객체 안에 추가된 콘텐츠를 편집 가능한 객체로 읽을 수 없습니다.');
        if(kind==='text'&&[...el.querySelectorAll('*')].some(c=>!['SPAN','BR','B','I','STRONG','EM','U'].includes(c.tagName)))at('UNSUPPORTED_OBJECT','글자 객체 안의 비텍스트 콘텐츠는 지원하지 않습니다.');
        const fields={x:'left',y:'top',w:'width',h:'height'},authored={};
        // CSSOM stringifies numeric values to fewer significant digits. Read
        // current inline px literals, and independently compare visible bounds.
        const literals=new Map([...el.getAttribute('style').matchAll(/(?:^|;)\s*(left|top|width|height)\s*:\s*(-?(?:\d+\.?\d*|\.\d+)px)\s*(?:!important\s*)?(?=;|$)/gi)].map(m=>[m[1].toLowerCase(),m[2]]));
        for(const [key,prop] of Object.entries(fields)){
          const value=literals.get(prop)??el.style.getPropertyValue(prop);
          if(!/^-?(?:\d+\.?\d*|\.\d+)px$/.test(value)){at('INPUT_INVALID','편집 객체의 논리 좌표는 px 값이어야 합니다.');continue;}
          authored[key]=parseFloat(value);
          if(Math.abs(authored[key]-box[key])>.05){
            if(kind==='table'&&key==='h'&&box.h>authored.h){
              // HTML tables can grow beyond their declared minimum height to
              // fit text, just like PowerPoint tables. Export the visible grid.
              authored.h=box.h;
              diagnostics.push({code:'TABLE_HEIGHT_EXPANDED',severity:'warning',slideId:id,nodeId,sourceRef,message:'표가 셀 내용에 맞춰 늘어나 표시된 높이로 저장됩니다. 원본과 비교해 주세요.'});
            }else at('UNSUPPORTED_OBJECT','현재 표시 배치와 객체의 논리 좌표가 다릅니다.');
          }
        }
        if(st.position!=='absolute'||el.parentElement!==root)at('UNSUPPORTED_OBJECT','편집 객체는 장표에 직접 배치되어야 합니다.');
        box=authored;
      }
      if((box.w<=0||box.h<=0)&&!(editable&&kind==='line'))continue;
      const isSvg=el.tagName.toLowerCase()==='svg';
      const children=[...el.children].filter(c=>!['BR','STYLE'].includes(c.tagName));
      const nativeList=!declared&&['UL','OL'].includes(el.tagName)&&children.length>0&&children.every(c=>c.tagName==='LI');
      const nativeParagraphGroup=!declared&&el!==root&&children.length>1&&!([...el.childNodes].some(n=>n.nodeType===3&&n.textContent.trim()))&&children.every(c=>c.tagName==='P'&&!c.querySelector('p,div,ul,ol,table')&&!visibleColor(getComputedStyle(c).backgroundColor)&&['Top','Right','Bottom','Left'].every(side=>parseFloat(getComputedStyle(c)[`border${side}Width`])===0));
      const containsBlock=children.some(c=>!['inline','inline-block','contents'].includes(getComputedStyle(c).display));
      const paragraphLines=!declared&&el.tagName==='P'&&children.length>1&&children.every(c=>c.tagName==='SPAN'&&getComputedStyle(c).display==='block'&&getComputedStyle(c).lineHeight===st.lineHeight&&getComputedStyle(c).fontSize===st.fontSize&&!visibleColor(getComputedStyle(c).backgroundColor)&&getComputedStyle(c).position==='static'&&!c.querySelector('br'))&&![...el.childNodes].some(n=>n.nodeType===3&&n.textContent.trim());
      let text=declared?el.textContent:el.querySelector('svg')?textRuns(el).map(run=>run.text).join(''):el.innerText;
      const hasText=typeof text==='string'&&text.trim().length>0;
      const inlineParent=[...textOwners].some(owner=>owner.contains(el));
      if(!declared&&(el===root||inlineParent)&&['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`border${side}Width`])>0&&visibleColor(st[`border${side}Color`])))at('UNSUPPORTED_OBJECT','장표 루트 또는 글자 조각의 테두리는 별도 요소로 지정해 주세요.');
      const direct=[];
      if(hasText&&containsBlock&&!inlineParent&&[...el.childNodes].some(n=>n.nodeType===3&&n.textContent.trim())){
        let visible;
        for(let clip=el;clip;clip=clip.parentElement){
          const cs=getComputedStyle(clip),axes=[cs.overflowX,cs.overflowY],restricted=axes.map(v=>['hidden','clip','scroll','auto'].includes(v));
          if(restricted.some(Boolean)){
            visible??=[el,...el.querySelectorAll('*')].filter(e=>{const s=getComputedStyle(e);return s.display!=='none'&&s.visibility==='visible'&&!hiddenByOpacity(e);});
            const bounds=clip.getBoundingClientRect(),limits={left:bounds.left+parseFloat(cs.borderLeftWidth)*renderScale,right:bounds.right-parseFloat(cs.borderRightWidth)*renderScale,top:bounds.top+parseFloat(cs.borderTopWidth)*renderScale,bottom:bounds.bottom-parseFloat(cs.borderBottomWidth)*renderScale};
            const outside=r=>restricted[0]&&(r.left<limits.left-.1||r.right>limits.right+.1)||restricted[1]&&(r.top<limits.top-.1||r.bottom>limits.bottom+.1);
            if(visible.some(e=>e!==clip&&outside(e.getBoundingClientRect()))||visible.some(e=>[...e.childNodes].some(n=>{if(n.nodeType!==3||!n.data.trim())return false;const r=document.createRange();r.selectNode(n);return [...r.getClientRects()].some(outside);})))at('UNSUPPORTED_OBJECT','잘린 직접 글자 또는 하위 콘텐츠는 지원하지 않습니다.');
          }
          if(clip===root)break;
        }
        // Adapted from dom-to-pptx's measured text-node handling (MIT):
        // keep unsupported whitespace and multiple lines as explicit failures.
        for(const [part,child] of [...el.childNodes].entries()){
          if(child.nodeType!==3||!child.data.trim())continue;
          if(editable||declared||!['normal','nowrap'].includes(st.whiteSpace)||st.textTransform!=='none'||st.direction!=='ltr'||st.writingMode!=='horizontal-tb'){
            at('UNSUPPORTED_OBJECT','블록과 섞인 직접 글자의 공백·방향·변환은 지원하지 않습니다.');continue;
          }
          const first=child.data.search(/\S/u),last=child.data.search(/\s*$/u),range=document.createRange();
          range.setStart(child,first);range.setEnd(child,last);
          const rects=[...range.getClientRects()].filter(r=>r.width>0&&r.height>0),r=range.getBoundingClientRect();
          if(rects.length!==1||!r.width||!r.height){at('UNSUPPORTED_OBJECT','블록과 섞인 여러 줄 직접 글자는 지원하지 않습니다.');continue;}
          const value=child.data.slice(first,last).replace(/[\t\r\n\f ]+/g,' '),fontStyle={fontFamily:familyName(st.fontFamily),fontSize:parseFloat(st.fontSize),fontWeight:Number(st.fontWeight)||400,fontStyle:st.fontStyle,...(st.fontKerning==='none'?{disableKerning:true}:{}),color:st.color,textDecoration:st.textDecorationLine,letterSpacing:st.letterSpacing};
          if(parseFloat(st.webkitTextStrokeWidth)>0)fontStyle.outline={color:st.webkitTextStrokeColor,width:parseFloat(st.webkitTextStrokeWidth)};
          if(!await fontAvailable(fontStyle.fontFamily))at('FONT_UNAVAILABLE',`글꼴을 사용할 수 없습니다: ${fontStyle.fontFamily}`);
          const box={x:round((r.x-rr.x)/renderScale),y:round((r.y-rr.y)/renderScale),w:round(r.width/renderScale),h:round(r.height/renderScale)},id=`${nodeId}::direct-text-${part}`;
          const stacking=[];for(let parent=el;parent&&parent!==root;parent=parent.parentElement){const ps=getComputedStyle(parent),container=parent.parentElement&&getComputedStyle(parent.parentElement);if(ps.zIndex!=='auto'&&(ps.position!=='static'||/^(inline-)?(grid|flex)$/.test(container?.display)))stacking.push(Number(ps.zIndex));}
          if(stacking.length>1)at('UNSUPPORTED_OBJECT','중첩된 CSS 겹침 문맥은 지원하지 않습니다.');
          const style={...plainStyle(st),...fontStyle,align:'left',valign:'top',padding:{top:0,right:0,bottom:0,left:0},cssZIndex:stacking.at(-1)??0};
          const baseline=directBaseline(value,st,r);
          direct.push({node:{id,kind:'text',boxCssPx:box,zOrder:0,content:{text:value,runs:[{text:value,style:fontStyle}]},style,sourceRef,parentId:null},object:{nodeId:id,kind:'text',boxCssPx:box,lines:[{text:value,...box}],baseline,baselineMethod:'font-matched zero-size baseline probe',lineAdvance:null},domOrder:domOrder.get(child)});
        }
      }
      const addDirect=()=>{for(const item of direct){if(seen.has(item.node.id)){at('INPUT_INVALID','중복 객체 ID입니다.');continue;}seen.add(item.node.id);item.node.zOrder=order++;orderKeys.set(item.node.id,item.domOrder);nodes.push(item.node);objects.push(item.object);}};
      if(!kind){
        if(el.tagName==='TABLE')kind='table';
        else if(el.tagName==='IMG'||isSvg)kind='image';
        else if(el.tagName==='HR')kind='line';
        else if(nativeList&&!inlineParent)kind='text';
        else if(nativeParagraphGroup&&!inlineParent)kind='text';
        else if(hasText&&(!containsBlock||paragraphLines)&&!inlineParent)kind='text';
        else if(el!==root&&!inlineParent&&(visibleColor(st.backgroundColor)||['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`border${side}Width`])>0&&visibleColor(st[`border${side}Color`]))||st.backgroundImage!=='none'))kind='shape';
        else {addDirect();continue;}
      }
      // A PPT slide clips at its own edge, but ordinary shapes do not inherit
      // any clipping imposed by a nested HTML container.
      let clipStart=st.position==='absolute'&&el.offsetParent?el.offsetParent:el.parentElement;
      if(st.position==='fixed'){
        // Fixed descendants escape ordinary overflow until an ancestor creates
        // their containing block. Include all known containing-block triggers
        // conservatively, including ones whose visual effect is unsupported.
        const fixedBlock=ancestor=>{
          const cs=getComputedStyle(ancestor),nonNone=key=>cs[key]&&cs[key]!=='none';
          return ['transform','translate','rotate','scale','perspective','filter','backdropFilter','webkitBackdropFilter'].some(nonNone)||
            cs.transformStyle==='preserve-3d'||/(^|\s)(layout|paint|strict|content)(\s|$)/.test(cs.contain)||
            cs.contentVisibility==='auto'||cs.containerType&&cs.containerType!=='normal'||
            cs.willChange.split(',').some(value=>['transform','translate','rotate','scale','perspective','filter','backdrop-filter','contain','content-visibility'].includes(value.trim()));
        };
        while(clipStart&&!fixedBlock(clipStart)){
          if(clipStart===root){clipStart=null;break;}
          clipStart=clipStart.parentElement;
        }
      }
      for(let ancestor=clipStart;ancestor;ancestor=ancestor.parentElement){
        const cs=getComputedStyle(ancestor),paintContain=/(^|\s)(paint|strict|content)(\s|$)/.test(cs.contain)||cs.contentVisibility==='auto',clips=value=>!['inline','contents'].includes(cs.display)&&(paintContain||['hidden','clip','scroll','auto'].includes(value)),clipX=clips(cs.overflowX),clipY=clips(cs.overflowY);
        if(clipX||clipY){
          const r=ancestor.getBoundingClientRect(),sx=ancestor.offsetWidth?r.width/ancestor.offsetWidth:1,sy=ancestor.offsetHeight?r.height/ancestor.offsetHeight:1;
          const left=r.left+ancestor.clientLeft*sx,top=r.top+ancestor.clientTop*sy,right=left+ancestor.clientWidth*sx,bottom=top+ancestor.clientHeight*sy;
          if(ancestor===root&&(!clipX||Math.abs(left-rr.left)<.1&&Math.abs(right-(rr.left+width*renderScale))<.1)&&(!clipY||Math.abs(top-rr.top)<.1&&Math.abs(bottom-(rr.top+height*renderScale))<.1))break;
          const outside=rect=>clipX&&(rect.left<left-.1||rect.right>right+.1)||clipY&&(rect.top<top-.1||rect.bottom>bottom+.1);
          let affected=outside(el.getBoundingClientRect());
          if(kind==='text'&&!visibleColor(st.backgroundColor)&&st.backgroundImage==='none'&&!['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`border${side}Width`])>0)){
            const walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT);let textNode;affected=false;
            while((textNode=walker.nextNode()))if(textNode.data.trim()){const range=document.createRange();range.selectNodeContents(textNode);if([...range.getClientRects()].some(outside)){affected=true;break;}}
          }
          if(affected){at('UNSUPPORTED_OBJECT','상위 영역에서 잘린 객체는 아직 보존할 수 없습니다.');break;}
        }
        if(ancestor===root)break;
      }
      if(kind==='text'&&el.querySelector('svg'))at('UNSUPPORTED_OBJECT','HTML 글자와 SVG가 같은 줄에 섞인 콘텐츠는 별도 요소로 나누어 주세요.');
      if(seen.has(nodeId)){at('INPUT_INVALID','중복 객체 ID입니다.');continue;}seen.add(nodeId);
      const style=kind==='chart'?{fontFamily:familyName(st.fontFamily),fontSize:parseFloat(st.fontSize),fontWeight:400,fontStyle:'normal',color:'#223845',opacity:1}:plainStyle(st);
      if(kind==='text'&&el.hasAttribute('data-pptx-shape-outline')&&st.outlineStyle!=='none'&&parseFloat(st.outlineWidth)>0){
        const authored=parseFloat(el.style.outlineWidth),computed=parseFloat(st.outlineWidth);
        // Chromium quantizes computed outlines to device pixels. Preserve the
        // authored PPT fraction only when it agrees with the visible width;
        // a stylesheet override must use the current computed appearance.
        const expected=Number.isFinite(authored)&&authored>0?Math.max(1,Math.floor(authored*devicePixelRatio))/devicePixelRatio:NaN;
        const width=Number.isFinite(expected)&&Math.abs(computed-expected)<.05?authored:computed;
        if(st.outlineStyle!=='solid'||!Number.isFinite(width)||width<=0||width>1024)at('INPUT_INVALID','텍스트 도형의 외곽선이 잘못되었습니다.');
        else Object.assign(style,{stroke:st.outlineColor,strokeWidth:width,borderStyle:'solid'});
      }
      if(editable&&kind!=='chart'){
        style.valign=st.alignContent==='center'?'mid':st.alignContent==='end'?'bottom':'top';
        if(kind==='shape'){
          style.svgGeometry=el.dataset.geometry==='centerline';style.shape=st.borderTopLeftRadius==='50%'?'ellipse':'rect';
          if(!el.hasAttribute('data-pptx-narrow-outline')&&visibleOutline(st))at('UNSUPPORTED_OBJECT','도형의 표시 외곽선을 편집 가능한 테두리로 보존할 수 없습니다.');
          if(el.hasAttribute('data-pptx-narrow-outline')){
            const width=el.style.outlineWidth,offset=el.style.outlineOffset,actualWidth=parseFloat(st.outlineWidth),actualOffset=parseFloat(st.outlineOffset),paintedBorder=['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`border${side}Width`])>0&&visibleColor(st[`border${side}Color`]));
            if(st.outlineStyle==='none'||actualWidth===0||!visibleColor(st.outlineColor)){
              // Removing the outline is a current HTML edit. Do not restore it
              // from the marker; an independently edited border remains visible.
            }else{
              const valid=!paintedBorder&&style.svgGeometry&&/^\d+(?:\.\d+)?px$/.test(width)&&/^[-+]?\d+(?:\.\d+)?px$/.test(offset)&&st.outlineStyle==='solid'&&Number.isFinite(actualWidth)&&Number.isFinite(actualOffset)&&parseFloat(width)>0&&parseFloat(width)<=1024&&Math.abs(parseFloat(offset)+parseFloat(width)/2)<=.01;
              let expectedWidth=NaN,expectedOffset=NaN;
              if(valid){
                // Chromium rounds half-pixel outline values. Compare against
                // the same browser's computed values, while preventing author
                // CSS from overriding this hidden probe.
                const probe=document.createElement('div');
                for(const [name,value] of [['all','initial'],['position','absolute'],['visibility','hidden'],['outline-style','solid'],['outline-width',width],['outline-offset',offset]])probe.style.setProperty(name,value,'important');
                el.parentElement.append(probe);
                try{const expected=getComputedStyle(probe);expectedWidth=parseFloat(expected.outlineWidth);expectedOffset=parseFloat(expected.outlineOffset);}finally{probe.remove();}
              }
              if(!valid||!Number.isFinite(expectedWidth)||!Number.isFinite(expectedOffset)||Math.abs(actualWidth-expectedWidth)>.01||Math.abs(actualOffset-expectedOffset)>.01)at('UNSUPPORTED_OBJECT','도형 외곽선의 현재 위치나 스타일을 보존할 수 없습니다.');
              else Object.assign(style,{stroke:st.outlineColor,strokeWidth:parseFloat(width),borderStyle:'solid'});
            }
          }
          const saved=el.getAttribute('data-pptx-transparent-stroke-width');
          if(saved!==null){const width=Number(saved);if(!/^\d+(?:\.\d+)?$/.test(saved)||!Number.isFinite(width)||width<=0||width>1024)at('INPUT_INVALID','투명 외곽선 두께가 잘못되었습니다.');else if(['Top','Right','Bottom','Left'].every(side=>parseFloat(st[`border${side}Width`])===0&&!visibleColor(st[`border${side}Color`])))style.strokeWidth=width;}
        }
        if(kind==='line'){
          const line=el.querySelector('svg > line');
          const svg=line?.parentElement,children=svg?[...svg.children]:[],defs=children.find(child=>child.localName==='defs');
          if(!line||children.filter(child=>child.localName==='line').length!==1||children.some(child=>!['line','defs'].includes(child.localName))||children.filter(child=>child.localName==='defs').length>1){at('UNSUPPORTED_OBJECT','편집 선은 SVG line 한 개와 지원되는 화살표만 포함해야 합니다.');continue;}
          const ls=getComputedStyle(line);let width=parseFloat(ls.strokeWidth);const nativeWidth=line.getAttribute('data-pptx-native-width');
          if(ls.strokeLinecap!=='butt')at('UNSUPPORTED_OBJECT','수정된 선 끝 모양은 보존할 수 없습니다.');
          else if(line.hasAttribute('data-pptx-flat-cap'))style.lineCap='flat';
          if(nativeWidth!==null){const raw=Number(nativeWidth);if(!/^\d+(?:\.\d+)?$/.test(nativeWidth)||!Number.isFinite(raw)||raw<=0||raw>=1)at('INPUT_INVALID','원본 선 두께가 잘못되었습니다.');else if(Math.abs(width-1)<.001)width=raw;}
          Object.assign(style,{svgGeometry:true,stroke:ls.stroke,strokeWidth:width,endpoints:{start:{x:box.x+line.x1.baseVal.value,y:box.y+line.y1.baseVal.value},end:{x:box.x+line.x2.baseVal.value,y:box.y+line.y2.baseVal.value}}});
          if(ls.strokeDasharray!=='none'){
            const values=ls.strokeDasharray.split(/[\s,]+/).filter(Boolean).map(v=>/^\d+(?:\.\d+)?px$/.test(v)?parseFloat(v):NaN);
            const supported=values.length===2&&Number.isFinite(width)&&width>0&&Math.abs(values[0]-4*width)<.01&&Math.abs(values[1]-3*width)<.01&&ls.strokeLinecap==='butt'&&Math.abs(parseFloat(ls.strokeDashoffset)||0)<.001&&ls.vectorEffect==='none';
            if(supported)style.dash=true;else at('UNSUPPORTED_OBJECT','이 점선 간격·끝 모양·위치는 PPT에서 보존할 수 없습니다.');
          }
          const markerId=value=>/^url\(["']?#([A-Za-z0-9_-]+)["']?\)$/.exec(value)?.[1];
          const refs=[ls.markerStart,ls.markerEnd].map(value=>value==='none'?null:markerId(value));
          const requested=ls.markerStart!=='none'||ls.markerEnd!=='none';
          const triangleRaw=line.getAttribute('data-pptx-triangle-ends');
          if(triangleRaw!==null){
            let triangle=null;
            try{
              if(triangleRaw.length>512)throw Error();triangle=JSON.parse(triangleRaw);
              const names=Object.keys(triangle??{});
              if(!triangle||typeof triangle!=='object'||Array.isArray(triangle)||!names.length||names.some(name=>!['begin','end'].includes(name)))throw Error();
              for(const name of names){const e=triangle[name],keys=Object.keys(e??{});if(!e||typeof e!=='object'||Array.isArray(e)||keys.length!==2||!keys.includes('width')||!keys.includes('length')||typeof e.width!=='string'||typeof e.length!=='string'||!Object.hasOwn(triangleTemplates,`${e.width}:${e.length}`))throw Error();}
            }catch{triangle=null;}
            const markers=defs?[...defs.children].filter(child=>child.localName==='marker'):[],sides=['begin','end'];
            const sameTree=(actual,expected)=>{
              if(!actual||!expected||actual.namespaceURI!==expected.namespaceURI||actual.localName!==expected.localName)return false;
              const attributes=node=>[...node.attributes].filter(a=>a.name!=='data-source-path').map(a=>[a.namespaceURI??'',a.name,a.value]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)));
              if(JSON.stringify(attributes(actual))!==JSON.stringify(attributes(expected)))return false;
              const children=node=>[...node.childNodes].filter(c=>c.nodeType!==3||c.data.trim());
              const a=children(actual),e=children(expected);return a.length===e.length&&a.every((child,index)=>child.nodeType===1&&e[index].nodeType===1&&sameTree(child,e[index]));
            };
            const usedRefs=refs.filter(Boolean);
            let valid=Boolean(triangle)&&markers.length===sides.filter(side=>triangle?.[side]).length&&new Set(usedRefs).size===usedRefs.length&&markers.every(marker=>usedRefs.includes(marker.id));
            if(valid)for(const [index,side] of sides.entries()){
              const definition=triangle[side],ref=refs[index];
              if(!definition){if(ref!==null)valid=false;continue;}
              if(!ref||!/^ppt-triangle-[a-zA-Z0-9_-]{1,80}$/.test(ref)||[...document.querySelectorAll('[id]')].filter(item=>item.id===ref).length!==1){valid=false;continue;}
              const marker=markers.find(item=>item.id===ref),path=marker?.children[0],template=triangleTemplates[`${definition.width}:${definition.length}`];
              const expectedDoc=new DOMParser().parseFromString(`<svg xmlns="http://www.w3.org/2000/svg">${template}</svg>`,'image/svg+xml'),expected=expectedDoc.documentElement.firstElementChild;
              expected?.setAttribute('id',ref);const ps=path&&getComputedStyle(path),ms=marker&&getComputedStyle(marker);
              const clean=style=>style&&style.filter==='none'&&style.transform==='none'&&style.clipPath==='none'&&(!style.maskImage||style.maskImage==='none')&&(!style.webkitMaskImage||style.webkitMaskImage==='none')&&style.mixBlendMode==='normal'&&style.visibility==='visible'&&style.display==='inline'&&(!style.rotate||style.rotate==='none')&&(!style.scale||style.scale==='none')&&(!style.translate||style.translate==='none')&&Number(style.opacity)===1;
              if(!sameTree(marker,expected)||!clean(ps)||!clean(ms)||ms.overflowX!=='hidden'||ms.overflowY!=='hidden'||ps.fill!=='context-stroke'||ps.stroke!=='none'||Number(ps.fillOpacity)!==1||Number(ps.strokeOpacity)!==1||parseFloat(ps.strokeWidth)!==1||ps.fillRule!=='nonzero'||ps.strokeLinecap!=='butt'||ps.strokeLinejoin!=='miter'||ps.strokeDasharray!=='none'||ps.vectorEffect!=='none'||ps.d!==`path("${path?.getAttribute('d')}")`)valid=false;
            }
            if(!valid)at('PRESERVED_PREVIEW_CHANGED','삼각형 화살표 끝의 설정 또는 표시가 변경되어 보존할 수 없습니다.');
            else{
              style.triangleEnds=triangle;if(triangle.begin)style.beginArrowType='triangle';if(triangle.end)style.endArrowType='triangle';
              diagnostics.push({code:'PPTX_PREVIEW_LAYOUT_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'삼각형 화살표 끝의 HTML 미리보기는 원본과 다를 수 있습니다.'});
            }
          }else if(requested){
            const markers=defs?[...defs.children].filter(child=>child.localName==='marker'):[],marker=markers[0],path=marker?.children[0],id=marker?.id,ps=path&&getComputedStyle(path);
            const attrs=(element,expected)=>element&&[...element.attributes].every(a=>a.name==='data-source-path'||Object.hasOwn(expected,a.name)&&a.value===expected[a.name])&&Object.keys(expected).every(name=>element.getAttribute(name)===expected[name]);
            const markerAttrs={id,markerWidth:'5',markerHeight:'4',refX:'5',refY:'0',viewBox:'0 -2 5 4',orient:'auto-start-reverse',markerUnits:'strokeWidth'};
            const pathAttrs={d:'M 0 -2 L 5 0 L 0 2',fill:'none',stroke:'context-stroke','stroke-width':'1'};
            const unique=id&&[...document.querySelectorAll('[id]')].filter(item=>item.id===id).length===1;
            const ms=marker&&getComputedStyle(marker);
            const valid=markers.length===1&&marker?.localName==='marker'&&marker.children.length===1&&path?.localName==='path'&&attrs(marker,markerAttrs)&&attrs(path,pathAttrs)&&unique&&refs.every((ref,index)=>[ls.markerStart,ls.markerEnd][index]==='none'||ref===id)&&ps?.fill==='none'&&ps?.stroke==='context-stroke'&&Number(ps.opacity)===1&&Number(ps.strokeOpacity)===1&&parseFloat(ps.strokeWidth)===1&&ps.strokeLinecap==='butt'&&ps.strokeLinejoin==='miter'&&ps.strokeDasharray==='none'&&ps.vectorEffect==='none'&&ps.filter==='none'&&ps.transform==='none'&&Number(ms?.opacity)===1&&ms.filter==='none';
            if(!valid)at('UNSUPPORTED_OBJECT','화살표 끝의 모양 또는 효과가 변경되어 편집 가능한 선으로 보존할 수 없습니다.');
            else{if(refs[0])style.beginArrowType='arrow';if(refs[1])style.endArrowType='arrow';}
          }
          if(defs&&[...defs.children].some(child=>!['marker','filter'].includes(child.localName)))at('UNSUPPORTED_OBJECT','지원하지 않는 선 장식이 있습니다.');
          const effect=lineEffects.find(item=>item.slideId===id&&item.nodeId===nodeId);
          if((requested||ls.filter!=='none')&&(Number(ls.opacity)!==1||Number(ls.strokeOpacity)!==1||ls.strokeLinecap!=='butt'||ls.vectorEffect!=='none'||ls.transform!=='none'||ls.visibility!=='visible'||ls.display!=='inline'||ls.mixBlendMode!=='normal'||ls.clipPath!=='none'||ls.maskImage&&ls.maskImage!=='none'||ls.webkitMaskImage&&ls.webkitMaskImage!=='none'||ls.rotate&&ls.rotate!=='none'||ls.scale&&ls.scale!=='none'||ls.translate&&ls.translate!=='none'||ls.filter!=='none'&&Number(st.opacity)!==1))at('PRESERVED_PREVIEW_CHANGED','화살표 또는 선 효과의 표시 변경은 이 형식으로 보존할 수 없습니다.');
          if(requested||ls.filter!=='none'){
            const ss=getComputedStyle(svg),edges=['Top','Right','Bottom','Left'];
            const changed=svg.hasAttribute('viewBox')||svg.hasAttribute('x')||svg.hasAttribute('y')||Number(ss.opacity)!==1||ss.transform!=='none'||ss.filter!=='none'||ss.clipPath!=='none'||ss.mixBlendMode!=='normal'||ss.maskImage&&ss.maskImage!=='none'||ss.webkitMaskImage&&ss.webkitMaskImage!=='none'||ss.rotate&&ss.rotate!=='none'||ss.scale&&ss.scale!=='none'||ss.translate&&ss.translate!=='none'||ss.overflowX!=='visible'||ss.overflowY!=='visible'||ss.backgroundImage!=='none'||visibleColor(ss.backgroundColor)||ss.position!=='static'||ss.display!=='block'||ss.visibility!=='visible'||ss.boxShadow!=='none'||ss.contain!=='none'||ss.zoom&&Number(ss.zoom)!==1||edges.some(side=>parseFloat(ss[`margin${side}`])!==0||parseFloat(ss[`padding${side}`])!==0||parseFloat(ss[`border${side}Width`])!==0);
            if(changed)at('PRESERVED_PREVIEW_CHANGED','화살표 또는 선 효과를 감싼 그림의 표시가 변경되었습니다.');
          }
          if(ls.filter!=='none'){
            const filterId=/^url\(["']?#([A-Za-z0-9_-]+)["']?\)$/.exec(ls.filter)?.[1],filter=defs&&[...defs.children].find(child=>child.localName==='filter'&&child.id===filterId),floods=filter?[...filter.querySelectorAll('feFlood')]:[];
            const rgb=value=>`rgb(${parseInt(value.slice(1,3),16)}, ${parseInt(value.slice(3,5),16)}, ${parseInt(value.slice(5,7),16)})`;
            const expected=effect&&[effect.effects.glow,effect.effects.innerShadow],sameGeometry=effect&&['x1','y1','x2','y2'].every(key=>Math.abs(line[key].baseVal.value-effect.geometry[key])<.0001)&&Math.abs(parseFloat(ls.strokeWidth)-effect.geometry.strokeWidth)<.0001;
            const valid=effect&&filterId===effect.id&&filter&&sameGeometry&&floods.length===2&&floods.every((f,i)=>{const cs=getComputedStyle(f);return cs.floodColor===rgb(expected[i].color)&&Math.abs(Number(cs.floodOpacity)-expected[i].alpha/100000)<.00001;})&&getComputedStyle(filter).colorInterpolationFilters.toLowerCase()==='srgb';
            if(!valid)at('PRESERVED_PREVIEW_CHANGED','선 효과의 미리보기가 변경되어 원본 효과를 복원할 수 없습니다.');
            else{style.lineEffects=effect.effects;diagnostics.push({code:'PPTX_LINE_EFFECT_PREVIEW_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'선 효과의 HTML 미리보기는 원본과 다를 수 있습니다.'});}
          }
        }
      }
      // A background-painted rule has rectangular filled ends. Retain that
      // paint primitive before authored JSON fields restore their semantic style.
      if(kind==='line'&&visibleColor(st.backgroundColor)&&st.backgroundImage==='none'&&['Top','Right','Bottom','Left'].every(side=>parseFloat(st[`border${side}Width`])===0)){
        style.linePaint={kind:'bar',color:st.backgroundColor,thickness:Math.min(box.w,box.h),horizontal:box.w>=box.h};
      }
      let relation=relationFor(el,nodeId,kind);
      if(editable&&kind==='text'&&el.hasAttribute('data-pptx-origin')){
        const corners=['TopLeft','TopRight','BottomRight','BottomLeft'].map(side=>st[`border${side}Radius`]);
        const uniform=corners.every(value=>value===corners[0]&&!value.includes('%')&&value.trim().split(/\s+/).length===1);
        const sides=['Top','Right','Bottom','Left'].map(side=>({width:parseFloat(st[`border${side}Width`])||0,style:st[`border${side}Style`],color:st[`border${side}Color`]}));
        const shown=sides.map(side=>side.width>0&&side.style!=='none'&&side.style!=='hidden'&&visibleColor(side.color));
        const outline=st.outlineStyle!=='none'&&(parseFloat(st.outlineWidth)||0)>0&&visibleColor(st.outlineColor);
        // CSS borders consume text-box space and paint inside the boundary;
        // PPT shape strokes are centered. Do not silently move text or paint.
        if(shown.some(Boolean))at('UNSUPPORTED_OBJECT','텍스트 도형의 CSS 테두리는 아직 원래 위치대로 보존할 수 없습니다.');
        if(outline&&shown.some(Boolean))at('UNSUPPORTED_OBJECT','텍스트 도형의 테두리와 외곽선을 함께 보존할 수 없습니다.');
        // Chromium rounds computed outline widths to device pixels, while
        // the authored PPT-derived CSS retains the original fractional width.
        const declaredOffset=parseFloat(el.style.outlineOffset),computedOffset=parseFloat(st.outlineOffset)||0;
        const expectedOffset=Number.isFinite(declaredOffset)?declaredOffset===0?0:Math.sign(declaredOffset)*Math.max(1,Math.floor(Math.abs(declaredOffset)*devicePixelRatio))/devicePixelRatio:NaN;
        const currentOffset=Number.isFinite(expectedOffset)&&Math.abs(expectedOffset-computedOffset)<.05?declaredOffset:computedOffset;
        if(outline&&Math.abs(currentOffset+(style.strokeWidth||0)/2)>.05)at('UNSUPPORTED_OBJECT','텍스트 도형의 현재 외곽선 위치는 아직 보존할 수 없습니다.');
        if(visibleColor(st.backgroundColor)&&st.backgroundClip.split(',').some(value=>{const clip=value.trim();return clip==='content-box'&&['Top','Right','Bottom','Left'].some(side=>(parseFloat(st[`padding${side}`])||0)>0)||['content-box','padding-box'].includes(clip)&&sides.some(side=>side.width>0);})){
          at('UNSUPPORTED_OBJECT','텍스트 도형의 안쪽에만 칠하는 배경은 아직 보존할 수 없습니다.');
        }
        if(!uniform)at('UNSUPPORTED_OBJECT','텍스트 도형의 서로 다른 모서리는 아직 보존할 수 없습니다.');
        if(relation&&(style.backgroundImage!=='none'||!uniform)){
          diagnostics.push({code:'PPTX_OBJECT_SPLIT',severity:'warning',slideId:id,nodeId,sourceRef,message:'원래 하나였던 도형과 글자를 현재 배치대로 별도 객체로 저장합니다.'});
          relation=null;
        }
      }
      const stacking=[];for(let parent=el;parent&&parent!==root;parent=parent.parentElement){const ps=getComputedStyle(parent),container=parent.parentElement&&getComputedStyle(parent.parentElement);if(ps.zIndex!=='auto'&&(ps.position!=='static'||/^(inline-)?(grid|flex)$/.test(container?.display)))stacking.push(Number(ps.zIndex));if(ps.order!=='0')at('UNSUPPORTED_OBJECT','CSS order를 지정한 항목은 원본 DOM 순서로 정리해 주세요.');}
      if(stacking.length>1)at('UNSUPPORTED_OBJECT','중첩된 CSS 겹침 문맥은 지원하지 않습니다.');
      style.cssZIndex=stacking.at(-1)??0;
      const borderParts=[];
      if(!declared&&el!==root&&!['table','chart'].includes(kind)){
        const sides=['Top','Right','Bottom','Left'].map(side=>({side,width:parseFloat(st[`border${side}Width`])||0,color:st[`border${side}Color`],style:st[`border${side}Style`]}));
        const visible=sides.filter(side=>side.width>0&&visibleColor(side.color));
        const uniform=sides.every(side=>side.width===sides[0].width&&side.color===sides[0].color&&side.style===sides[0].style);
        const radii=['TopLeft','TopRight','BottomRight','BottomLeft'].map(corner=>st[`border${corner}Radius`]);
        const rounded=radii.some(value=>parseFloat(value)>0);
        const ellipse=kind!=='image'&&radii.every(value=>value==='50%')&&st.backgroundImage==='none';
        if(ellipse)style.shape='ellipse';
        if(kind!=='image'){
          if(visibleOutline(st))at('UNSUPPORTED_OBJECT','보이는 CSS 외곽선은 아직 보존할 수 없습니다.');
          if((visibleColor(st.backgroundColor)||st.backgroundImage!=='none')&&st.backgroundClip.split(',').some(value=>{const clip=value.trim();return clip==='content-box'&&['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`padding${side}`])>0)||['content-box','padding-box'].includes(clip)&&sides.some(side=>side.width>0);}))at('UNSUPPORTED_OBJECT','안쪽에만 칠하는 배경은 아직 보존할 수 없습니다.');
          if(rounded&&!ellipse&&radii.some(value=>value!==radii[0]||value.includes('%')||value.trim().split(/\s+/).length>1))at('UNSUPPORTED_OBJECT','서로 다른 모서리의 둥근 효과는 아직 보존할 수 없습니다.');
        }
        if(visible.length&&!uniform){
          const parallel=visible.length===1||visible.length===2&&(['Top','Bottom'].every(side=>visible.some(edge=>edge.side===side))||['Left','Right'].every(side=>visible.some(edge=>edge.side===side)));
          const safeBackground=st.backgroundImage!=='none'||!visibleColor(st.backgroundColor)||st.backgroundClip==='border-box';
          const supported=parallel&&visible.every(edge=>edge.style==='solid')&&Number(st.opacity)===1&&st.borderImageSource==='none'&&safeBackground&&sides.every(side=>visible.includes(side)||side.width===0)&&['TopLeft','TopRight','BottomRight','BottomLeft'].every(corner=>parseFloat(st[`border${corner}Radius`])===0);
          const artwork=!supported&&Number(st.opacity)===1&&st.borderImageSource==='none'&&safeBackground&&sides.every(side=>side.width===0||side.style==='solid')&&['TopLeft','TopRight','BottomRight','BottomLeft'].every(corner=>parseFloat(st[`border${corner}Radius`])===0);
          if(!safeBackground||Number(st.opacity)!==1||st.borderImageSource!=='none')at('UNSUPPORTED_OBJECT','서로 다른 테두리를 표현할 수 없습니다.');
          else if(artwork&&(kind==='image'||st.backgroundImage!=='none')){
            style.stroke='transparent';style.strokeWidth=0;style.borderStyle='none';
            const borderId=`${nodeId}::border-art`;
            if(seen.has(borderId))at('INPUT_INVALID','중복 객체 ID입니다.');
            else{seen.add(borderId);orderKeys.set(borderId,domOrder.get(el)+.1);nodes.push({id:borderId,kind:'image',boxCssPx:{...box},zOrder:order++,content:{assetId:'pending-decoration',artworkOnly:true,decorationCapture:{kind:'border'}},style:{opacity:1,cssZIndex:style.cssZIndex},sourceRef,parentId:null});objects.push({nodeId:borderId,kind:'image',boxCssPx:{...box}});diagnostics.push({code:'PPTX_SHAPE_IMAGE_APPROXIMATED',reasonKey:'HTML_DECORATION_IMAGE_FALLBACK',severity:'warning',slideId:id,nodeId:borderId,sourceRef,message:'서로 다른 테두리를 그림으로 보존해 개별 선으로 편집할 수 없습니다.'});}
          }
          else if(kind==='image'&&supported){
            style.stroke='transparent';style.strokeWidth=0;style.borderStyle='none';
            for(const edge of visible){
              const borderBox=edge.side==='Top'?{x:box.x,y:box.y,w:box.w,h:edge.width}:edge.side==='Right'?{x:box.x+box.w-edge.width,y:box.y,w:edge.width,h:box.h}:edge.side==='Bottom'?{x:box.x,y:box.y+box.h-edge.width,w:box.w,h:edge.width}:{x:box.x,y:box.y,w:edge.width,h:box.h};
              const borderId=`${nodeId}::border-${edge.side.toLowerCase()}`;
              if(seen.has(borderId))at('INPUT_INVALID','중복 객체 ID입니다.');
              else{seen.add(borderId);orderKeys.set(borderId,domOrder.get(el)+.1);const borderStyle={fill:edge.color,backgroundImage:'none',stroke:'transparent',strokeWidth:0,radius:0,opacity:Number(st.opacity),cssZIndex:style.cssZIndex};nodes.push({id:borderId,kind:'shape',boxCssPx:borderBox,zOrder:order++,content:{},style:borderStyle,sourceRef,parentId:null});objects.push({nodeId:borderId,kind:'shape',boxCssPx:borderBox});}
            }
          }else if(kind==='image')at('UNSUPPORTED_OBJECT','서로 다른 테두리를 표현할 수 없습니다.');
          else{
            style.stroke='transparent';style.strokeWidth=0;style.borderStyle='none';
            const names=['Top','Right','Bottom','Left'],shown=sides.map(edge=>edge.width>0&&edge.style!=='none'&&edge.style!=='hidden'&&visibleColor(edge.color)),directions=['위','오른쪽','아래','왼쪽'];
            const supportedSides=sides.map((edge,i)=>{
              if(!shown[i])return false;
              let reasonKey;
              if(st.transform!=='none'||el.getClientRects().length!==1||edge.width>(i%2===0?box.h:box.w)||edge.width>1024)reasonKey='HTML_BORDER_COMPOSITION_UNSUPPORTED';
              else if(edge.style!=='solid')reasonKey='HTML_BORDER_STYLE_UNSUPPORTED';
              else if(rounded)reasonKey='HTML_BORDER_CORNER_UNSUPPORTED';
              if(reasonKey){diagnostics.push({code:'UNSUPPORTED_OBJECT',severity:'warning',reasonKey,slideId:id,nodeId,sourceRef,message:'편집 가능한 선으로 보존할 수 없는 테두리를 생략했습니다.',objectType:kind,borderSide:directions[i],objectName:nodeId,objectIndex:index+1});return false;}
              return true;
            });
            const {x,y,w,h}=box;
            for(const [i,edge] of sides.entries()){
              if(!supportedSides[i])continue;
              const horizontal=i%2===0,half=edge.width/2,start=sides[horizontal?3:0].width,end=sides[horizontal?1:2].width,length=round((horizontal?w:h)-start-end);
              if(length<=0)continue;
              const bounds=horizontal?{x:round(x+start),y:round(y+(i===0?half:h-half)),w:length,h:0}:{x:round(x+(i===3?half:w-half)),y:round(y+start),w:0,h:length};
              borderParts.push({name:names[i].toLowerCase(),box:bounds,kind:'line',style:{svgGeometry:true,lineCap:'flat',endpoints:{start:{x:bounds.x,y:bounds.y},end:{x:round(bounds.x+bounds.w),y:round(bounds.y+bounds.h)}},stroke:edge.color,strokeWidth:edge.width}});
            }
            for(const [i,[horizontal,vertical,right,bottom]] of [[0,3,false,false],[0,1,true,false],[2,1,true,true],[2,3,false,true]].entries()){
              const cw=sides[vertical].width,ch=sides[horizontal].width;if(!cw||!ch)continue;
              const corner={x:round(x+(right?w-cw:0)),y:round(y+(bottom?h-ch:0)),w:cw,h:ch};
              const add=(index,flipH,flipV)=>{if(supportedSides[index])borderParts.push({name:`${names[index].toLowerCase()}-corner-${i+1}`,box:corner,kind:'shape',style:{shape:'rightTriangle',flipH,flipV,fill:sides[index].color}});};
              if(supportedSides[horizontal]&&supportedSides[vertical]&&sides[horizontal].color===sides[vertical].color)borderParts.push({name:`corner-${i+1}`,box:corner,kind:'shape',style:{fill:sides[horizontal].color}});
              else{add(horizontal,!right,!bottom);add(vertical,right,bottom);}
            }
            if(kind==='text'&&!nativeList&&!nativeParagraphGroup)sides.forEach((edge,i)=>{style.padding[names[i].toLowerCase()]+=edge.width;});
          }
        }
      }
      let runs,backgroundBox;
      let listParagraphs;
      if(kind==='text') {
        textOwners.add(el);
        if(nativeList){
          const measuredList=measureNativeList(el,at),{reserve,tightLine}=measuredList;
          listParagraphs=measuredList.paragraphs;
          if(listParagraphs.some(p=>p.bullet))warnBulletLayout();
          if(reserve>0){backgroundBox={...box};box={...box,x:box.x-reserve,w:box.w+reserve};for(const p of listParagraphs)p.leftPx+=reserve;}
          if(tightLine){backgroundBox??={...box};box={...box,w:box.w+1};}
          runs=listParagraphs.flatMap((p,index)=>index?[{text:'\n',style:p.runs[0].style},...p.runs]:p.runs);text=runs.map(r=>r.text).join('');
          style.padding={top:0,right:0,bottom:0,left:0};
        }else if(nativeParagraphGroup){
          const bounds=el.getBoundingClientRect();
          listParagraphs=children.map((paragraph,index)=>{
            const cs=getComputedStyle(paragraph),r=paragraph.getBoundingClientRect(),next=children[index+1]?.getBoundingClientRect(),items=textRuns(paragraph);
            if(!items.length)items.push({text:'',style:plainStyle(cs)});
            const lines=lineMetrics(paragraph).lines.length||1,paddingTop=parseFloat(cs.paddingTop),paddingBottom=parseFloat(cs.paddingBottom);
            const lineHeight=Number.isFinite(parseFloat(cs.lineHeight))?parseFloat(cs.lineHeight):Math.max(1,(r.height/renderScale-paddingTop-paddingBottom)/lines);
            const gap=next?(next.top-r.bottom)/renderScale:parseFloat(cs.marginBottom);if(!Number.isFinite(gap)||gap<-.1)at('UNSUPPORTED_OBJECT','겹치는 HTML 문단은 아직 지원하지 않습니다.');
            return {beforePx:(index===0?Math.max(0,(r.top-bounds.top)/renderScale):0)+paddingTop,afterPx:paddingBottom+Math.max(0,gap),leftPx:Math.max(0,(r.left-bounds.left)/renderScale+parseFloat(cs.paddingLeft)),rightPx:Math.max(0,(bounds.right-r.right)/renderScale+parseFloat(cs.paddingRight)),indentPx:parseFloat(cs.textIndent)||0,lineHeight:`${lineHeight}px`,align:({start:'left',end:'right'})[cs.textAlign]??cs.textAlign,runs:items};
          });
          runs=listParagraphs.flatMap((p,index)=>index?[{text:'\n',style:p.runs[0].style},...p.runs]:p.runs);text=runs.map(r=>r.text).join('');
          style.padding={top:0,right:0,bottom:0,left:0};
        }else runs=paragraphLines?children.flatMap((child,i)=>{const parts=textRuns(child);return i&&parts.length?[{text:'\n',style:parts[0].style},...parts]:parts;}):textRuns(el);
        for(const family of new Set([style.fontFamily,...runs.map(r=>r.style.fontFamily)]))if(!await fontAvailable(family))at('FONT_UNAVAILABLE',`글꼴을 사용할 수 없습니다: ${family}`);
        if(runs.map(r=>r.text).join('')!==text)at('UNSUPPORTED_OBJECT','화면 문구와 텍스트 조각의 공백·줄바꿈을 일치시킬 수 없습니다.');
        if(el!==root&&!relation&&(style.backgroundImage!=='none'||visibleColor(style.fill)||style.strokeWidth>0)) {
          orderKeys.set(`${nodeId}::background`,domOrder.get(el));
          nodes.push({id:`${nodeId}::background`,kind:'shape',boxCssPx:backgroundBox??box,zOrder:order++,content:{},style:{...style},sourceRef,parentId:editable?(el.dataset.parentId??null):null});
        }
      }
      let content=kind==='text'?{text,runs,...(paragraphLines?{tableCellGroup:true}:{}),...(listParagraphs?{paragraphs:listParagraphs}:{})}:kind==='image'?{assetId:el.dataset.assetId??null}:{};
      if(editable&&kind==='text'){
        const paragraphs=[...el.querySelectorAll('[data-pptx-paragraph]')];
        if(paragraphs.length>0){
          const parts=await Promise.all(paragraphs.map(async(p,index)=>{
            const cs=getComputedStyle(p),items=textRuns(p);
            if(index<paragraphs.length-1&&items.at(-1)?.text.endsWith('\n')){items.at(-1).text=items.at(-1).text.slice(0,-1);if(!items.at(-1).text)items.pop();}
            if(!items.length){const s=plainStyle(cs);items.push({text:'',style:s});}
            return paragraphFromDom(p,items,{first:index===0,last:index===paragraphs.length-1});
          }));
          if(parts.every(p=>[p.leftPx,p.rightPx].every(v=>Number.isFinite(v)&&v>=0&&v<=5000)&&Number.isFinite(p.indentPx)&&Math.abs(p.indentPx)<=5000&&Number.isFinite(p.beforePx)&&p.beforePx>=0&&p.beforePx<=20000&&Number.isFinite(p.afterPx)&&p.afterPx>=0&&p.afterPx<=20000&&/^\d+(?:\.\d+)?px$/.test(p.lineHeight)&&parseFloat(p.lineHeight)>0&&parseFloat(p.lineHeight)<=20000&&['left','center','right','justify'].includes(p.align))&&parts.map(p=>p.runs.map(r=>r.text).join('')).join('\n')===content.text){
            content.paragraphs=parts;const d=diagnostics.findIndex(d=>d.code==='PARAGRAPH_SPACING_APPROXIMATED'&&d.slideId===id&&d.nodeId===nodeId);if(d>=0)diagnostics.splice(d,1);
          }
        }
        if(!content.paragraphs){const latinLineBreak=await latinBreakFromDom(el,content.text);if(latinLineBreak!==undefined)content.latinLineBreak=latinLineBreak;}
      }
      if(kind==='image'&&el.tagName==='IMG'){
        const imageSides=['Top','Right','Bottom','Left'];
        if(imageSides.some(side=>(parseFloat(st[`padding${side}`])||0)>0||(parseFloat(st[`border${side}Width`])||0)>0))at('UNSUPPORTED_OBJECT','그림의 여백이나 테두리는 아직 정확히 보존할 수 없습니다.');
        if(st.backgroundImage!=='none')at('UNSUPPORTED_OBJECT','그림 요소의 CSS 배경 이미지는 아직 보존할 수 없습니다.');
        if(visibleColor(st.backgroundColor)){
          const rounded=['TopLeft','TopRight','BottomRight','BottomLeft'].some(corner=>parseFloat(st[`border${corner}Radius`])>0);
          if(Number(st.opacity)!==1||rounded)at('UNSUPPORTED_OBJECT','그림 배경의 투명도 또는 둥근 모서리를 정확히 보존할 수 없습니다.');
          else{
            const backgroundId=`${nodeId}::background`;
            if(seen.has(backgroundId))at('INPUT_INVALID','중복 객체 ID입니다.');
            else{
              seen.add(backgroundId);orderKeys.set(backgroundId,domOrder.get(el));
              nodes.push({id:backgroundId,kind:'shape',boxCssPx:{...box},zOrder:order++,content:{},style:{...style,backgroundImage:'none'},sourceRef,parentId:editable?(el.dataset.parentId??null):null});
              objects.push({nodeId:backgroundId,kind:'shape',boxCssPx:{...box}});
            }
          }
        }
        // Percentage alignment is inert when the image occupies its whole
        // content box. A fixed offset can clip it even when the ratios match.
        const position=st.objectPosition.trim().split(/\s+/),positionSafe=position.length===2&&position.every(value=>{
          if(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)%$/.test(value)){const percent=parseFloat(value);return st.objectFit==='fill'||percent>=0&&percent<=100;}
          return /^[+-]?0(?:\.0+)?px$/.test(value);
        });
        if(!positionSafe)at('UNSUPPORTED_OBJECT','그림의 object-position 위치는 아직 정확히 보존할 수 없습니다.');
        if(st.objectFit!=='fill'&&st.objectFit!=='initial'){
          const contentWidth=box.w-(parseFloat(st.paddingLeft)||0)-(parseFloat(st.paddingRight)||0)-(parseFloat(st.borderLeftWidth)||0)-(parseFloat(st.borderRightWidth)||0);
          const contentHeight=box.h-(parseFloat(st.paddingTop)||0)-(parseFloat(st.paddingBottom)||0)-(parseFloat(st.borderTopWidth)||0)-(parseFloat(st.borderBottomWidth)||0);
          const naturalWidth=el.naturalWidth,naturalHeight=el.naturalHeight;
          const sameRatio=naturalWidth>0&&naturalHeight>0&&contentWidth>0&&contentHeight>0&&Math.abs(naturalWidth/naturalHeight-contentWidth/contentHeight)<.0001;
          const identity=['cover','contain'].includes(st.objectFit)&&sameRatio||['none','scale-down'].includes(st.objectFit)&&Math.abs(naturalWidth-contentWidth)<.01&&Math.abs(naturalHeight-contentHeight)<.01;
          if(!identity)at('UNSUPPORTED_OBJECT','object-fit으로 맞춘 그림은 아직 정확히 보존할 수 없습니다.');
        }
        if(el.hasAttribute('data-pptx-preserved')){
          const sides=['Top','Right','Bottom','Left'],corners=['TopLeft','TopRight','BottomRight','BottomLeft'];
          const altered=st.objectFit!=='fill'||st.objectPosition!=='50% 50%'||st.content&&st.content!=='normal'||st.boxShadow!=='none'||st.mixBlendMode!=='normal'||st.backgroundImage!=='none'||visibleColor(st.backgroundColor)||st.clip&&st.clip!=='auto'||st.maskImage&&st.maskImage!=='none'||st.webkitMaskImage&&st.webkitMaskImage!=='none'||st.backdropFilter&&st.backdropFilter!=='none'||st.webkitBackdropFilter&&st.webkitBackdropFilter!=='none'||st.webkitBoxReflect&&st.webkitBoxReflect!=='none'||st.imageRendering!=='auto'||st.rotate&&st.rotate!=='none'||st.scale&&st.scale!=='none'||st.translate&&st.translate!=='none'||st.outlineStyle!=='none'&&parseFloat(st.outlineWidth)>0||sides.some(side=>parseFloat(st[`padding${side}`])!==0||parseFloat(st[`border${side}Width`])!==0)||corners.some(corner=>parseFloat(st[`border${corner}Radius`])!==0);
          if(altered)at('PRESERVED_PREVIEW_CHANGED','보존된 객체의 미리보기 표시가 변경되었습니다.');
        }
        // Provenance markers only restore warnings. The current image source
        // still goes through the ordinary asset and SVG safety checks.
        if(el.hasAttribute('data-pptx-gradient-image-fallback')){
          content.gradientImageFallback=true;
          diagnostics.push({code:'PPTX_GRADIENT_IMAGE_FALLBACK',reasonKey:'PPTX_GRADIENT_IMAGE_FALLBACK',severity:'warning',slideId:id,nodeId,sourceRef,message:'그라데이션 도형을 그림으로 보존했습니다. 도형과 색상을 개별 편집할 수 없으며, 색과 테두리는 원본과 다를 수 있습니다.'});
        }
        if(el.hasAttribute('data-pptx-system-color-fixed')){
          content.systemColorFixed=true;
          diagnostics.push({code:'PPTX_SYSTEM_COLOR_APPROXIMATED',reasonKey:'PPTX_SYSTEM_COLOR_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'저장된 시스템 색상을 그림에 고정했습니다. 컴퓨터의 화면 설정에 따라 원본 색상과 다를 수 있습니다.'});
        }
        if(el.hasAttribute('data-pptx-rounded-image')){
          if(['TopLeft','TopRight','BottomRight','BottomLeft'].every(side=>st[`border${side}Radius`]==='50%'))content.rounding=true;
          else at('UNSUPPORTED_OBJECT','사진의 둥근 마스크는 타원형만 PPT로 옮길 수 있습니다.');
        }
        const view=st.getPropertyValue('object-view-box');
        if(view&&view!=='none'){
          const match=/^inset\(\s*((?:\d+(?:\.\d+)?%\s*){1,4})\)$/i.exec(view),values=match?.[1].trim().split(/\s+/).map(v=>Math.round(parseFloat(v)*1000));
          if(!values||st.objectFit!=='fill')at('UNSUPPORTED_OBJECT','그림 자르기는 백분율 inset과 object-fit:fill만 지원합니다.');
          else{
            const [top,right=top,bottom=top,left=right]=values,crop={left,top,right,bottom};
            if(Object.values(crop).some(v=>v<0||v>=100000)||left+right>=100000||top+bottom>=100000)at('UNSUPPORTED_OBJECT','그림의 자르기 범위가 올바르지 않습니다.');
            else if(Object.values(crop).some(Boolean))content.crop=crop;
          }
        }
      }
      if(kind==='chart'){
        if(!chart){at('CHART_DATA_REQUIRED','차트 객체에 연결된 현재 JSON 데이터가 없습니다.');continue;}
        if(Number(st.opacity)!==1||st.boxShadow!=='none'||st.textShadow!=='none'||st.direction!=='ltr'||st.writingMode!=='horizontal-tb'||['Top','Right','Bottom','Left'].some(side=>parseFloat(st[`padding${side}`])!==0||parseFloat(st[`border${side}Width`])!==0)||el!==root&&(visibleColor(st.backgroundColor)||st.backgroundImage!=='none'))at('UNSUPPORTED_OBJECT','차트 영역의 배경·테두리·여백·투명도·효과는 별도 객체로 지정해 주세요.');
        if(!await fontAvailable(style.fontFamily))at('FONT_UNAVAILABLE',`차트 글꼴을 사용할 수 없습니다: ${style.fontFamily}`);
        content=chart.content;
      }
      if(kind==='table'){
        if(el.tagName!=='TABLE'){at('UNSUPPORTED_OBJECT','표 객체는 실제 HTML table이어야 합니다.');continue;}
        const tableIssues=[];
        content=await measureTable(el,box,(code,message)=>tableIssues.push({code,message}));if(!content){for(const d of tableIssues)at(d.code,d.message);continue;}
        if(!declared&&content.cells.some(cell=>cell.paragraphs?.some(p=>p.bullet)))warnBulletLayout();
        const allowed=new Set(['셀 안 블록은 여백이나 별도 배치가 없는 한 줄 문구만 지원합니다.','셀 안의 별도 배경·여백·블록 배치는 아직 지원하지 않습니다.','현재 셀 문구와 텍스트 조각의 공백·줄바꿈을 일치시킬 수 없습니다.','표의 장식 화살표는 배경 그림에 보존합니다.']);
        if(allowTableOverlay&&tableIssues.length&&tableIssues.every(d=>d.code==='UNSUPPORTED_OBJECT'&&allowed.has(d.message))&&!declared){
          const pieces=[],tableCssZIndex=style.cssZIndex;let safe=true,pieceSequence=0;
          for(const cell of el.querySelectorAll('td,th')){
            const start=pieces.length;
            const cellRect=cell.getBoundingClientRect(),walker=document.createTreeWalker(cell,NodeFilter.SHOW_TEXT);let child;
            while((child=walker.nextNode())){
              if(!child.data.trim())continue;const parent=child.parentElement,cs=getComputedStyle(parent);if(cs.visibility!=='visible'||!parent.getClientRects().length||hiddenByOpacity(parent))continue;
              const range=document.createRange(),groups=[];let current=null;
              for(let i=0;i<child.data.length;i++){
                range.setStart(child,i);range.setEnd(child,i+1);const rect=[...range.getClientRects()].find(r=>r.width>0&&r.height>0);if(!rect)continue;
                const ch=child.data[i];if(!current||Math.abs(current.top-rect.top)>.5){current={text:'',left:rect.left,top:rect.top,right:rect.right,bottom:rect.bottom};groups.push(current);}
                current.text+=ch;current.right=Math.max(current.right,rect.right);current.bottom=Math.max(current.bottom,rect.bottom);
              }
              for(const group of groups){
                group.text=group.text.replace(/[\t\r\n\f ]+/g,' ');if(!group.text.trim())continue;
                if(group.left<cellRect.left-1||group.right>cellRect.right+1||group.top<cellRect.top-1||group.bottom>cellRect.bottom+1){safe=false;break;}
                const fontStyle={fontFamily:familyName(cs.fontFamily),fontSize:parseFloat(cs.fontSize),fontWeight:Number(cs.fontWeight)||400,fontStyle:cs.fontStyle,...(cs.fontKerning==='none'?{disableKerning:true}:{}),color:cs.color,textDecoration:cs.textDecorationLine,letterSpacing:cs.letterSpacing};
                if(parseFloat(cs.webkitTextStrokeWidth)>0){safe=false;break;}
                if(!await fontAvailable(fontStyle.fontFamily)){safe=false;break;}
                const rect={top:group.top},b={x:round((group.left-rr.x)/renderScale),y:round((group.top-rr.y)/renderScale),w:round((Math.min(cellRect.right,group.right+3*renderScale)-group.left)/renderScale),h:round((group.bottom-group.top)/renderScale)};
                const partId=nodeId+'::table-text-'+pieceSequence++,style={...plainStyle(cs),...fontStyle,align:'left',valign:'top',padding:{top:0,right:0,bottom:0,left:0},cssZIndex:tableCssZIndex};
                pieces.push({element:parent,node:{id:partId,kind:'text',boxCssPx:b,zOrder:0,content:{text:group.text,runs:[{text:group.text,style:fontStyle}]},style,sourceRef,parentId:null},object:{nodeId:partId,kind:'text',boxCssPx:b,lines:[{text:group.text,...b}],baseline:directBaseline(group.text,cs,rect),baselineMethod:'font-matched zero-size baseline probe',lineAdvance:null}});
              }
            }
            // Join aligned block lines in one cell, keeping each inline run's style.
            const fragments=pieces.slice(start),blocks=[...cell.children],base=getComputedStyle(cell);
            const grouped=blocks.length>1&&blocks.every(e=>{
              const cs=getComputedStyle(e),r=e.getBoundingClientRect(),range=document.createRange();range.selectNodeContents(e);
              const lines=new Set([...range.getClientRects()].filter(x=>x.width>0&&x.height>0).map(x=>Math.round(x.top*2)));
              return e.tagName==='SPAN'&&cs.display==='block'&&cs.lineHeight===base.lineHeight&&cs.fontSize===base.fontSize&&cs.textAlign===base.textAlign&&!visibleColor(cs.backgroundColor)&&['Top','Right','Bottom','Left'].every(side=>parseFloat(cs['margin'+side])===0&&parseFloat(cs['padding'+side])===0&&parseFloat(cs['border'+side+'Width'])===0)&&lines.size===1&&Math.abs(r.height/renderScale-parseFloat(cs.lineHeight))<.2;
            })&&fragments.length&&fragments.every(p=>p.node.style.fontSize===parseFloat(base.fontSize));
            if(grouped){
              const target=cell.innerText,chars=[];for(const piece of fragments)for(const ch of piece.node.content.text)if(!/\s/u.test(ch))chars.push({ch,style:piece.node.content.runs[0].style});
              if(!/\n\s*\n/.test(target)&&chars.map(x=>x.ch).join('')===target.replace(/\s/g,'')){
                let cursor=0;const runs=[];for(const ch of target){const nonspace=!/\s/u.test(ch),font=nonspace?chars[cursor++].style:(chars[Math.min(cursor,chars.length-1)]?.style??fragments[0].node.content.runs[0].style),key=JSON.stringify(font),last=runs.at(-1);if(last&&last.key===key)last.text+=ch;else runs.push({text:ch,style:font,key});}
                const first=fragments[0],last=fragments.at(-1),firstBox=first.node.boxCssPx,lastBox=last.node.boxCssPx;
                const left=Math.min(...fragments.map(x=>x.node.boxCssPx.x)),right=round((cellRect.right-rr.x-parseFloat(base.paddingRight)*renderScale)/renderScale);
                const lines=blocks.map(block=>{const r=block.getBoundingClientRect();return {text:block.innerText,x:round((r.x-rr.x)/renderScale),y:round((r.y-rr.y)/renderScale),w:round(r.width/renderScale),h:round(r.height/renderScale)};});
                const mergedBox={x:left,y:firstBox.y,w:Math.max(.01,round(right-left)),h:round(lastBox.y+lastBox.h-firstBox.y)};
                first.node.boxCssPx=mergedBox;first.node.style.lineHeight=base.lineHeight;first.node.style.fontWeight=Number(base.fontWeight)||400;first.node.content={text:target,runs:runs.map(({key,...r})=>r),tableCellGroup:true};
                first.object.boxCssPx=mergedBox;first.object.lines=lines;first.object.lineAdvance=round(parseFloat(base.lineHeight));pieces.splice(start,fragments.length,first);
              }
            }
            // A cell can contain distinct labeled items or a multiline heading.
            // Join each simple block, never the neighboring blocks by proximity alone.
            for(const block of [...blocks].reverse()){
              const bs=getComputedStyle(block);
              if(!['SPAN','DIV'].includes(block.tagName)||bs.display!=='block'||[...block.querySelectorAll('*')].some(e=>!['BR','B','STRONG','I','EM','U','SPAN'].includes(e.tagName)||!['inline','inline-block'].includes(getComputedStyle(e).display))||visibleColor(bs.backgroundColor))continue;
              const indexes=[];for(let i=start;i<pieces.length;i++)if(block.contains(pieces[i].element))indexes.push(i);
              if(indexes.length<2||indexes.some((x,i)=>i&&x!==indexes[i-1]+1))continue;
              const parts=indexes.map(i=>pieces[i]),target=block.innerText,chars=[];
              for(const part of parts)for(const ch of part.node.content.text)if(!/\s/u.test(ch))chars.push({ch,part,style:part.node.content.runs[0].style});
              if(!target.trim()||/\n\s*\n/.test(target)||chars.map(x=>x.ch).join('')!==target.replace(/\s/g,''))continue;
              let cursor=0,previous=null,output='',runs=[];
              const append=(ch,font)=>{output+=ch;const key=JSON.stringify(font),last=runs.at(-1);if(last&&last.key===key)last.text+=ch;else runs.push({text:ch,style:font,key});};
              for(const ch of target){const nonspace=!/\s/u.test(ch),current=chars[Math.min(cursor,chars.length-1)],font=current?.style??parts[0].node.content.runs[0].style;
                if(nonspace&&previous&&previous.part!==current.part&&!/\s/u.test(output.at(-1)??'')&&Math.abs(previous.part.node.boxCssPx.y-current.part.node.boxCssPx.y)<font.fontSize*.7){const gap=current.part.node.boxCssPx.x-(previous.part.node.boxCssPx.x+previous.part.node.boxCssPx.w);if(gap>2){const spaces=Math.min(10,Math.round(gap/(font.fontSize*.27)));for(let j=0;j<spaces;j++)append(' ',font);}}
                append(ch,font);if(nonspace){previous=current;cursor++;}}
              const first=parts[0],left=Math.min(...parts.map(p=>p.node.boxCssPx.x)),top=Math.min(...parts.map(p=>p.node.boxCssPx.y)),bottom=Math.max(...parts.map(p=>p.node.boxCssPx.y+p.node.boxCssPx.h)),r=block.getBoundingClientRect(),right=Math.min(cellRect.right,r.right),box={x:left,y:top,w:Math.max(.01,round((right-rr.x)/renderScale-left)),h:round(bottom-top)};
              first.node.boxCssPx=box;first.node.style.lineHeight=bs.lineHeight;first.node.style.fontWeight=Number(bs.fontWeight)||400;first.node.content={text:output,runs:runs.map(({key,...r})=>r),tableCellGroup:true};first.object.boxCssPx=box;first.object.lines=parts.map(p=>p.object.lines[0]);first.object.lineAdvance=parseFloat(bs.lineHeight)||null;pieces.splice(indexes[0],indexes.length,first);
            }
          }
          const expected=el.innerText.replace(/\s+/g,''),actual=pieces.map(p=>p.node.content.text).join('').replace(/\s+/g,'');
          if(expected!==actual||!pieces.length)safe=false;
          if(safe){
            kind='image';content={assetId:'pending-table-background',tableBackground:true};
            diagnostics.push({code:'TABLE_LAYOUT_APPROXIMATED',severity:'warning',slideId:id,nodeId,sourceRef,message:'복잡한 표의 배경은 그림으로, 문구는 별도 편집 가능한 글자 상자로 변환합니다. 표 전체 이동 시 글자도 함께 옮겨 주세요.'});
            orderKeys.set(nodeId,domOrder.get(el));nodes.push({id:nodeId,kind,boxCssPx:box,zOrder:order++,content,style,sourceRef,parentId:null});objects.push({nodeId,kind,boxCssPx:box});
            for(const piece of pieces){seen.add(piece.node.id);piece.node.zOrder=order++;orderKeys.set(piece.node.id,domOrder.get(el));nodes.push(piece.node);objects.push(piece.object);}
            continue;
          }
        }
        for(const d of tableIssues)at(d.code,d.message);
      }
      if(isSvg)content.inlineSvg=new XMLSerializer().serializeToString(el);
      orderKeys.set(nodeId,domOrder.get(el)+(kind==='text'?.5:0));
      nodes.push({id:nodeId,kind,boxCssPx:box,zOrder:order++,content,style,sourceRef,parentId:editable?(el.dataset.parentId??null):null,...(relation?{pptxOrigin:relation}:{})});
      objects.push({nodeId,kind,boxCssPx:box,...(kind==='text'?lineMetrics(el):{})});
      for(const part of borderParts){
        const base=`${nodeId}::border-${part.name}`;let partId=base,suffix=1;
        while(seen.has(partId)||elements.some(element=>element.id===partId))partId=`${base}-${++suffix}`;
        seen.add(partId);orderKeys.set(partId,domOrder.get(el)+.1);
        nodes.push({id:partId,kind:part.kind,boxCssPx:{...part.box},zOrder:order++,content:{},style:{...part.style,opacity:1,cssZIndex:style.cssZIndex},sourceRef,parentId:null});
        objects.push({nodeId:partId,kind:part.kind,boxCssPx:{...part.box}});
      }
      addDirect();
    }
    const layoutStable=JSON.stringify(initialLayout)===JSON.stringify(elements.map(boxOf));
    if(profile!=='project-data-v1'&&!nodes.length&&sourceHadScripts)issue('SCRIPT_REQUIRED','스크립트 없이 표시되는 장표 콘텐츠가 없습니다. 렌더된 정적 HTML을 제공해 주세요.',id);
    if(!layoutStable)issue('RENDER_INCOMPLETE','측정 중 레이아웃 경계가 바뀌었습니다.',id);
    nodes.sort((a,b)=>a.style.cssZIndex-b.style.cssZIndex||(orderKeys.get(a.id)??0)-(orderKeys.get(b.id)??0)||a.zOrder-b.zOrder);nodes.forEach((n,i)=>{n.zOrder=i;});
    slides.push({id,widthCssPx:width,heightCssPx:height,background:{color:rootStyle.backgroundColor,image:rootStyle.backgroundImage},nodes,...(editable&&root.dataset.pptxTransition?{transition:JSON.parse(root.dataset.pptxTransition)}:{})});
    measurements.push({slideId:id,referenceSize,renderScale,sourceTransformScale,layoutStable,objects,assetsReady:diagnostics.every(d=>d.code!=='RENDER_INCOMPLETE'||d.slideId&&d.slideId!==id),fontsReady:diagnostics.every(d=>d.code!=='FONT_UNAVAILABLE'||d.slideId&&d.slideId!==id)});
  }
  const layoutSnapshot=[...new Set([...document.querySelectorAll(selector)].flatMap(root=>[root,...root.querySelectorAll('*')]))].map(e=>{const r=e.getBoundingClientRect();return [r.x,r.y,r.width,r.height];});
  return {slides,measurements,diagnostics,layoutSnapshot,fonts:[...fontAvailability].map(([family,available])=>({family,available,custom:customFonts.has(family)}))};
}
