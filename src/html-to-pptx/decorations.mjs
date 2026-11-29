import {resolveAsset} from './assets.mjs';
// Copy computed paint to a blank page. No source nodes, text or stylesheets
// enter it. Verified empty backdrop decorations are recreated from paint values.
export async function captureDecorations(session,model,measurements,selector,includedSlideIds=null,rootDecorations={}){
  let surface;const cache=new Map();
  const hasRootDecorations=Object.keys(rootDecorations).length>0;
  try{
  for(const [index,slide] of model.slides.entries()){
    if(includedSlideIds&&!includedSlideIds.has(slide.id))continue;
    const m=measurements.find(m=>m.slideId===slide.id);if(!m)continue;
    const rootNeedsCapture=slide.background?.image&&(slide.background.image!=='none'||hasRootDecorations);
    const targets=[...(rootNeedsCapture?[{background:slide.background,box:{w:slide.widthCssPx,h:slide.heightCssPx},sourceRef:null}]:[]),...slide.nodes.filter(n=>n.kind==='shape'&&n.style.backgroundImage&&n.style.backgroundImage!=='none').map(n=>({background:n.style,box:n.boxCssPx,sourceRef:n.sourceRef}))];
    for(const target of targets){
      const {properties,path}=await session.page.evaluate(({selector,index,ref})=>{
        const root=document.querySelectorAll(selector)[index],source=ref?[root,...root.querySelectorAll('*')].find(e=>ref.elementId?e.dataset.sourceId===ref.elementId:e.dataset.sourcePath===ref.path):root;
        if(!source)throw new Error('Decorative background source missing');
        const st=getComputedStyle(source);
        return {path:source.dataset.sourcePath,properties:Object.fromEntries(['background-color','background-image','background-size','background-position','background-repeat','background-origin','background-clip','background-blend-mode','border-radius','padding-top','padding-right','padding-bottom','padding-left','border-top-width','border-right-width','border-bottom-width','border-left-width'].map(p=>[p,st.getPropertyValue(p)]))};
      },{selector,index,ref:target.sourceRef});
      const decorations=target.sourceRef?null:rootDecorations[path];
      if(!decorations&&properties['background-image']==='none')continue;
      const key=JSON.stringify([properties,target.box.w,target.box.h,m.renderScale,decorations]);
      let captured=cache.get(key);
      if(!captured){
        surface??=await session.context.newPage();await surface.setViewportSize(m.referenceSize);
        await surface.setContent('<!doctype html><html><head><style>html,body{margin:0;padding:0;background:transparent}</style></head><body></body></html>');
        const handle=await surface.evaluateHandle(({properties,width,height,scale,decorations})=>{
          const el=document.createElement('div');el.style.cssText=`display:block;position:absolute;left:0;top:0;margin:0;box-sizing:border-box;width:${width}px;height:${height}px;transform:scale(${scale});transform-origin:0 0`;
          for(const [property,value] of Object.entries(properties))el.style.setProperty(property,value);
          el.style.borderStyle='solid';el.style.borderColor='transparent';
          if(decorations){
            el.style.overflow='hidden';
            for(const properties of decorations){
              const shape=document.createElement('div');shape.style.position='absolute';
              for(const [property,value] of Object.entries(properties))shape.style.setProperty(property,value);
              el.append(shape);
            }
          }
          document.body.append(el);return el;
        },{properties,width:target.box.w,height:target.box.h,scale:m.renderScale,decorations});
        const bytes=await handle.asElement().screenshot({animations:'disabled',scale:'css',omitBackground:true});await handle.dispose();
        captured={asset:resolveAsset(`data:image/png;base64,${bytes.toString('base64')}`),capture:{width:bytes.readUInt32BE(16),height:bytes.readUInt32BE(20),renderScale:m.renderScale,content:'computed-background-only',sourceChildrenCopied:0}};cache.set(key,captured);
        if(!model.assets.some(a=>a.id===captured.asset.id))model.assets.push({...captured.asset,role:'background-art'});
      }
      target.background.assetId=captured.asset.id;target.background.capture=captured.capture;
    }
    for(const node of slide.nodes.filter(n=>n.kind==='image'&&n.content.decorationCapture)){
      const spec=node.content.decorationCapture;
      const properties=await session.page.evaluate(({selector,index,ref,spec})=>{
        const root=document.querySelectorAll(selector)[index],source=[root,...root.querySelectorAll('*')].find(e=>ref.elementId?e.dataset.sourceId===ref.elementId:e.dataset.sourcePath===ref.path);
        if(!source||!['border','clipped-ellipse'].includes(spec.kind)||spec.kind==='clipped-ellipse'&&!['::before','::after'].includes(spec.pseudo))throw new Error('Decoration source missing');
        const st=getComputedStyle(source,spec.kind==='clipped-ellipse'?spec.pseudo:null),sides=['Top','Right','Bottom','Left'].map(side=>({width:parseFloat(st[`border${side}Width`]),style:st[`border${side}Style`],color:st[`border${side}Color`]}));
        const color=value=>/^rgba?\(\s*\d+\s*,\s*\d+\s*,\s*\d+(?:\s*,\s*(?:0|1|0?\.\d+))?\s*\)$/i.test(value);
        if(!sides.every(side=>Number.isFinite(side.width)&&side.width>=0&&side.width<=1024&&['none','solid'].includes(side.style)&&color(side.color))||!color(st.backgroundColor))throw new Error('Decoration paint unsupported');
        if(spec.kind==='clipped-ellipse'&&(!['""'].includes(st.content)||!['TopLeft','TopRight','BottomRight','BottomLeft'].every(corner=>st[`border${corner}Radius`]==='50%')))throw new Error('Decoration geometry changed');
        return {sides,fill:spec.kind==='clipped-ellipse'?st.backgroundColor:'transparent'};
      },{selector,index,ref:node.sourceRef,spec});
      const key=JSON.stringify([spec,properties,node.boxCssPx,m.renderScale]);let captured=cache.get(key);
      if(!captured){
        surface??=await session.context.newPage();await surface.setViewportSize(m.referenceSize);
        await surface.setContent('<!doctype html><html><head><style>html,body{margin:0;padding:0;background:transparent}</style></head><body></body></html>');
        const handle=await surface.evaluateHandle(({properties,spec,box,scale})=>{
          const clip=document.createElement('div');clip.style.cssText=`position:absolute;left:0;top:0;margin:0;padding:0;border:0;overflow:hidden;box-sizing:border-box;width:${box.w}px;height:${box.h}px;transform:scale(${scale});transform-origin:0 0`;
          const paint=document.createElement('div'),outer=spec.outerBox??box;paint.style.cssText=`position:absolute;box-sizing:border-box;margin:0;padding:0;left:${outer.x-box.x}px;top:${outer.y-box.y}px;width:${outer.w}px;height:${outer.h}px`;
          paint.style.backgroundColor=properties.fill;paint.style.borderRadius=spec.kind==='clipped-ellipse'?'50%':'0';
          for(const [index,side] of ['Top','Right','Bottom','Left'].entries()){const border=properties.sides[index];paint.style[`border${side}Width`]=`${border.width}px`;paint.style[`border${side}Style`]=border.style;paint.style[`border${side}Color`]=border.color;}
          clip.append(paint);document.body.append(clip);return clip;
        },{properties,spec,box:node.boxCssPx,scale:m.renderScale});
        const bytes=await handle.asElement().screenshot({animations:'disabled',scale:'css',omitBackground:true});await handle.dispose();
        captured={asset:resolveAsset(`data:image/png;base64,${bytes.toString('base64')}`)};cache.set(key,captured);
        if(!model.assets.some(a=>a.id===captured.asset.id))model.assets.push({...captured.asset,role:'background-art'});
      }
      node.content={assetId:captured.asset.id,artworkOnly:true};
    }
  }
  }finally{await surface?.close();}
}
