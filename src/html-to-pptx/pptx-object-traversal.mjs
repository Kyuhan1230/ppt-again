import path from 'node:path';
import {diagnostic} from './model.mjs';
import {resolveAsset,sha256} from './assets.mjs';
import {EMU_PER_CSS_PX} from './canvas.mjs';
import {readMathTableFallback,readMathTransform} from './math-table-fallback.mjs';
import {composeMathImageFragment} from './math-image-crop.mjs';
import {applyPngDuotone,duotoneColors} from './png-duotone.mjs';
import {validPresetVector,presetVectorMarkup} from './preset-vector.mjs';
import {snippedTextGeometry,snippedTextSvg} from './snip-text.mjs';
import {simpleOuterShadow} from './shadow.mjs';
import {nearlyEllipticalGeometry} from './ellipse-geometry.mjs';
import {gradientEllipseArtwork} from './gradient-ellipse.mjs';
import {bindGradientEllipsePreview} from './native-gradient-ellipse.mjs';
import {readNativeTriangleEnds} from './native-triangle-arrows.mjs';
import {extractNativeEquation,materializeNativeEquationTheme,bindEquationPreview,equationPreviewFromNode} from './native-equations.mjs';
import {parseLineEffects} from './line-effects.mjs';
import {readGraphicFrame,rotatedPresetArtwork} from './pptx-object-readers.mjs';

const elements=n=>[...(n?.childNodes??[])].filter(c=>c.nodeType===1);
const simpleSolidLinePaint=n=>n?.namespaceURI===A&&n.localName==='solidFill'&&[...(n.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/')&&elements(n).length===1&&elements(n)[0].namespaceURI===A&&[...(n.childNodes??[])].every(c=>c.nodeType===1||c.nodeType===3&&!c.data.trim());
const child=(n,name)=>elements(n).find(c=>c.localName===name);
const all=(n,name)=>n?[...n.getElementsByTagNameNS('*',name)]:[];
const attr=(n,k,fallback=null)=>n?.hasAttribute(k)?n.getAttribute(k):fallback;
const num=(n,k,fallback=0)=>Number(attr(n,k,fallback));
const transformFlag=(n,key)=>['1','true'].includes(attr(n,key,'0'));
const visibleResolvedStroke=stroke=>{
  const rgba=/^rgba\(\d+,\d+,\d+,([\d.]+)\)$/.exec(stroke??'');
  return /^#[a-f\d]{6}$/i.test(stroke??'')||Boolean(rgba&&Number(rgba[1])>0);
};
function simpleHairlineLine(line){
  if(!line)return true;
  const parts=elements(line),onlyAttrs=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
  return line.namespaceURI===A&&onlyAttrs(line,['w'])&&parts.filter(n=>n.localName==='solidFill').length<=1&&parts.filter(n=>n.localName==='prstDash').length<=1&&
    parts.every(n=>n.namespaceURI===A&&(n.localName==='solidFill'||n.localName==='prstDash'&&onlyAttrs(n,['val'])&&attr(n,'val')==='solid'&&!elements(n).length));
}
const px=n=>n/EMU_PER_CSS_PX;
const mimeByExt={'.png':'image/png','.jpg':'image/jpeg','.jpeg':'image/jpeg','.svg':'image/svg+xml'};
const P='http://schemas.openxmlformats.org/presentationml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006',MATH='http://schemas.openxmlformats.org/officeDocument/2006/math';
const addAsset=(model,asset)=>{if(!model.assets.some(a=>a.id===asset.id))model.assets.push(asset);};
function validGroupTransform(xfrm){
  const fields={off:['x','y'],ext:['cx','cy'],chOff:['x','y'],chExt:['cx','cy']};
  const allowed=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
  if(xfrm?.namespaceURI!==A||!allowed(xfrm,['rot','flipH','flipV']))return false;
  const values=elements(xfrm);if(values.length!==4||values.some(n=>n.namespaceURI!==A||!fields[n.localName]))return false;
  if(Object.keys(fields).some(name=>values.filter(n=>n.localName===name).length!==1))return false;
  for(const node of values){
    const names=fields[node.localName];if(!allowed(node,names)||elements(node).length)return false;
    for(const key of names){
      const value=attr(node,key,''),coordinate=Number(value),minimum=['ext','chExt'].includes(node.localName)?0:-2147483648;
      if(!/^-?\d+$/.test(value)||!Number.isSafeInteger(coordinate)||coordinate<minimum||coordinate>2147483647)return false;
    }
  }
  const rotation=attr(xfrm,'rot','0');
  return /^-?\d+$/.test(rotation)&&Number.isSafeInteger(Number(rotation))&&['flipH','flipV'].every(key=>['0','1','false','true'].includes(attr(xfrm,key,'0')));
}

// Independently rounded EMU extents can differ by at most half an EMU on
// each axis while describing the same scale. Retain both actual ratios in
// the coordinate mapping; this only classifies the source transform.
function uniformGroupScale(width,height,childWidth,childHeight){
  const sx=width/childWidth,sy=height/childHeight;
  if(Math.abs(sx-sy)>Math.max(sx,sy)*1e-5)return false;
  const w=BigInt(width),h=BigInt(height),cw=BigInt(childWidth),ch=BigInt(childHeight),difference=w*ch-h*cw;
  return 2n*(difference<0n?-difference:difference)<=cw+ch;
}

function plainGroupProperties(pr,transform){
  return pr?.namespaceURI===P&&[...pr.attributes].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/')&&elements(pr).length===1&&elements(pr)[0]===transform;
}

// These leaf objects use the mapped box while their font, stroke and inset
// values remain unchanged in PowerPoint. Tables and charts have different
// group semantics; rotated/vector fallback artwork needs separate handling.
function plainScaledGroup(group){
  for(const object of elements(group)){
    if(['nvGrpSpPr','grpSpPr','extLst'].includes(object.localName))continue;
    if(object.namespaceURI!==P)return false;
    if(object.localName==='grpSp'){
      const pr=child(object,'grpSpPr'),transform=child(pr,'xfrm');
      if(!plainGroupProperties(pr,transform)||!validGroupTransform(transform)||num(transform,'rot')!==0||!['0','false'].includes(attr(transform,'flipH','0'))||!['0','false'].includes(attr(transform,'flipV','0'))||!plainScaledGroup(object))return false;
      continue;
    }
    if(!['sp','cxnSp','pic'].includes(object.localName))return false;
    const pr=child(object,'spPr'),transform=child(pr,'xfrm'),shape=attr(child(pr,'prstGeom'),'prst');
    if(pr?.namespaceURI!==P||transform?.namespaceURI!==A||num(transform,'rot')!==0||!['0','false'].includes(attr(transform,'flipH','0'))||!['0','false'].includes(attr(transform,'flipV','0'))||elements(child(pr,'effectLst')).length||['effectDag','scene3d','sp3d'].some(name=>child(pr,name)))return false;
    if(object.localName==='sp'&&!['rect','roundRect','ellipse','line'].includes(shape)||object.localName==='cxnSp'&&!['line','straightConnector1','bentConnector3'].includes(shape)||object.localName==='pic'&&![null,'rect'].includes(shape))return false;
    if((object.localName==='sp'&&shape!=='line'&&!child(pr,'gradFill'))||object.localName==='pic'){
      const line=child(pr,'ln'),lineRef=child(child(object,'style'),'lnRef');
      // CSS shape borders round fractional pixels and sit inside the box;
      // do not silently accept their changed width or centered geometry.
      const invisibleLine=child(line,'noFill')&&!elements(line).some(n=>['solidFill','gradFill','pattFill'].includes(n.localName));
      const noLinePaint=(!line||elements(line).length===0)&&(!lineRef||attr(lineRef,'idx')==='0');
      if(!invisibleLine&&!noLinePaint)return false;
    }
    if(object.localName==='sp'&&all(child(object,'txBody'),'t').some(t=>t.textContent.length)&&shape!=='rect')return false;
  }
  return true;
}

// A horizontal flip cannot change this narrowly checked solid rectangle.
// The regular shape path retains or explicitly approximates its uniform line.
function plainFlippedRect(object,pr,xfrm){
  const onlyAttrs=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
  if(object?.namespaceURI!==P||object.localName!=='sp'||pr?.namespaceURI!==P||xfrm?.namespaceURI!==A||child(object,'style')||all(child(object,'txBody'),'t').some(n=>n.textContent.length))return false;
  const shapeParts=elements(object);if(shapeParts.some(n=>n.namespaceURI!==P||!['nvSpPr','spPr','txBody'].includes(n.localName))||['nvSpPr','spPr'].some(name=>shapeParts.filter(n=>n.localName===name).length!==1)||shapeParts.filter(n=>n.localName==='txBody').length>1)return false;
  if(!onlyAttrs(xfrm,['rot','flipH','flipV'])||!transformFlag(xfrm,'flipH')||!['0','false'].includes(attr(xfrm,'flipV','0'))||attr(xfrm,'rot','0')!=='0')return false;
  const transformParts=elements(xfrm),off=child(xfrm,'off'),ext=child(xfrm,'ext');
  if(transformParts.length!==2||!off||!ext||transformParts.some(n=>n.namespaceURI!==A)||!onlyAttrs(off,['x','y'])||!onlyAttrs(ext,['cx','cy'])||elements(off).length||elements(ext).length)return false;
  for(const [node,keys,min] of [[off,['x','y'],-2147483648],[ext,['cx','cy'],0]])for(const key of keys){const raw=attr(node,key,'');if(!/^-?\d+$/.test(raw)||!Number.isSafeInteger(Number(raw))||Number(raw)<min||Number(raw)>2147483647)return false;}
  const geometry=child(pr,'prstGeom'),guides=child(geometry,'avLst'),fill=child(pr,'solidFill'),line=child(pr,'ln'),effects=child(pr,'effectLst');
  if(!geometry||geometry.namespaceURI!==A||!onlyAttrs(geometry,['prst'])||attr(geometry,'prst')!=='rect'||elements(geometry).length!==1||guides?.namespaceURI!==A||!onlyAttrs(guides,[])||elements(guides).length)return false;
  if(!fill||fill.namespaceURI!==A||!onlyAttrs(fill,[])||elements(fill).length!==1)return false;
  const color=elements(fill)[0],name=attr(color,'val','');
  if(color.namespaceURI!==A||!onlyAttrs(color,['val'])||elements(color).length||!(color.localName==='srgbClr'&&/^[a-f\d]{6}$/i.test(name)||color.localName==='schemeClr'&&/^[a-zA-Z0-9]+$/.test(name)))return false;
  if(!line||line.namespaceURI!==A||!onlyAttrs(line,['w'])||attr(line,'w')!=='0'||elements(line).some(n=>n.namespaceURI!==A||!['solidFill','noFill','prstDash'].includes(n.localName)))return false;
  const paints=elements(line).filter(n=>['solidFill','noFill'].includes(n.localName)),dashes=elements(line).filter(n=>n.localName==='prstDash');
  if(paints.length!==1||dashes.length>1||dashes.some(n=>!onlyAttrs(n,['val'])||attr(n,'val')!=='solid'||elements(n).length))return false;
  // PowerPoint paints a colored zero-width line. Keep only a simple opaque
  // RGB stroke here so the regular hairline path can retain it with a warning.
  const paint=paints[0],strokeColors=elements(paint),strokeColor=strokeColors[0];
  if(!onlyAttrs(paint,[])||paint.textContent.trim())return false;
  if(paint.localName==='noFill'){if(strokeColors.length)return false;}
  else if(strokeColors.length!==1||strokeColor?.namespaceURI!==A||strokeColor.localName!=='srgbClr'||!onlyAttrs(strokeColor,['val'])||!/^[a-f\d]{6}$/i.test(attr(strokeColor,'val',''))||elements(strokeColor).length||strokeColor.textContent.trim())return false;
  if(effects&&(effects.namespaceURI!==A||!onlyAttrs(effects,[])||elements(effects).length))return false;
  return elements(pr).every(n=>n.namespaceURI===A&&[xfrm,geometry,fill,line,effects].includes(n))&&elements(pr).length===4+(effects?1:0);
}

// A colored PowerPoint hairline is visible even when its width is zero.
// Accept only this explicit, fully transparent solid-line form for formulas.
function transparentMathOutline(line){
  const onlyAttrs=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
  if(line?.namespaceURI!==A||line.localName!=='ln'||!onlyAttrs(line,['w'])||attr(line,'w')!=='0')return false;
  const parts=elements(line),fill=child(line,'solidFill'),dash=child(line,'prstDash');
  if(parts.length!==2||!fill||!dash||parts.some(n=>n.namespaceURI!==A)||!onlyAttrs(fill,[])||!onlyAttrs(dash,['val'])||attr(dash,'val')!=='solid'||elements(dash).length)return false;
  const colors=elements(fill),color=colors[0],alpha=child(color,'alpha');
  return colors.length===1&&color?.namespaceURI===A&&color.localName==='srgbClr'&&onlyAttrs(color,['val'])&&/^[a-f\d]{6}$/i.test(attr(color,'val',''))&&
    elements(color).length===1&&alpha?.namespaceURI===A&&onlyAttrs(alpha,['val'])&&attr(alpha,'val')==='0'&&!elements(alpha).length&&!line.textContent.trim();
}

export function createPptxVisitor({file,doc,rels,relationships,allowPartial,objectContexts,slide,index,model,diagnostics,relationRecords,parts,validateMathPng,renderChartImages,chartPackages,budget,contentTypeFor,workbooks,usedCharts,usedWorkbooks,blockedChartWorkbooks,unverifiedChartTargets,pendingChartImages,pendingEquationImages,chartPointCounter,colorMap,colorScheme,themeDoc,layoutDocs,masterDoc,renderEquationImages,issue,warnObject,placeholderContext,readText,color,setActiveNodeId,setCurrentContext}){
      const seen=new Set();let objectCount=0;
      const uniqueId=base=>{let value=base;while(seen.has(value))value+='-';seen.add(value);return value;};
      const visit=(parent,parentId=null,map={sx:1,sy:1,tx:0,ty:0},depth=0,ownerFile=file,layer='slide')=>{
        const ownerRels=ownerFile===file?rels:relationships(ownerFile);
        for(const object of elements(parent)){
          if(['nvGrpSpPr','grpSpPr','extLst'].includes(object.localName))continue;
          // Placeholder objects define inherited properties, not independently
          // visible text/artwork. Slide objects matching them are parsed below.
          const nonVisualName={sp:'nvSpPr',pic:'nvPicPr',graphicFrame:'nvGraphicFramePr',cxnSp:'nvCxnSpPr',grpSp:'nvGrpSpPr'}[object.localName];
          const nonVisual=child(object,nonVisualName);
          if(layer!=='slide'&&(child(child(nonVisual,'nvPr'),'ph')||['1','true'].includes(attr(child(nonVisual,'cNvPr'),'hidden','0'))))continue;
          if(++objectCount>10000)throw new Error('장표 객체 한도를 초과했습니다.');
          const nv=all(object,'cNvPr')[0],base=attr(nv,'name')||`object-${attr(nv,'id',String(objectCount))}`;
          const key=layer==='slide'?base:`${layer}:${base}`;
          let id=key,suffix=1;while(seen.has(id))id=`${key}-${suffix++}`;seen.add(id);
          setActiveNodeId(id);
          const currentContext={slideId:slide.id,slideNumber:index+1,nodeId:id};setCurrentContext(currentContext);
          objectContexts.set(`${slide.id}:${id}`,{objectName:base,objectIndex:objectCount,objectType:object.localName==='pic'?'image':object.localName==='grpSp'?'group':object.localName==='graphicFrame'?(all(object,'tbl').length?'table':'chart'):all(object,'t').length?'text':'shape'});
          Object.assign(currentContext,objectContexts.get(`${slide.id}:${id}`));
          if(object.namespaceURI===MC&&object.localName==='AlternateContent'){
            const alternatives=elements(object),choices=alternatives.filter(n=>n.namespaceURI===MC&&n.localName==='Choice'),fallbacks=alternatives.filter(n=>n.namespaceURI===MC&&n.localName==='Fallback');
            const fallback=fallbacks.length===1?elements(fallbacks[0]):[],shape=fallback.length===1?fallback[0]:null;
            const math=choices.some(c=>[...c.getElementsByTagNameNS(MATH,'oMath')].length>0);
            let nativeEquation=null,nativeEquationThemeFixed=false;
            if(math){
              try{
                nativeEquation=extractNativeEquation(object);
                // Resolve simple source theme colors before moving the equation
                // to a new presentation. Retain unresolved theme fonts with a warning.
                if(nativeEquation.themeDependencies.length&&nativeEquation.themeDependencies.every(d=>d.startsWith('color:'))){
                  const colors={};
                  for(const dependency of nativeEquation.themeDependencies){
                    const slot=dependency.slice(6),source=elements(child(colorScheme,attr(colorMap,slot,slot)));
                    if(source.length!==1)throw new Error('수식 테마 색상을 확인할 수 없습니다.');
                    const hex=source[0].localName==='sysClr'?attr(source[0],'lastClr',''):source[0].localName==='srgbClr'?attr(source[0],'val',''):'';
                    if(!/^[a-f\d]{6}$/i.test(hex)||elements(source[0]).length)throw new Error('수식 테마 색상을 확인할 수 없습니다.');colors[slot]=hex;
                  }
                  nativeEquation=materializeNativeEquationTheme(nativeEquation,{colors});nativeEquationThemeFixed=true;
                }
              }catch{nativeEquation=null;}
            }
            const tableFallback=math&&alternatives.every(n=>n.namespaceURI===MC&&['Choice','Fallback'].includes(n.localName))&&alternatives.at(-1)===fallbacks[0]?readMathTableFallback(shape):null;
            if(tableFallback&&allowPartial){
              const relation=relationRecords(ownerFile).get(tableFallback.rid);
              if(!relation||relation.type!==`${R}/image`||!relation.target.startsWith('ppt/media/')||!parts[relation.target]||path.posix.extname(relation.target).toLowerCase()!=='.png')throw new Error('수식 그림 관계 또는 이미지가 잘못되었습니다.');
              validateMathPng(relation.target);
              const asset=resolveAsset('math-fallback.png',[{path:'math-fallback.png',mime:'image/png',bytes:parts[relation.target]}]);
              addAsset(model,asset);
              objectContexts.set(`${slide.id}:${id}`,{...objectContexts.get(`${slide.id}:${id}`),objectType:'image'});
              for(const [fragmentIndex,fragment] of tableFallback.fragments.entries()){
                const fragmentId=uniqueId(`${id}::math-cell-${fragmentIndex+1}`);
                const box={x:px(fragment.box.x*map.sx+map.tx),y:px(fragment.box.y*map.sy+map.ty),w:px(fragment.box.w*map.sx),h:px(fragment.box.h*map.sy)};
                const crop=Object.values(fragment.crop).some(Boolean)?fragment.crop:undefined;
                slide.nodes.push({id:fragmentId,kind:'image',boxCssPx:box,zOrder:slide.nodes.length,content:{assetId:asset.id,...(crop?{crop}:{})},style:{opacity:1},sourceRef:{slideId:slide.id,elementId:fragmentId},parentId});
              }
              diagnostics.push({...diagnostic('PPTX_MATH_IMAGE_FALLBACK','수식은 그림으로 보존되며 수식을 개별 편집할 수 없습니다. 그림 배치는 원본과 다를 수 있습니다.',{slideId:slide.id,nodeId:id},'warning'),slideNumber:index+1,objectName:base,objectType:'image',reasonKey:'PPTX_MATH_IMAGE_FALLBACK'});
              if(tableFallback.omittedBorder)diagnostics.push({...diagnostic('PPTX_MATH_TABLE_BORDER_OMITTED','수식 대체 표의 테두리는 별도 선으로 옮기지 않아 이미지에 포함되지 않은 부분이 빠질 수 있습니다.',{slideId:slide.id,nodeId:id},'warning'),slideNumber:index+1,objectName:base,objectType:'image',reasonKey:'PPTX_MATH_TABLE_BORDER_OMITTED'});
              continue;
            }
            const pr=shape?.namespaceURI===P&&shape.localName==='sp'?child(shape,'spPr'):null,xfrm=child(pr,'xfrm'),off=child(xfrm,'off'),ext=child(xfrm,'ext');
            const geom=child(pr,'prstGeom'),fill=child(pr,'blipFill'),blip=child(fill,'blip'),stretch=child(fill,'stretch'),fillRect=child(stretch,'fillRect'),srcRect=child(fill,'srcRect');
            if(math&&(elements(fill).filter(n=>n.localName==='srcRect').length>1||elements(stretch).filter(n=>n.localName==='fillRect').length>1))throw new Error('수식 그림의 자르기 사각형이 중복되었습니다.');
            const outline=child(pr,'ln'),shapeParts=elements(shape),plainShape=shapeParts.every(n=>n.namespaceURI===P&&['nvSpPr','spPr','txBody'].includes(n.localName))&&['nvSpPr','spPr'].every(name=>shapeParts.filter(n=>n.localName===name).length===1)&&shapeParts.filter(n=>n.localName==='txBody').length<=1&&!all(shape,'ph').length;
            const safePr=elements(pr).every(n=>n.namespaceURI===A&&['xfrm','prstGeom','blipFill',...(outline?['ln']:[])].includes(n.localName))&&
              (elements(pr).length===3&&!outline||elements(pr).length===4&&plainShape&&transparentMathOutline(outline));
            const mathFallback=math&&alternatives.every(n=>n.namespaceURI===MC&&['Choice','Fallback'].includes(n.localName))&&alternatives.at(-1)===fallbacks[0]&&shape&&pr?.namespaceURI===P&&xfrm?.namespaceURI===A&&geom?.namespaceURI===A&&attr(geom,'prst')==='rect'&&fill?.namespaceURI===A&&blip?.namespaceURI===A&&stretch?.namespaceURI===A&&
              safePr&&elements(xfrm).length===2&&elements(xfrm).every(n=>n.namespaceURI===A&&['off','ext'].includes(n.localName))&&
              elements(fill).length===2+(srcRect?1:0)&&elements(fill).every(n=>n.namespaceURI===A&&['blip','srcRect','stretch'].includes(n.localName))&&elements(blip).length===0&&elements(stretch).length<=1&&elements(stretch).every(n=>n.namespaceURI===A&&n.localName==='fillRect')&&
              !all(shape,'t').some(t=>t.textContent.trim());
            if(mathFallback&&(nativeEquation||allowPartial)){
              const transform=readMathTransform(xfrm);
              if(transform.rotation||transform.flipH||transform.flipV){issue('회전·뒤집힌 수식 그림은 아직 지원하지 않습니다.',id);continue;}
              if(!allowPartial&&(!plainShape||!['x','y','w','h'].every(key=>transform.box[key]===nativeEquation.sourceBox[key]))){issue('수식과 대체 그림의 원본 위치 또는 도형 효과를 확인할 수 없습니다.',id);continue;}
              const rid=blip.getAttributeNS(R,'embed'),relation=relationRecords(ownerFile).get(rid);
              if(blip.hasAttributeNS(R,'link')||!relation||relation.type!==`${R}/image`||!relation.target.startsWith('ppt/media/')||!parts[relation.target]||path.posix.extname(relation.target).toLowerCase()!=='.png')throw new Error('수식 그림 관계 또는 이미지가 잘못되었습니다.');
              validateMathPng(relation.target);
              const asset=resolveAsset('math-fallback.png',[{path:'math-fallback.png',mime:'image/png',bytes:parts[relation.target]}]);
              addAsset(model,asset);
              const fragment=composeMathImageFragment(transform.box,{fillRect,srcRect});
              if(!fragment){issue('수식 그림의 채우기가 도형 밖에 있어 표시할 수 없습니다.',id);continue;}
              const box={x:px(fragment.box.x*map.sx+map.tx),y:px(fragment.box.y*map.sy+map.ty),w:px(fragment.box.w*map.sx),h:px(fragment.box.h*map.sy)};
              const crop=Object.values(fragment.crop).some(Boolean)?fragment.crop:undefined;
              objectContexts.set(`${slide.id}:${id}`,{...objectContexts.get(`${slide.id}:${id}`),objectType:'image'});
              const imageNode={id,kind:'image',boxCssPx:box,zOrder:slide.nodes.length,content:{assetId:asset.id,...(crop?{crop}:{})},style:{opacity:1},sourceRef:{slideId:slide.id,elementId:id},parentId};
              if(nativeEquation){
                try{imageNode.content.preservedNative={kind:'equation',payload:bindEquationPreview(nativeEquation,fragment.box,equationPreviewFromNode(imageNode,asset))};}catch{}
              }
              const restored=Boolean(imageNode.content.preservedNative),code=restored?'PPTX_EQUATION_NATIVE_PRESERVED':'PPTX_MATH_IMAGE_FALLBACK',message=restored?'HTML에서는 수식을 그림으로 표시하며, 다시 만든 PowerPoint에는 편집 가능한 수식이 복원됩니다.':'수식은 그림으로 보존되며 수식을 개별 편집할 수 없습니다. 그림 배치는 원본과 다를 수 있습니다.';
              if(!restored&&!allowPartial){issue('수식의 원본 편집 정보를 안전하게 보존할 수 없습니다.',id);continue;}
              slide.nodes.push(imageNode);
              diagnostics.push({...diagnostic(code,message,{slideId:slide.id,nodeId:id},'warning'),slideNumber:index+1,objectName:base,objectType:'image',reasonKey:code});
              if(restored&&(nativeEquation.themeDependencies.length||nativeEquationThemeFixed))diagnostics.push({...diagnostic('PPTX_EQUATION_THEME_APPROXIMATED','수식에 원본 테마 글꼴 또는 색상이 있어 PowerPoint에서 모양이 달라질 수 있습니다.',{slideId:slide.id,nodeId:id},'warning'),slideNumber:index+1,objectName:base,objectType:'equation',reasonKey:nativeEquationThemeFixed?'PPTX_EQUATION_THEME_FIXED':'PPTX_EQUATION_THEME_APPROXIMATED'});
              continue;
            }
            // When no faithful PNG fallback exists, render just the sanitized
            // native equation in a temporary presentation with known geometry.
            if(nativeEquation&&typeof renderEquationImages==='function'&&layer==='slide'&&!nativeEquation.themeDependencies.length&&shape?.namespaceURI===P&&shape.localName==='sp'){
              let transform=null;try{transform=readMathTransform(child(child(shape,'spPr'),'xfrm'));}catch{}
              const src=nativeEquation.sourceBox,same=transform&&!transform.rotation&&!transform.flipH&&!transform.flipV&&['x','y','w','h'].every(key=>transform.box[key]===src[key]);
              if(same){
                const box={x:px(src.x*map.sx+map.tx),y:px(src.y*map.sy+map.ty),w:px(src.w*map.sx),h:px(src.h*map.sy)};
                const imageNode={id,kind:'image',boxCssPx:box,zOrder:slide.nodes.length,content:{assetId:'pending-equation'},style:{opacity:1},sourceRef:{slideId:slide.id,elementId:id},parentId};
                slide.nodes.push(imageNode);pendingEquationImages.push({slideId:slide.id,slideNumber:index+1,nodeId:id,objectName:base,node:imageNode,equation:nativeEquation});
                if(nativeEquationThemeFixed)diagnostics.push({...diagnostic('PPTX_EQUATION_THEME_APPROXIMATED','수식의 테마 색을 현재 색상으로 고정했습니다.',{slideId:slide.id,nodeId:id},'warning'),slideNumber:index+1,objectName:base,objectType:'equation',reasonKey:'PPTX_EQUATION_THEME_FIXED'});
                continue;
              }
            }
          }
          if(!['sp','cxnSp','pic','grpSp','graphicFrame'].includes(object.localName)){issue('이 객체는 아직 지원하지 않습니다.',id);continue;}
          const group=object.localName==='grpSp',pr=child(object,group?'grpSpPr':'spPr');
          let xfrm=object.localName==='graphicFrame'?child(object,'xfrm'):child(pr,'xfrm');
          if(!xfrm&&object.localName==='sp'&&layer==='slide'&&!parentId){
            const inheritedPlaceholder=placeholderContext(object);
            if(inheritedPlaceholder.ph&&!inheritedPlaceholder.ambiguousLayout)xfrm=child(child(inheritedPlaceholder.matchedLayout,'spPr'),'xfrm')??child(child(inheritedPlaceholder.masterShape,'spPr'),'xfrm');
          }
          if(!xfrm){issue('마스터에 상속된 객체 위치는 아직 지원하지 않습니다.',id);continue;}
          if(group&&!validGroupTransform(xfrm))throw new Error('그룹 좌표·배율이 잘못되었습니다.');
          if(['flipH','flipV'].some(key=>!['0','1','false','true'].includes(attr(xfrm,key,'0'))))throw new Error('객체 뒤집기 값이 잘못되었습니다.');
          const position=child(xfrm,'off'),extent=child(xfrm,'ext'),isLine=object.localName==='cxnSp'||attr(child(pr,'prstGeom'),'prst')==='line';
          if(!position||!extent||!['x','y'].every(k=>Number.isFinite(num(position,k,NaN)))||!['cx','cy'].every(k=>Number.isFinite(num(extent,k,NaN))&&num(extent,k)>=0)||!Number.isFinite(num(xfrm,'rot')))throw new Error('객체 좌표·크기·회전값이 잘못되었습니다.');
          if(!isLine&&(num(extent,'cx')===0||num(extent,'cy')===0)){issue('너비 또는 높이가 0인 객체는 화면 재현을 확정할 수 없습니다.',id,'PPTX_ZERO_SIZE_OBJECT_UNSUPPORTED');continue;}
          const off=child(xfrm,'off'),ext=child(xfrm,'ext');
          const raw={x:num(off,'x'),y:num(off,'y'),w:num(ext,'cx'),h:num(ext,'cy')};
          let box={x:px(raw.x*map.sx+map.tx),y:px(raw.y*map.sy+map.ty),w:px(raw.w*map.sx),h:px(raw.h*map.sy)},rotatedLineEndpoints=null;
          const rotation=num(xfrm,'rot'),lineShape=attr(child(pr,'prstGeom'),'prst');
          if(rotation!==0&&isLine&&['line','straightConnector1'].includes(lineShape)&&Number.isSafeInteger(rotation)&&rotation%5400000===0&&Math.abs(map.sx-map.sy)<1e-9){
            const turns=((rotation/5400000)%4+4)%4,cx=raw.x+raw.w/2,cy=raw.y+raw.h/2,flipH=transformFlag(xfrm,'flipH'),flipV=transformFlag(xfrm,'flipV');
            const toSlide=(x,y)=>{const dx=x-cx,dy=y-cy,[rx,ry]=turns===0?[dx,dy]:turns===1?[-dy,dx]:turns===2?[-dx,-dy]:[dy,-dx];return {x:px((cx+rx)*map.sx+map.tx),y:px((cy+ry)*map.sy+map.ty)};};
            const start=toSlide(raw.x+(flipH?raw.w:0),raw.y+(flipV?raw.h:0)),end=toSlide(raw.x+(flipH?0:raw.w),raw.y+(flipV?0:raw.h));
            rotatedLineEndpoints={start,end};box={x:Math.min(start.x,end.x),y:Math.min(start.y,end.y),w:Math.abs(end.x-start.x),h:Math.abs(end.y-start.y)};
          }
          // Bounds describe known unrotated PPT coordinates, not a rendered original image.
          const bounds={x:box.x/slide.widthCssPx,y:box.y/slide.heightCssPx,w:box.w/slide.widthCssPx,h:box.h/slide.heightCssPx};
          if(Object.values(bounds).every(Number.isFinite)&&bounds.x>=0&&bounds.y>=0&&bounds.w>0&&bounds.h>0&&bounds.x+bounds.w<=1&&bounds.y+bounds.h<=1)objectContexts.get(`${slide.id}:${id}`).bounds=bounds;
          const node={id,kind:'shape',boxCssPx:box,zOrder:slide.nodes.length,content:{},style:{opacity:1},sourceRef:{slideId:slide.id,elementId:id},parentId};
          let pictureBorder=null;
          let hairlineApprox=false;
          let lineArrowSpecs=[];
          const gradientEllipse=layer==='slide'&&object.localName==='sp'&&attr(child(pr,'prstGeom'),'prst')==='ellipse'&&child(pr,'gradFill')&&gradientEllipseArtwork({object,box,map,colorMap,colorScheme,themeDoc,slideDoc:doc,layoutDocs,masterDoc});
          if(gradientEllipse){
            const asset=resolveAsset('gradient-ellipse.svg',[{path:'gradient-ellipse.svg',mime:'image/svg+xml',bytes:Buffer.from(gradientEllipse.svg)}]);
            addAsset(model,asset);
            const gradientNode={...node,kind:'image',boxCssPx:gradientEllipse.box,content:{assetId:asset.id,...(gradientEllipse.usesSystemColor?{systemColorFixed:true}:{})}};
            try{gradientNode.content.preservedNative={kind:'gradientEllipse',payload:bindGradientEllipsePreview(gradientEllipse.native,gradientNode,asset)};}
            catch{if(!allowPartial){issue('그라데이션 타원의 원본 편집 정보를 안전하게 보존할 수 없습니다.',id);continue;}gradientNode.content.gradientImageFallback=true;}
            slide.nodes.push(gradientNode);
            if(gradientNode.content.preservedNative)warnObject(id,'PPTX_GRADIENT_NATIVE_PRESERVED','HTML에서는 타원을 그림으로 표시하며 PowerPoint에서 채움과 테두리를 편집할 수 있습니다.');
            else warnObject(id,'PPTX_GRADIENT_IMAGE_FALLBACK','그라데이션 도형을 그림으로 보존했으며 개별 편집할 수 없습니다.');
            if(gradientEllipse.usesSystemColor)warnObject(id,'PPTX_SYSTEM_COLOR_APPROXIMATED','저장된 시스템 색상을 고정하여 화면 설정에 따라 원본과 다를 수 있습니다.');
            continue;
          }
          const transformed=(num(xfrm,'rot')!==0&&!rotatedLineEndpoints||(group?['flipH','flipV'].some(key=>transformFlag(xfrm,key)):!['cxnSp'].includes(object.localName)&&!['line'].includes(attr(child(pr,'prstGeom'),'prst'))&&(transformFlag(xfrm,'flipH')||transformFlag(xfrm,'flipV'))))&&!plainFlippedRect(object,pr,xfrm);
          const textShape=child(object,'txBody');
          const snipped=allowPartial&&object.localName==='sp'&&all(textShape,'t').some(t=>t.textContent.length)?snippedTextGeometry(child(pr,'prstGeom'),xfrm,raw,map):null;
          const supportedPresetArrow=object.localName==='sp'&&['downArrow','rightArrow'].includes(attr(child(pr,'prstGeom'),'prst'));
          if(transformed&&!snipped||supportedPresetArrow){
            const artwork=(allowPartial||supportedPresetArrow)&&rotatedPresetArtwork(object,pr,xfrm,box,map,color,colorScheme,colorMap,themeDoc,`${slide.id}:${id}`);
            if(!artwork){if(transformed){issue('회전·뒤집힌 객체는 아직 지원하지 않습니다.',id);continue;}}
            else{
              const asset=resolveAsset('shape.svg',[{path:'shape.svg',mime:'image/svg+xml',bytes:Buffer.from(artwork.svg)}]);
              addAsset(model,asset);
              slide.nodes.push({...node,kind:'image',boxCssPx:artwork.box,content:{assetId:asset.id,editableVector:artwork.vector}});
              if(artwork.hairline)warnObject(id,'PPTX_HAIRLINE_APPROXIMATED','가는 선을 1px로 근사해 두께가 원본과 다를 수 있습니다.');
              if(!['ellipse','downArrow','rightArrow'].includes(artwork.vector.shape))warnObject(id,'PPTX_SHAPE_IMAGE_APPROXIMATED','HTML에서는 SVG 도형을 편집할 수 있지만, 다시 만든 PPT에서는 그림으로 저장되어 개별 편집할 수 없습니다.');
              continue;
            }
          }
          if(object.localName==='graphicFrame'){readGraphicFrame({object,node,ownerFile,relationRecords,parts,chartPackages,budget,contentTypeFor,workbooks,renderChartImages,usedCharts,usedWorkbooks,blockedChartWorkbooks,unverifiedChartTargets,layer,nv,doc,slide,index,id,base,diagnostics,pendingChartImages,chartPointCounter,model,box,readText,color,allowPartial,map});continue;}
          if(group){
            if(depth>=32){issue('그룹 중첩 깊이가 지원 한도를 초과합니다.',id);continue;}
            node.kind='group';slide.nodes.push(node);
            const co=child(xfrm,'chOff'),ce=child(xfrm,'chExt');
            if(!co||!ce||!['x','y'].every(k=>Number.isFinite(num(co,k,NaN)))||!['cx','cy'].every(k=>Number.isFinite(num(ce,k,NaN))&&num(ce,k)>=0))throw new Error('그룹 좌표·배율이 잘못되었습니다.');
            if(num(ce,'cx')===0||num(ce,'cy')===0){issue('크기가 0인 그룹 내부 좌표는 화면 재현을 확정할 수 없습니다.',id,'PPTX_ZERO_SIZE_OBJECT_UNSUPPORTED');continue;}
            const sx=raw.w/num(ce,'cx'),sy=raw.h/num(ce,'cy');
            if(!Number.isFinite(sx)||!Number.isFinite(sy)||sx<=0||sy<=0)throw new Error('그룹 좌표·배율이 잘못되었습니다.');
            if(raw.w!==num(ce,'cx')||raw.h!==num(ce,'cy')){
              if(!plainGroupProperties(pr,xfrm)){issue('그룹의 추가 효과는 아직 지원하지 않습니다.',id);continue;}
              const uniform=uniformGroupScale(raw.w,raw.h,num(ce,'cx'),num(ce,'cy'));
              if(!uniform||!plainScaledGroup(object)){
                warnObject(id,'PPTX_GROUP_SCALE_APPROXIMATED','배율이 적용된 그룹의 위치와 크기를 옮겼지만 글자 크기와 선 굵기는 원본과 다를 수 있습니다.');
              }
            }
            visit(object,id,{sx:map.sx*sx,sy:map.sy*sy,tx:map.tx+map.sx*(raw.x-num(co,'x')*sx),ty:map.ty+map.sy*(raw.y-num(co,'y')*sy)},depth+1,ownerFile,layer);continue;
          }
          const unsupported=['custGeom','gradFill','pattFill','blipFill','effectDag','scene3d','sp3d'];
          const unsupportedPaint=elements(pr).some(n=>unsupported.includes(n.localName)&&!['gradFill','custGeom'].includes(n.localName));
          const effects=elements(child(pr,'effectLst'));
          const nativeLineEffects=(()=>{
            // Preserve only a simple, unrotated, horizontal native line whose
            // glow and inner shadow are fully described by bounded values.
            const onlyAttrs=(node,names)=>[...(node?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
            const geometry=child(pr,'prstGeom'),guides=child(geometry,'avLst'),line=child(pr,'ln'),parts=elements(line);
            if(!isLine||!['line','straightConnector1'].includes(attr(geometry,'prst'))||rotation!==0||transformFlag(xfrm,'flipH')||transformFlag(xfrm,'flipV')||raw.h!==0||raw.w<=0||Math.abs(map.sx-1)>1e-9||Math.abs(map.sy-1)>1e-9||unsupportedPaint||child(pr,'custGeom')||child(pr,'gradFill'))return null;
            const shapeParts=elements(pr);
            if(!onlyAttrs(pr,[])||shapeParts.some(n=>n.namespaceURI!==A||!['xfrm','prstGeom','noFill','ln','effectLst'].includes(n.localName))||['xfrm','prstGeom','ln','effectLst'].some(name=>shapeParts.filter(n=>n.localName===name).length!==1)||shapeParts.filter(n=>n.localName==='noFill').length>1)return null;
            if(geometry?.namespaceURI!==A||!onlyAttrs(geometry,['prst'])||guides?.namespaceURI!==A||!onlyAttrs(guides,[])||elements(guides).length||elements(geometry).length!==1)return null;
            if(line?.namespaceURI!==A||!onlyAttrs(line,['w','cap','cmpd','algn'])||!/^\d+$/.test(attr(line,'w',''))||Number(attr(line,'w'))<=0||attr(line,'cap','flat')!=='flat'||attr(line,'cmpd','sng')!=='sng'||attr(line,'algn','ctr')!=='ctr')return null;
            if(parts.filter(n=>n.localName==='solidFill').length!==1||parts.filter(n=>n.localName==='prstDash').length>1||parts.some(n=>n.namespaceURI!==A||!(n.localName==='solidFill'&&onlyAttrs(n,[])&&elements(n).length===1&&elements(n)[0].namespaceURI===A||n.localName==='prstDash'&&onlyAttrs(n,['val'])&&attr(n,'val')==='solid'&&!elements(n).length)))return null;
            const resolveTheme=name=>{
              const slot=child(colorScheme,attr(colorMap,name,name)),values=elements(slot),entry=values[0],hex=attr(entry,'val','');
              return slot?.namespaceURI===A&&values.length===1&&entry.namespaceURI===A&&entry.localName==='srgbClr'&&onlyAttrs(entry,['val'])&&!elements(entry).length&&/^[a-f\d]{6}$/i.test(hex)?`#${hex.toLowerCase()}`:null;
            };
            return parseLineEffects(child(pr,'effectLst'),resolveTheme);
          })();
          const complexPaint=unsupportedPaint||effects.length;
          const pictureApprox=object.localName==='pic'&&allowPartial&&(child(pr,'gradFill')||child(pr,'custGeom')||complexPaint);
          const shapeGeometry=attr(child(pr,'prstGeom'),'prst');
          const roundedPicture=object.localName==='pic'&&(shapeGeometry==='ellipse'||allowPartial&&nearlyEllipticalGeometry(child(pr,'custGeom')));
          const pictureShadow=roundedPicture&&allowPartial&&effects.length===1&&Math.abs(map.sx-map.sy)<1e-7?simpleOuterShadow(effects[0],map.sx):null;
          const shadowApprox=allowPartial&&object.localName==='sp'&&['rect','roundRect'].includes(shapeGeometry)&&Boolean(child(pr,'solidFill'))&&!child(pr,'gradFill')&&!child(pr,'custGeom')&&!unsupportedPaint&&effects.length===1&&effects[0].namespaceURI===A&&effects[0].localName==='outerShdw';
          const shadow=shadowApprox&&Math.abs(map.sx-map.sy)<1e-7?simpleOuterShadow(effects[0],map.sx):null;
          if(pictureApprox){
            warnObject(id,'PPTX_IMAGE_APPEARANCE_APPROXIMATED',roundedPicture?'사진의 자유형 마스크를 타원으로 근사했으며 일부 효과가 원본과 다를 수 있습니다.':'사진은 보존하지만 자유형 마스크와 그림자 등 일부 효과가 생략되어 원본과 다를 수 있습니다.');
          }else if(shadowApprox){
            const code=shadow?'PPTX_SHADOW_APPROXIMATED':'PPTX_SHADOW_OMITTED';
            warnObject(id,code,shadow?'바깥 그림자는 CSS로 근사했으며 PPT로 다시 저장할 때 빠질 수 있습니다.':'바깥 그림자는 표시하지 않았습니다.');
          }else{
            if(child(pr,'gradFill'))issue('도형 그라데이션 채움은 아직 지원하지 않습니다.',id,'PPTX_SHAPE_GRADIENT_UNSUPPORTED');
            if(child(pr,'custGeom'))issue('자유형 벡터 경로 도형은 아직 지원하지 않습니다.',id,'PPTX_CUSTOM_GEOMETRY_UNSUPPORTED');
            if(complexPaint&&!nativeLineEffects)issue('복잡한 도형·채움·효과는 아직 지원하지 않습니다.',id);
          }
          const objectStyle=child(object,'style');
          const styleEntry=(list,ref)=>{const idx=num(ref,'idx');return Number.isInteger(idx)&&idx>0?elements(all(themeDoc,list)[0])[idx-1]:null;};
          const inheritedPaint=(fill,ref)=>{
            if(fill?.localName!=='solidFill')return null;
            const c=elements(fill);if(c.length!==1)return null;
            if(c[0].localName==='schemeClr'&&attr(c[0],'val')==='phClr')return elements(c[0]).length?null:color(ref);
            return color(fill);
          };
          let inheritedFill=null,inheritedStroke=null,inheritedStrokeWidth=0,styleUnsupported=false;
          const fillRef=child(objectStyle,'fillRef'),lineRef=child(objectStyle,'lnRef'),effectRef=child(objectStyle,'effectRef');
          if(fillRef&&!elements(pr).some(n=>['solidFill','noFill','blipFill','gradFill','pattFill','grpFill'].includes(n.localName))){
            inheritedFill=num(fillRef,'idx')===0?'transparent':inheritedPaint(styleEntry('fillStyleLst',fillRef),fillRef);
            if(inheritedFill===null)styleUnsupported=true;
          }
          const explicitLine=child(pr,'ln');
          // A shape may override only the line color while retaining the
          // theme's line width. Color and width inherit independently.
          const referencedLine=styleEntry('lnStyleLst',lineRef),referencedWidth=referencedLine?.localName==='ln'&&referencedLine.namespaceURI===A&&Number.isFinite(num(referencedLine,'w',NaN))&&num(referencedLine,'w')>=0?px(num(referencedLine,'w')):0;
          if(lineRef&&!elements(explicitLine).some(n=>['solidFill','noFill','gradFill','pattFill'].includes(n.localName))){
            const entry=styleEntry('lnStyleLst',lineRef);
            if(num(lineRef,'idx')===0)inheritedStroke='transparent';
            else if(entry?.localName==='ln'&&entry.namespaceURI===A&&attr(entry,'cap','flat')==='flat'&&attr(entry,'cmpd','sng')==='sng'&&attr(entry,'algn','ctr')==='ctr'&&Number.isFinite(num(entry,'w',NaN))&&num(entry,'w')>=0&&(!child(entry,'prstDash')||attr(child(entry,'prstDash'),'val')==='solid')&&elements(entry).every(n=>n.namespaceURI===A&&['solidFill','noFill','prstDash','miter'].includes(n.localName))){
              inheritedStroke=child(entry,'noFill')?'transparent':inheritedPaint(child(entry,'solidFill'),lineRef);
              inheritedStrokeWidth=inheritedStroke==='transparent'?0:px(num(explicitLine,'w',num(entry,'w')));
            }
            if(inheritedStroke===null)styleUnsupported=true;
          }
          if(effectRef&&num(effectRef,'idx')!==0){
            const effect=styleEntry('effectStyleLst',effectRef);
            if(!effect||elements(child(effect,'effectLst')).length||elements(effect).some(n=>n.localName!=='effectLst'))styleUnsupported=true;
          }
          if(styleUnsupported)issue('상속된 도형 채움·선·효과는 아직 지원하지 않습니다.',id);
          if(object.localName==='pic'){
            const line=explicitLine,lineFill=child(line,'solidFill');
            if(lineFill&&child(line,'noFill'))throw new Error('그림 테두리 채움이 중복되었습니다.');
            const linePaint=lineFill?color(lineFill):inheritedStroke;
            const visibleLine=visibleResolvedStroke(linePaint);
            const geometrySupported=roundedPicture||!child(pr,'custGeom')&&[null,'rect'].includes(shapeGeometry);
            const lineSupported=(!line||attr(line,'cmpd','sng')==='sng'&&attr(line,'algn','ctr')==='ctr'&&(!child(line,'prstDash')||attr(child(line,'prstDash'),'val')==='solid')&&elements(line).every(n=>n.namespaceURI===A&&['solidFill','noFill','prstDash','round','bevel','miter'].includes(n.localName)))&&geometrySupported;
            if((line||lineRef)&&visibleLine&&!lineSupported){
              if(allowPartial)warnObject(id,'PPTX_IMAGE_APPEARANCE_APPROXIMATED','그림의 복잡한 테두리는 표시하지 않았습니다.');
              else issue('그림의 복잡한 테두리는 아직 지원하지 않습니다.',id);
            }else if((line||lineRef)&&!child(line,'noFill')&&visibleLine&&lineSupported){
              if(line?.hasAttribute('w')&&(!/^\+?\d+$/.test(attr(line,'w','').trim())||!Number.isSafeInteger(Number(attr(line,'w')))))throw new Error('그림 테두리 너비가 잘못되었습니다.');
              const rawWidth=line?.hasAttribute('w')?num(line,'w',NaN):null,sourceWidth=rawWidth===null?referencedWidth:px(rawWidth),hairline=sourceWidth===0,width=hairline?1:sourceWidth;
              if(!Number.isFinite(width)||width<0||width>1024)throw new Error('그림 테두리 너비가 잘못되었습니다.');
              if(hairline&&!simpleHairlineLine(line)){
                if(allowPartial)warnObject(id,'PPTX_IMAGE_APPEARANCE_APPROXIMATED','그림의 복잡한 테두리는 표시하지 않았습니다.');
                else issue('그림의 복잡한 테두리는 아직 지원하지 않습니다.',id);
              }else{pictureBorder={stroke:linePaint,strokeWidth:width,shape:roundedPicture?'ellipse':'rect'};if(hairline)hairlineApprox=true;}
            }
            node.kind='image';const blip=all(object,'blip')[0],target=ownerRels.get(attr(blip,'r:embed'));
            const effectsOnBlip=elements(blip),duotones=effectsOnBlip.filter(n=>n.namespaceURI===A&&n.localName==='duotone');
            const blipFill=child(object,'blipFill'),rect=child(blipFill,'srcRect');
            let crop;
            if(rect){
              crop=Object.fromEntries([['left','l'],['top','t'],['right','r'],['bottom','b']].map(([key,name])=>[key,num(rect,name)]));
              const fillRect=child(child(blipFill,'stretch'),'fillRect');
              const valid=Object.values(crop).every(v=>Number.isInteger(v)&&v>=0&&v<100000)&&crop.left+crop.right<100000&&crop.top+crop.bottom<100000;
              if(!valid)throw new Error('그림 자르기 좌표가 잘못되었습니다.');
              if(!child(blipFill,'stretch')||fillRect&&['l','t','r','b'].some(side=>num(fillRect,side)!==0))issue('이 그림의 자르기 또는 채우기는 지원하지 않습니다.',id);
              if(!Object.values(crop).some(Boolean))crop=undefined;
            }
            if(!target||!parts[target]){issue('내장 그림 자산이 없습니다.',id);continue;}
            const extension=path.posix.extname(target).toLowerCase(),declaredMime=mimeByExt[extension];if(!declaredMime){issue('이 그림 형식은 지원하지 않습니다.',id);continue;}
            // Some files swap JPEG/PNG labels. PptxGenJS can also write SVG
            // bytes into the raster fallback while linking the same bytes as
            // an SVG. Only recover that exact, explicitly linked case; the
            // regular asset size, MIME and SVG safety checks still apply.
            const fallbackBytes=parts[target],raster=['image/png','image/jpeg'].includes(declaredMime);
            const jpeg=raster&&fallbackBytes.length>=3&&fallbackBytes[0]===0xff&&fallbackBytes[1]===0xd8&&fallbackBytes[2]===0xff;
            const png=raster&&fallbackBytes.length>=8&&[137,80,78,71,13,10,26,10].every((v,i)=>fallbackBytes[i]===v);
            const vectors=all(blip,'svgBlip'),vector=vectors.length===1?vectors[0]:null,ext=vector?.parentNode,extList=ext?.parentNode;
            const vectorRelation=vector&&relationRecords(ownerFile).get(attr(vector,'r:embed')),vectorTarget=vectorRelation?.target;
            const svgFallback=raster&&!jpeg&&!png&&vector?.namespaceURI==='http://schemas.microsoft.com/office/drawing/2016/SVG/main'&&
              ext?.namespaceURI===A&&ext.localName==='ext'&&attr(ext,'uri')==='{96DAC541-7B7A-43D3-8B79-37D633B846F1}'&&
              extList?.namespaceURI===A&&extList.localName==='extLst'&&extList.parentNode===blip&&vectorRelation?.type===`${R}/image`&&
              vectorTarget&&path.posix.extname(vectorTarget).toLowerCase()==='.svg'&&contentTypeFor(vectorTarget)==='image/svg+xml'&&parts[vectorTarget]&&
              Buffer.from(fallbackBytes).equals(Buffer.from(parts[vectorTarget]));
            const bytes=svgFallback?parts[vectorTarget]:fallbackBytes;
            const mime=svgFallback?'image/svg+xml':jpeg?'image/jpeg':png?'image/png':declaredMime;
            const assetName='image'+(svgFallback?'.svg':jpeg?'.jpg':png?'.png':extension);
            let asset=resolveAsset(assetName,[{path:assetName,mime,bytes}]),duotoneBaked=false;
            if(allowPartial&&mime==='image/png'&&duotones.length===1&&effectsOnBlip.every(n=>n.namespaceURI===A&&['duotone','alphaModFix','extLst'].includes(n.localName))){
              const endpoints=duotoneColors(duotones[0],key=>{
                const mapped=attr(colorMap,key,key),slot=child(colorScheme,mapped),values=elements(slot);
                return values.length===1?values[0]:null;
              });
              if(endpoints){
                const transformed=applyPngDuotone(asset.bytes,endpoints);
                if(transformed){asset=resolveAsset('duotone.png',[{path:'duotone.png',mime:'image/png',bytes:transformed}]);duotoneBaked=true;}
              }
            }
            const imageEffects=effectsOnBlip.some(n=>!['alphaModFix','extLst'].includes(n.localName)&&!(duotoneBaked&&n===duotones[0]))||all(blip,'imgEffect').length>0;
            if(duotoneBaked)warnObject(id,'PPTX_IMAGE_DUOTONE_BAKED','듀오톤 색상 효과를 그림에 적용했습니다. 효과를 별도 설정으로 편집할 수 없습니다.');
            if(imageEffects){
              if(allowPartial&&!pictureApprox)warnObject(id,'PPTX_IMAGE_APPEARANCE_APPROXIMATED','사진의 색상 및 그림 효과를 생략해 원본과 다를 수 있습니다.');
              else if(!allowPartial)issue('그림의 색상 또는 효과는 아직 지원하지 않습니다.',id,'PPTX_IMAGE_UNSUPPORTED');
            }
            addAsset(model,asset);
            node.content={assetId:asset.id,...(crop?{crop}:{}),...(duotoneBaked?{duotoneBaked:true}:{}),...(roundedPicture?{rounding:true}:{})};node.style.opacity=num(child(blip,'alphaModFix'),'amt',100000)/100000;
            if(pictureShadow){node.style.shadow=pictureShadow;warnObject(id,'PPTX_SHADOW_APPROXIMATED','사진의 바깥 그림자를 CSS로 근사했으며 PPT로 다시 저장할 때 빠질 수 있습니다.');}
          }else{
            const geometry=child(pr,'prstGeom'),shape=attr(geometry,'prst'),line=child(pr,'ln'),tx=child(object,'txBody');
            if(line?.hasAttribute('w')&&(!/^\+?\d+$/.test(attr(line,'w','').trim())||!Number.isSafeInteger(Number(attr(line,'w')))))throw new Error('선 너비가 잘못되었습니다.');
            let radius=0;
            if(shape==='roundRect'){
              const adjustments=elements(child(geometry,'avLst'));let value=16667;
              if(adjustments.length){
                const guide=adjustments[0],match=/^val\s+(-?\d+)$/.exec(attr(guide,'fmla',''));
                if(adjustments.length!==1||guide.namespaceURI!==A||guide.localName!=='gd'||attr(guide,'name')!=='adj'||!match||!Number.isSafeInteger(Number(match[1])))issue('둥근 사각형의 이 모서리 조정식은 지원하지 않습니다.',id);
                else value=Math.max(0,Math.min(50000,Number(match[1])));
              }
              radius=Math.min(box.w,box.h)*value/100000;
            }
            Object.assign(node.style,{svgGeometry:true,shape:shape==='ellipse'?'ellipse':'rect',fill:inheritedFill??color(child(pr,'solidFill')),stroke:inheritedStroke??color(child(line,'solidFill')),strokeWidth:inheritedStroke!==null?inheritedStrokeWidth:child(line,'noFill')?0:line?.hasAttribute('w')?px(num(line,'w')):referencedWidth,radius});
            if(nativeLineEffects){node.style.lineEffects=nativeLineEffects;warnObject(id,'PPTX_PREVIEW_LAYOUT_APPROXIMATED','광채와 내부 그림자 미리보기는 근사하지만 PPT에서는 편집 가능한 선과 효과를 유지합니다.');}
            const basicShape=object.localName==='sp'&&['rect','roundRect','ellipse'].includes(shape),basicLine=isLine&&['line','straightConnector1','bentConnector3'].includes(shape);
            if((basicShape||basicLine)&&node.style.strokeWidth===0&&visibleResolvedStroke(node.style.stroke)){
              if(simpleHairlineLine(line)&&!child(line,'noFill')){node.style.strokeWidth=1;hairlineApprox=true;}
              else issue('가는 도형 외곽선의 복잡한 설정은 아직 보존하지 못합니다.',id);
            }
            if(shadow)node.style.shadow=shadow;
            const dashes=elements(line).filter(n=>n.localName==='prstDash'),customDash=elements(line).some(n=>n.localName==='custDash');
            if(dashes.some(n=>attr(n,'val')!=='solid')||dashes.length>1||customDash){
              const onlyAttrs=(element,names)=>[...(element?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
              const dash=dashes[0],lineParts=elements(line),safe=isLine&&['line','straightConnector1'].includes(shape)&&!customDash&&dashes.length===1&&
                dash.namespaceURI===A&&attr(dash,'val')==='dash'&&onlyAttrs(dash,['val'])&&!elements(dash).length&&
                line.namespaceURI===A&&onlyAttrs(line,['w','cap','cmpd','algn'])&&attr(line,'cap','flat')==='flat'&&attr(line,'cmpd','sng')==='sng'&&attr(line,'algn','ctr')==='ctr'&&
                line.hasAttribute('w')&&Number(attr(line,'w'))>0&&node.style.strokeWidth>0&&
                lineParts.every(n=>n.namespaceURI===A&&(simpleSolidLinePaint(n)||n.localName==='prstDash'||n.localName==='round'&&onlyAttrs(n,[])&&!elements(n).length||['headEnd','tailEnd'].includes(n.localName)&&attr(n,'type')==='none'&&onlyAttrs(n,['type','w','len'])&&['sm','med','lg'].includes(attr(n,'w','med'))&&['sm','med','lg'].includes(attr(n,'len','med'))&&!elements(n).length))&&
                lineParts.filter(n=>n.localName==='solidFill').length===1&&lineParts.filter(n=>n.localName==='round').length<=1&&lineParts.filter(n=>n.localName==='headEnd').length<=1&&lineParts.filter(n=>n.localName==='tailEnd').length<=1;
              if(safe){node.style.dash=true;warnObject(id,'PPTX_PREVIEW_LAYOUT_APPROXIMATED','점선의 미리보기 간격은 원본과 다를 수 있지만 PPT에서는 원본 점선 형식을 유지합니다.');}
              else issue('이 점선의 간격이나 선 설정은 아직 보존하지 못합니다.',id);
            }
            const arrowEnds=elements(line).filter(n=>['headEnd','tailEnd'].includes(n.localName)&&attr(n,'type')!=='none');
            if(arrowEnds.length){
              const onlyAttrs=(element,names)=>[...(element?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
              const parts=elements(line),nativeArrow=isLine&&['line','straightConnector1'].includes(shape)&&line?.namespaceURI===A&&onlyAttrs(line,['w','cap','cmpd','algn'])&&attr(line,'cap','flat')==='flat'&&attr(line,'cmpd','sng')==='sng'&&attr(line,'algn','ctr')==='ctr'&&Number.isFinite(node.style.strokeWidth)&&node.style.strokeWidth>0&&
                parts.every(n=>n.namespaceURI===A&&(simpleSolidLinePaint(n)||n.localName==='prstDash'&&attr(n,'val')==='solid'&&onlyAttrs(n,['val'])&&!elements(n).length||n.localName==='round'&&onlyAttrs(n,[])&&!elements(n).length||['headEnd','tailEnd'].includes(n.localName)&&['arrow','none'].includes(attr(n,'type'))&&attr(n,'w','med')==='med'&&attr(n,'len','med')==='med'&&onlyAttrs(n,['type','w','len'])&&!elements(n).length))&&
                parts.filter(n=>n.localName==='headEnd').length<=1&&parts.filter(n=>n.localName==='tailEnd').length<=1&&parts.filter(n=>n.localName==='solidFill').length===1&&parts.filter(n=>n.localName==='prstDash').length<=1&&parts.filter(n=>n.localName==='round').length<=1;
              const arrowApprox=allowPartial&&isLine&&arrowEnds.every(n=>n.namespaceURI===A&&attr(n,'type')==='triangle'&&['sm','med','lg'].includes(attr(n,'w','med'))&&['sm','med','lg'].includes(attr(n,'len','med')));
              const nativeTriangle=readNativeTriangleEnds(line,{shape,strokeWidth:node.style.strokeWidth});
              if(nativeArrow){for(const end of arrowEnds)node.style[end.localName==='headEnd'?'beginArrowType':'endArrowType']='arrow';warnObject(id,'PPTX_PREVIEW_LAYOUT_APPROXIMATED','화살표 끝의 미리보기는 원본과 다를 수 있지만 PPT에서는 편집 가능한 화살표를 유지합니다.');}
              else if(nativeTriangle){
                node.style.triangleEnds=nativeTriangle;
                if(nativeTriangle.begin)node.style.beginArrowType='triangle';
                if(nativeTriangle.end)node.style.endArrowType='triangle';
                if(node.style.strokeWidth<1)node.style.renderStrokeWidth=1;
                warnObject(id,'PPTX_PREVIEW_LAYOUT_APPROXIMATED','화살표 끝의 HTML 미리보기는 원본과 다를 수 있지만 PowerPoint에서는 편집 가능한 선과 원본 끝 크기를 보존합니다.');
              }
              else if(arrowApprox&&['line','straightConnector1'].includes(shape))lineArrowSpecs=arrowEnds.map(end=>({end:end.localName==='headEnd'?'head':'tail',width:attr(end,'w','med'),length:attr(end,'len','med')}));
              else if(arrowApprox)warnObject(id,'PPTX_ARROWHEAD_OMITTED','삼각형 화살표 끝은 표시하지 않았습니다.');
              else issue('화살표 선은 아직 지원하지 않습니다.',id);
            }
            if(shape==='line'||object.localName==='cxnSp'){
              node.kind='line';const flipH=transformFlag(xfrm,'flipH'),flipV=transformFlag(xfrm,'flipV');
              node.style.endpoints=rotatedLineEndpoints??{start:{x:box.x+(flipH?box.w:0),y:box.y+(flipV?box.h:0)},end:{x:box.x+(flipH?0:box.w),y:box.y+(flipV?0:box.h)}};
              if(shape==='bentConnector3'){
                const guides=elements(child(geometry,'avLst'));
                const guide=guides[0],match=guide&&/^val\s+(-?\d+)$/.exec(attr(guide,'fmla',''));
                if(guides.length>1||guide&&(guide.namespaceURI!==A||guide.localName!=='gd'||attr(guide,'name')!=='adj1'||!match||!Number.isSafeInteger(Number(match[1]))))issue('이 연결선의 조정식은 아직 지원하지 않습니다.',id);
                else{
                  const ratio=guide?Math.max(0,Math.min(100000,Number(match[1])))/100000:.5;
                  const {start,end}=node.style.endpoints,midX=start.x+(end.x-start.x)*ratio;
                  node.style.connectorPoints=[start,{x:midX,y:start.y},{x:midX,y:end.y},end];
                }
              }else if(shape!=='line'&&shape!=='straightConnector1')issue('이 연결선 모양은 아직 지원하지 않습니다.',id);
            }else if(tx&&all(tx,'t').length){
              node.kind='text';const text=readText(tx,id);node.content=text.content;Object.assign(node.style,text.style);
              if(snipped){
                const svg=node.style.strokeWidth===0?snippedTextSvg(box,snipped,node.style.fill):null;
                if(!svg)issue('이 잘린 모서리 텍스트 도형의 채움 또는 선은 아직 지원하지 않습니다.',id);
                else{
                  const asset=resolveAsset('snip.svg',[{path:'snip.svg',mime:'image/svg+xml',bytes:Buffer.from(svg)}]);
                  addAsset(model,asset);
                  const backgroundId=uniqueId(`${id}::background`);
                  slide.nodes.push({...node,id:backgroundId,kind:'image',zOrder:slide.nodes.length,content:{assetId:asset.id,snippedTextBackground:true},style:{opacity:1},sourceRef:{slideId:slide.id,elementId:backgroundId}});
                  node.zOrder=slide.nodes.length;Object.assign(node.style,{fill:'transparent',stroke:'transparent',strokeWidth:0,radius:0});
                  // PowerPoint's preset text rectangle excludes half of the
                  // snipped corner on each affected side.
                  node.style.padding[snipped.flipH?'left':'right']+=snipped.cutX/2;
                  node.style.padding[snipped.flipV?'bottom':'top']+=snipped.cutY/2;
                  warnObject(id,'PPTX_SHAPE_IMAGE_APPROXIMATED','잘린 모서리 배경은 SVG 그림으로 보존하고 글자는 별도로 편집할 수 있습니다.');
                }
              }else if(shape&&!['rect','roundRect'].includes(shape))issue('이 텍스트 도형의 모양은 아직 지원하지 않습니다.',id);
              else if(object.localName==='sp'){const cNvSpPr=child(child(object,'nvSpPr'),'cNvSpPr');node.pptxOrigin={version:1,documentId:model.sourceDigest,slideId:slide.id,objectId:id,parentId,role:'text-shape',textBox:['1','true'].includes(attr(cNvSpPr,'txBox','0'))};}
            }else if(['leftBrace','leftBracket'].includes(shape)){
              // Support only the unadjusted open Office presets with opaque,
              // solid outlines. Preserve the preset itself for PPT editing;
              // never treat a filled/custom or effect-bearing variant as this.
              const onlyAttrs=(element,names)=>[...(element?.attributes??[])].every(a=>a.namespaceURI==='http://www.w3.org/2000/xmlns/'||!a.namespaceURI&&names.includes(a.name));
              const guides=child(geometry,'avLst'),lineParts=elements(line),lineSafe=!line||line.namespaceURI===A&&onlyAttrs(line,['w','cap','cmpd','algn'])&&attr(line,'cap','flat')==='flat'&&attr(line,'cmpd','sng')==='sng'&&attr(line,'algn','ctr')==='ctr'&&lineParts.filter(n=>n.localName==='solidFill').length<=1&&lineParts.filter(n=>n.localName==='prstDash').length<=1&&lineParts.every(n=>n.namespaceURI===A&&(simpleSolidLinePaint(n)||n.localName==='prstDash'&&attr(n,'val')==='solid'&&onlyAttrs(n,['val'])&&!elements(n).length));
              const safe=geometry.namespaceURI===A&&onlyAttrs(geometry,['prst'])&&guides?.namespaceURI===A&&onlyAttrs(guides,[])&&!elements(guides).length&&elements(geometry).length===1&&lineSafe&&!visibleResolvedStroke(node.style.fill)&&/^#[a-f\d]{6}$/i.test(node.style.stroke??'')&&node.style.strokeWidth>0&&Math.abs(map.sx-1)<1e-9&&Math.abs(map.sy-1)<1e-9;
              const vector=safe?{shape,width:box.w,height:box.h,angle:0,fill:'none',stroke:node.style.stroke,strokeWidth:node.style.strokeWidth,adj1:8333,adj2:50000}:null;
              if(!validPresetVector(vector))issue('괄호의 조정값·채움 또는 선은 아직 보존하지 못합니다.',id);
              else{
                const artwork=presetVectorMarkup(vector),asset=resolveAsset('brace.svg',[{path:'brace.svg',mime:'image/svg+xml',bytes:Buffer.from(artwork.svg)}]);
                addAsset(model,asset);node.kind='image';node.content={assetId:asset.id,editableVector:vector};
                node.boxCssPx={x:box.x-(artwork.width-box.w)/2,y:box.y-(artwork.height-box.h)/2,w:artwork.width,h:artwork.height};
              }
            }else if(!['rect','roundRect','ellipse'].includes(shape))issue('지원 도형은 사각형·둥근 사각형·타원입니다.',id);
          }
          if(hairlineApprox&&!diagnostics.some(d=>d.slideId===slide.id&&d.nodeId===id&&d.severity==='error'))warnObject(id,'PPTX_HAIRLINE_APPROXIMATED','가는 선을 1px로 근사해 두께가 원본과 다를 수 있습니다.');
          slide.nodes.push(node);
          if(pictureBorder&&!diagnostics.some(d=>d.slideId===slide.id&&d.nodeId===id&&d.severity==='error'&&d.recoverable===true)){
            const borderId=uniqueId(`${id}::outline`);
            slide.nodes.push({id:borderId,kind:'shape',boxCssPx:{...box},zOrder:slide.nodes.length,content:{},style:{opacity:1,svgGeometry:true,fill:'transparent',radius:0,...pictureBorder},sourceRef:{slideId:slide.id,elementId:borderId},parentId});
          }
          if(lineArrowSpecs.length&&!diagnostics.some(d=>d.slideId===slide.id&&d.nodeId===id&&d.severity==='error'&&d.recoverable===true)){
            const {start,end}=node.style.endpoints??{},stroke=node.style.stroke,strokeWidth=node.style.strokeWidth;
            let made=false;
            for(const spec of lineArrowSpecs){
              const tip=spec.end==='head'?start:end,base=spec.end==='head'?end:start,dx=tip?.x-base?.x,dy=tip?.y-base?.y,distance=Math.hypot(dx,dy);
              if(!Number.isFinite(distance)||distance<=0||!Number.isFinite(strokeWidth)||strokeWidth<=0||!/^#[a-f\d]{6}$/i.test(stroke??'')){
                warnObject(id,'PPTX_ARROWHEAD_OMITTED','이 화살표 끝은 표시하지 않았습니다.');continue;
              }
              const unit=Math.max(1,strokeWidth),length=({sm:5,med:7,lg:10})[spec.length]*unit,width=({sm:4,med:6,lg:8})[spec.width]*unit,angle=Math.atan2(dy,dx)*180/Math.PI;
              const vector={shape:'triangle',width:length,height:width,angle,fill:stroke,stroke:'none',strokeWidth:0,adj1:0,adj2:0};
              if(!validPresetVector(vector)){warnObject(id,'PPTX_ARROWHEAD_OMITTED','이 화살표 끝은 표시하지 않았습니다.');continue;}
              const artwork=presetVectorMarkup(vector),center={x:tip.x-dx/distance*length/2,y:tip.y-dy/distance*length/2},asset=resolveAsset('arrow.svg',[{path:'arrow.svg',mime:'image/svg+xml',bytes:Buffer.from(artwork.svg)}]);
              addAsset(model,asset);
              const arrowId=uniqueId(`${id}::arrow-${spec.end}`);
              slide.nodes.push({id:arrowId,kind:'image',boxCssPx:{x:center.x-artwork.width/2,y:center.y-artwork.height/2,w:artwork.width,h:artwork.height},zOrder:slide.nodes.length,content:{assetId:asset.id,editableVector:vector},style:{opacity:1},sourceRef:{slideId:slide.id,elementId:arrowId},parentId});made=true;
            }
            if(made){
              if(strokeWidth<1)node.style.renderStrokeWidth=1;
              warnObject(id,'PPTX_SHAPE_IMAGE_APPROXIMATED','화살표 끝을 SVG로 근사했습니다. 다시 만든 PPT에서는 선과 그림으로 분리됩니다.');
            }
          }
        }
      };
  return visit;
}
