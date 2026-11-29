import {parseFragment} from 'parse5';
import {validLineEffects,lineEffectsFilter} from './line-effects.mjs';

const attr=(node,name)=>node?.attrs?.find(a=>a.name===name)?.value;
const elements=node=>(node?.childNodes??[]).filter(n=>n.tagName);
const encode=node=>JSON.stringify([node.tagName,(node.attrs??[]).map(a=>[a.namespace??'',a.name,a.value]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b),'en')),elements(node).map(encode)]);

// The filter is reproducible from bounded effect values. Do not trust either
// a user-supplied hash or the existence of a generated-document marker.
export function readLineEffectsDeclarations(tree){
 const all=[],stack=[tree];while(stack.length){const n=stack.pop();if(!n)continue;all.push(n);stack.push(...(n.childNodes??[]));}
 const marked=all.filter(n=>attr(n,'data-pptx-line-effects')!==undefined),objects=[],diagnostics=[],seen=new Set();
 const fail=node=>diagnostics.push({code:'PRESERVED_PREVIEW_CHANGED',severity:'error',slideId:null,nodeId:null,sourceRef:{path:`${node.tagName??'line'}@${node.sourceCodeLocation?.startOffset??0}`},message:'선 효과의 미리보기가 변경되어 원본 효과를 복원할 수 없습니다.'});
 if(marked.length>1024){fail(marked[0]);return {objects:[],diagnostics};}
 for(const line of marked){
  const reference=attr(line,'filter');if(reference===undefined||reference==='none')continue;
  try{
   const raw=attr(line,'data-pptx-line-effects');if(raw.length>10000)throw Error();const data=JSON.parse(raw);
   if(!data||Object.keys(data).sort().join(',')!=='effects,geometry,id'||!validLineEffects(data.effects)||!/^effect-[a-f\d]{20}$/.test(data.id)||reference!==`url(#${data.id})`)throw Error();
   const g=data.geometry,keys=['x1','y1','x2','y2','strokeWidth'];
   if(!g||Object.keys(g).sort().join(',')!==[...keys].sort().join(',')||!keys.every(k=>Number.isFinite(g[k])&&Math.abs(g[k])<=100000)||g.strokeWidth<=0||!keys.slice(0,4).every(k=>Number(attr(line,k))===g[k]))throw Error();
   const svg=line.parentNode,host=svg?.parentNode,roots=[];for(let p=host;p;p=p.parentNode)if(attr(p,'data-slide')!==undefined)roots.push(p);
   const slideId=roots.length===1?attr(roots[0],'data-slide-id'):null,nodeId=attr(host,'data-source-id'),key=JSON.stringify([slideId,nodeId]);
   const defs=elements(svg).filter(n=>n.tagName==='defs'),filters=defs.flatMap(elements).filter(n=>n.tagName==='filter'&&attr(n,'id')===data.id);
   if(line.tagName!=='line'||svg?.tagName!=='svg'||attr(host,'data-kind')!=='line'||!slideId||!nodeId||seen.has(key)||filters.length!==1||all.filter(n=>attr(n,'id')===data.id).length!==1)throw Error();
   const expected=elements(elements(parseFragment(`<svg>${lineEffectsFilter(data.effects,data.id,g)}</svg>`))[0])[0];
   if(!expected||encode(filters[0])!==encode(expected))throw Error();
   seen.add(key);objects.push({slideId,nodeId,effects:data.effects,geometry:g,id:data.id});
  }catch{fail(line);}
 }
 return {objects:diagnostics.length?[]:objects,diagnostics};
}
