import {HTML_INPUT_MAX_BYTES} from './input-limits.mjs';

const attribute=(node,name)=>node.attrs?.find(item=>item.name===name)?.value;
const plainRecord=value=>value!==null&&typeof value==='object'&&!Array.isArray(value);

// This only checks the HTML carrier and its association with an image. The
// native contents are untrusted and must be validated by their format reader.
export function readPreservedNativeDeclarations(tree){
  const nodes=[],stack=[tree];
  while(stack.length){const node=stack.pop();if(!node)continue;nodes.push(node);stack.push(...(node.childNodes??[]));}
  const marked=nodes.filter(node=>attribute(node,'data-pptx-preserved')!==undefined),objects=[],diagnostics=[],seen=new Set();
  const fail=node=>diagnostics.push({code:'INPUT_INVALID',severity:'error',slideId:null,nodeId:null,sourceRef:{path:`${node.tagName??'object'}@${node.sourceCodeLocation?.startOffset??0}`},message:'보존된 차트 또는 수식 정보가 잘못되었거나 대상 그림이 중복되었습니다.'});
  if(marked.length>1024){fail(marked[0]);return {objects:[],diagnostics};}
  for(const node of marked){
    const encoded=attribute(node,'data-pptx-preserved'),nodeId=attribute(node,'data-source-id'),roots=[];
    for(let parent=node.parentNode;parent;parent=parent.parentNode)if(attribute(parent,'data-slide')!==undefined)roots.push(parent);
    const slideId=roots.length===1?attribute(roots[0],'data-slide-id'):null,key=JSON.stringify([slideId,nodeId]);
    let marker;
    // HTML 전체가 동일한 상한으로 제한된다. 형식별 실제 데이터 크기와
    // 안전성은 이후 차트·수식 판독기에서 별도로 검증한다.
    try{if(encoded.length>HTML_INPUT_MAX_BYTES)throw new Error();marker=JSON.parse(encoded);}catch{fail(node);continue;}
    if(node.tagName!=='img'||typeof nodeId!=='string'||!nodeId.trim()||nodeId.length>512||typeof slideId!=='string'||!slideId.trim()||slideId.length>512||seen.has(key)||!plainRecord(marker)||!['chart','equation','gradientEllipse'].includes(marker.kind)||!plainRecord(marker.payload)||marker.payload.version!==1||Object.keys(marker).some(key=>!['kind','payload'].includes(key))){fail(node);continue;}
    seen.add(key);objects.push({slideId,nodeId,kind:marker.kind,payload:marker.payload});
  }
  // Never let a malformed duplicate select one of several conflicting values.
  return {objects:diagnostics.length?[]:objects,diagnostics};
}
