import {parseHtml as parse} from './html-parser.mjs';
import {createHash} from 'node:crypto';
import {readPreservedNativeDeclarations} from './preserved-native-input.mjs';
import {inspectExactChartValues,prepareExactChartEdits,finalizeExactChartEdits} from './chart-exact-edit.mjs';
import {validatePngStructure} from './png-duotone.mjs';

const maxHtmlBytes=16*1024*1024;
const fail=(message,code='INPUT_INVALID')=>{throw Object.assign(new Error(message),{code});};
const check=(condition,message,code)=>{if(!condition)fail(message,code);};
const attr=(node,name)=>node.attrs?.find(item=>item.name===name)?.value;
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const escape=value=>String(value).replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;').replaceAll('>','&gt;');
function nodes(root){const list=[],stack=[root];while(stack.length){const item=stack.pop();list.push(item);for(const child of item.childNodes??[])stack.push(child);}return list;}

function locate(html,{slideId,nodeId}={}){
 check(typeof html==='string'&&Buffer.byteLength(html)<=maxHtmlBytes,'입력 HTML이 16MiB 한도를 초과했거나 잘못되었습니다.','INPUT_LIMIT');
 check(typeof slideId==='string'&&slideId.length>0&&slideId.length<=512&&typeof nodeId==='string'&&nodeId.length>0&&nodeId.length<=512,'차트 위치가 잘못되었습니다.');
 const errors=[],tree=parse(html,{sourceCodeLocationInfo:true,onParseError:error=>errors.push(error)}),declarations=readPreservedNativeDeclarations(tree);
 check(!declarations.diagnostics.length,'보존된 차트 정보가 잘못되었거나 중복됩니다.');
 const markers=declarations.objects.filter(item=>item.slideId===slideId&&item.nodeId===nodeId&&item.kind==='chart');
 check(markers.length===1,'선택한 차트를 하나로 확인할 수 없습니다.');
 const images=nodes(tree).filter(node=>node.tagName==='img'&&attr(node,'data-source-id')===nodeId&&attr(node,'data-pptx-preserved')!==undefined).filter(node=>{
  const slideRoots=[];for(let parent=node.parentNode;parent;parent=parent.parentNode)if(attr(parent,'data-slide')!==undefined)slideRoots.push(parent);
  return slideRoots.length===1&&attr(slideRoots[0],'data-slide-id')===slideId;
 });
 check(images.length===1,'차트 미리보기가 없거나 중복됩니다.');
 const image=images[0],location=image.sourceCodeLocation,start=location?.startTag?.startOffset,end=location?.startTag?.endOffset;
 check(Number.isSafeInteger(start)&&Number.isSafeInteger(end)&&!errors.some(error=>error.code==='duplicate-attribute'&&error.startOffset>=start&&error.startOffset<=end),'차트 그림 속성이 중복되거나 위치가 잘못되었습니다.');
 const source=location.attrs?.src,preserved=location.attrs?.['data-pptx-preserved'];check(source&&preserved,'차트 그림 속성 위치를 확인할 수 없습니다.');
 const value=attr(image,'src')??'',match=/^data:image\/png;base64,((?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?)$/.exec(value);
 check(!!match,'차트 미리보기 형식이 잘못되었습니다.');const preview=Buffer.from(match[1],'base64');
 check(preview.length>0&&preview.toString('base64')===match[1],'차트 미리보기 인코딩이 잘못되었습니다.');validatePngStructure(preview);
 check(hash(preview)===markers[0].payload.previewSha256,'차트 미리보기가 변경되어 원문 편집을 적용할 수 없습니다.','PRESERVED_PREVIEW_CHANGED');
 const linkedChartCopies=declarations.objects.filter(item=>item!==markers[0]&&item.kind==='chart'&&typeof item.payload?.workbook==='string'&&item.payload.workbook===markers[0].payload.workbook).length;
 return {payload:markers[0].payload,preview,source,preserved,linkedChartCopies};
}

export function inspectExactChartHtml(html,location){
 const target=locate(html,location);return {...inspectExactChartValues(target.payload),linkedChartCopies:target.linkedChartCopies};
}

// Patch only the two chart-image attributes, leaving every unrelated byte in
// the user's HTML intact. The caller supplies a trusted renderer that returns
// a fresh PNG of the edited chart; it must not use the old preview as proof.
export async function editExactChartHtml(html,{slideId,nodeId,expectedFingerprint,edits}={}, {renderPreview}={}){
 const target=locate(html,{slideId,nodeId});
 check(!Array.isArray(edits)||!edits.length||target.linkedChartCopies===0,'같은 통합 문서 데이터가 다른 차트에도 있어 한 차트만 안전하게 편집할 수 없습니다.','CHART_SHARED_DATA_UNSUPPORTED');
 const draft=prepareExactChartEdits(target.payload,{expectedFingerprint,edits});
 const finished=await finalizeExactChartEdits(draft,{renderPreview:typeof renderPreview==='function'?candidate=>renderPreview({payload:candidate,previousPreviewBytes:new Uint8Array(target.preview),slideId,nodeId}):undefined});
 if(!draft.requiresPreviewRefresh)return {html,changedCells:0,changedPoints:0,previewBytes:null,htmlBytes:Buffer.byteLength(html)};
 const replacements=[
  {start:target.source.startOffset,end:target.source.endOffset,value:`src="data:image/png;base64,${Buffer.from(finished.previewBytes).toString('base64')}"`},
  {start:target.preserved.startOffset,end:target.preserved.endOffset,value:`data-pptx-preserved="${escape(JSON.stringify({kind:'chart',payload:finished.payload}))}"`}
 ].sort((a,b)=>b.start-a.start);
 check(replacements[1].end<=replacements[0].start,'차트 HTML 속성 위치가 겹칩니다.');
 let result=html;for(const item of replacements)result=result.slice(0,item.start)+item.value+result.slice(item.end);
 const htmlBytes=Buffer.byteLength(result);check(htmlBytes<=maxHtmlBytes,'수정한 HTML이 재입력 한도 16MiB를 초과합니다.','INPUT_LIMIT');
 return {html:result,changedCells:draft.changedCells,changedPoints:draft.changedPoints,previewBytes:finished.previewBytes,htmlBytes};
}
