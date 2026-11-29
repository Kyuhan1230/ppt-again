import {sha256} from './assets.mjs';
import {equationPreviewFromNode,fingerprintEquationPreview,validateNativeEquation,scaleNativeEquation} from './native-equations.mjs';
import {gradientEllipseSvg,bindGradientEllipsePreview,validateGradientEllipsePreview} from './native-gradient-ellipse.mjs';

// The original preview must be checked before changing any geometry. Otherwise
// normalization could bless a user-modified preview as the original object.
export function prepareNativeResize(node,assets,scale,physical){
  const preserved=node.content?.preservedNative;
  if(!preserved||!['equation','gradientEllipse'].includes(preserved.kind)||scale===1&&(preserved.kind!=='equation'||physical===1))return null;
  const asset=assets.find(item=>item.id===node.content.assetId);
  if(preserved.kind==='gradientEllipse')return {kind:preserved.kind,asset,...validateGradientEllipsePreview(preserved.payload,node,asset)};
  const payload=preserved.payload,preview=equationPreviewFromNode(node,asset),size=payload?.previewSize;
  validateNativeEquation(payload);
  if(!payload.previewBox||!size||Math.abs(preview.width-size.width)>.05||Math.abs(preview.height-size.height)>.05||
    payload.previewHash!==fingerprintEquationPreview({...preview,width:size.width,height:size.height})){
    throw Object.assign(new Error('수식 미리보기가 변경되어 원본 수식 복원을 중단했습니다.'),{code:'PRESERVED_PREVIEW_CHANGED'});
  }
  return {kind:preserved.kind,asset};
}

export function finishNativeResize(node,assets,prepared,scale,physical){
  if(!prepared)return;
  if(prepared.kind==='equation'){
    const preview=equationPreviewFromNode(node,prepared.asset),original=node.content.preservedNative.payload;
    const payload=physical===1?original:scaleNativeEquation(original,physical);
    node.content.preservedNative.payload={...payload,previewHash:fingerprintEquationPreview(preview),previewSize:{width:preview.width,height:preview.height}};
    return;
  }
  const original=prepared.descriptor;
  const descriptor={...original,width:original.width*scale,height:original.height*scale,strokeWidth:original.strokeWidth*scale};
  const bytes=new Uint8Array(Buffer.from(gradientEllipseSvg(descriptor))),digest=sha256(bytes),id=`asset-${digest}`;
  let asset=assets.find(item=>item.id===id);
  if(asset&&asset.sha256!==digest)throw new Error('도형 미리보기 자산 식별자가 중복됩니다.');
  if(!asset){asset={...prepared.asset,id,sha256:digest,bytes};assets.push(asset);}
  node.content.assetId=id;
  node.content.preservedNative.payload=bindGradientEllipsePreview(descriptor,node,asset);
}
