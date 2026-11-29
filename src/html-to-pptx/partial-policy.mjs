// Only a known, slide-local rendering limitation can be excluded. Structural,
// safety, data-integrity and resource-limit failures always block the job.
const slideLimitations=new Set([
  'UNSUPPORTED_OBJECT','SCRIPT_REQUIRED','SVG_TEXT_NOT_EDITABLE',
  'SLIDE_ROOT_REQUIRED','FONT_UNAVAILABLE','FONT_STYLE_UNSUPPORTED',
  'FONT_STYLE_MISMATCH','FONT_GLYPH_MISSING','RENDER_INCOMPLETE'
]);

export const isPartialSlideError=(item,slideIds)=>item.severity==='error'&&slideLimitations.has(item.code)&&Boolean(item.slideId)&&slideIds.has(item.slideId);
