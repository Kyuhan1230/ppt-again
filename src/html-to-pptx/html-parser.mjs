import {parse,defaultTreeAdapter} from 'parse5';

// parse5 accumulates attribute values one character at a time. For large
// ASCII data URLs, compact the finished value as each element is created so
// many long images cannot retain a separate tree of string fragments. The
// HTML grammar, source locations and the exact attribute values are unchanged.
const treeAdapter={
  ...defaultTreeAdapter,
  createElement(tagName,namespaceURI,attrs){
    for(const attr of attrs){
      const imageSource=tagName==='img'&&attr.name==='src'||tagName==='image'&&attr.name==='href';
      if(imageSource&&attr.value.length>65536&&/^data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/=]+$/i.test(attr.value))attr.value=Buffer.from(attr.value,'ascii').toString('ascii');
      // Preserved native data is usually ASCII JSON but is untrusted HTML.
      // UTF-16LE retains every code unit, including unpaired surrogates.
      if(tagName==='img'&&attr.name==='data-pptx-preserved'&&attr.value.length>65536){
        const encoding=/^[\x00-\x7f]*$/.test(attr.value)?'ascii':'utf16le';
        attr.value=Buffer.from(attr.value,encoding).toString(encoding);
      }
    }
    return defaultTreeAdapter.createElement(tagName,namespaceURI,attrs);
  }
};

export function parseHtml(html,options={}){
  return parse(html,{...options,treeAdapter});
}
