/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { installed } from './document-check.mjs';
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';
import assert from 'node:assert/strict';
const { processMarkupCompatibility } = await installed('document/dist/opc/ooxml/mce.js');
const { OOXML_NAMESPACE: ns,SUPPORTED_DOCX_NAMESPACES,parseOoxmlXml } = await installed('document/dist/opc/ooxml/index.js');
export const name='docx-04-multilingual-formatting.docx',main='word/document.xml';
export const source='word:para:21AD0011',destination='word:para:21AD0012';
export const font='Apple Color Emoji',glyph='🌊',replacement='🌎';
export function fixture(bytes,choice=true){
  const parts=unzipSync(bytes);
  const sym='<ext:symEx ext:font="'+font+'" ext:char="0001F30A"/>';
  const tag=choice?'<mc:AlternateContent><mc:Choice Requires="ext">'+sym+'</mc:Choice>'+
    '<mc:Fallback><w:t>Wave</w:t></mc:Fallback></mc:AlternateContent>':sym;
  const first='<w:p w14:paraId="21AD0011"><w:r xmlns:ext="'+ns.word2015Symex+'" mc:Ignorable="ext"><w:t>A</w:t>'+tag+'<w:t>B</w:t></w:r></w:p>';
  const second='<w:p w14:paraId="21AD0012"><w:r><w:t>Next</w:t></w:r></w:p>';
  const xml=strFromU8(parts[main]);
  const changed=xml.replace(/<w:body>[\s\S]*?<w:sectPr\b/u,'<w:body>'+first+second+'<w:sectPr');
  assert.notEqual(changed,xml);
  parts[main]=strToU8(changed);return zipSync(parts);
}
export function legacy(bytes){
  const supported=new Set(SUPPORTED_DOCX_NAMESPACES);supported.delete(ns.word2015Symex);
  const input=parseOoxmlXml(strFromU8(unzipSync(bytes)[main]),main);
  const root=processMarkupCompatibility(input,supported);
  const text=node=>node.kind==='text'?node.value:(node.children??[]).map(text).join('');
  const output=[];
  const visit=parent=>{
    for(const node of parent.children??[])if(node.kind==='element'){
      if(node.name.localName==='p')output.push(text(node));else visit(node);
    }
  };
  visit(root);return output;
}
export function summary(paragraph){
  return {text:paragraph.text,atoms:paragraph.runs.flatMap(run=>run.symbol?[run.symbol]:[])};
}
export function validate(row,character=glyph){
  assert.deepEqual(row,{text:'A'+character+'B',atoms:[{fontFamily:font,character,codePoint:character.codePointAt(0),extended:true}]});
}
