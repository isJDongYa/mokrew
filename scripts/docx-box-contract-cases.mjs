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
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const boxText='Alpha\nBravo\nGamma';
export const margins={left:15,right:6,top:5,bottom:3};
export const insertBox={kind:'word.insertTextBox',name:'Flow check',width:174,height:105,insets:margins,text:boxText};
export const makeNumbered=input=>{
  const s=open('numbered.docx',input);
  let parts;
  try {
    assert.ok(s.apply({...insertBox,afterParagraphId:s.ast().word.blocks[0].id}).changed);
    parts=unzipSync(s.serialize());
  } finally {s.close()}
  const path='word/document.xml',source=strFromU8(parts[path]);
  assert.ok(parts['word/numbering.xml']);
  const result=source.replace(/<w:txbxContent>.*?<\/w:txbxContent>/su,content=>content.replace(
    /<w:p\b[^>]*>/gu,p=>p+'<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>'));
  assert.notEqual(result,source);
  parts[path]=strToU8(result);
  return zipSync(parts);
};
