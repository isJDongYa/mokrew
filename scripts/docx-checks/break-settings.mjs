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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const path='word/document.xml',name='breaks.docx';
const main={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
const id='word:para:D2050001';
const text='中A文7字 Laboratory Air\u00a0Sea';
function session(wrap){
  const files=unzipSync(createBlankDocx());
  let xml=strFromU8(files[path]);
  if(!xml.includes('xmlns:w14='))xml=xml.replace('<w:document ','<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ');
  const body='<w:p w14:paraId="D2050001"><w:pPr><w:keepNext/>'+wrap+
    '<w:spacing w:before="120"/></w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
  files[path]=strToU8(xml.replace('<w:body>','<w:body>'+body));
  return open(name,Buffer.from(zipSync(files)));
}
const get=s=>s.read({scope:'paragraph',id}).word;
const edit=(s,paragraphFormat)=>s.apply({kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat});
const xml=s=>strFromU8(unzipSync(s.save())[path]);
for(const [w,allow] of [['',undefined],['<w:wordWrap/>',false],['<w:wordWrap w:val="true"/>',false],
  ['<w:wordWrap w:val="off"/>',true],['<w:wordWrap w:val="0"/>',true]]){
  test('wordWrap inverses the whole-word switch on read and write '+(w||'absent'),()=>{
    const s=session(w);
    const before=get(s).paragraphFormat;
    assert.equal(before.wordWrap,allow);
    const props={wordWrap:!allow,suppressAutoHyphens:true,autoSpaceEastAsianLatin:true,autoSpaceEastAsianNumber:false,
      overflowPunctuation:false,topLinePunctuation:true,kinsoku:true};
    edit(s,props);
    const read=get(s);
    assert.equal(read.text,text);assert.deepEqual(read.paragraphFormat,{...before,...props});
    assert.match(xml(s),allow?/<w:wordWrap\s*\/>/u:/<w:wordWrap w:val="0"\s*\/>/u);
    const valid=validateOoxmlSchema(new Map(Object.entries(unzipSync(s.save()))),[main],'transitional');
    assert.equal(valid.checkedParts,1);assert.deepEqual(valid.issues,[]);
    assert.ok(s.undo());assert.deepEqual(get(s).paragraphFormat,before);
    assert.ok(s.redo());assert.deepEqual(get(s).paragraphFormat,read.paragraphFormat);
    const cold=open(name,s.save());assert.deepEqual(get(cold).paragraphFormat,read.paragraphFormat);
    edit(cold,{wordWrap:null,suppressAutoHyphens:null});
    assert.equal(get(cold).paragraphFormat.wordWrap,undefined);assert.doesNotMatch(xml(cold),/<w:(wordWrap|suppressAutoHyphens)/u);
    assert.equal(get(cold).text,text);cold.close();s.close();
  });
}
