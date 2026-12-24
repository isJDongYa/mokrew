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

const path='word/document.xml',file='initial.docx';
const main={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
const paragraphId='word:para:D2001521';
const edit=(s,variant,values={})=>s.apply({kind:'word.addDropCap',paragraphId,variant,lines:3,spacing:4.25,...values});
function sample(text,prefix=''){
  const files=unzipSync(createBlankDocx());
  const body='<w:p w14:paraId="D2001521"><w:pPr><w:keepNext/><w:pageBreakBefore/><w:widowControl/></w:pPr>'+
    '<w:r><w:rPr><w:b/><w:color w:val="252561"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
  let xml=strFromU8(files[path]).replace('<w:body>','<w:body>'+prefix+body);
  if(!xml.includes('xmlns:w14='))xml=xml.replace('<w:document ','<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ');
  files[path]=strToU8(xml);return open(file,Buffer.from(zipSync(files)));
}
const paragraph=(s,id)=>s.read({scope:'paragraph',id}).word;
const lead=s=>paragraph(s,s.read({scope:'body',limit:1}).word.items[0].id);
const xml=s=>strFromU8(unzipSync(s.save())[path]);

for(const initial of ['（','E\u0301','第','7'])test('drop cap update and removal retain the host, colour and page break for '+initial,()=>{
  const text=initial+'伴随文字',s=sample(text);
  edit(s,'drop');const first=lead(s);
  assert.equal(first.text,initial);assert.equal(paragraph(s,paragraphId).text,'伴随文字');
  assert.deepEqual(first.paragraphFormat.dropCap,{variant:'drop',lines:3,spacing:4.25});
  assert.equal(first.paragraphFormat.pageBreakBefore,true);
  assert.ok(!paragraph(s,paragraphId).paragraphFormat.pageBreakBefore);
  edit(s,'margin',{fontFamily:'Georgia',lines:4,spacing:8.5});
  assert.equal(lead(s).id,first.id);assert.equal(lead(s).runs[0].fontFamily,'Georgia');
  assert.deepEqual(lead(s).paragraphFormat.dropCap,{variant:'margin',lines:4,spacing:8.5});
  const stored=xml(s);assert.equal(stored.match(/<w:framePr/gu).length,1);
  assert.match(stored,/<w:framePr[^>]*w:hAnchor="page"/u);
  const check=validateOoxmlSchema(new Map(Object.entries(unzipSync(s.save()))),[main],'transitional');
  assert.equal(check.checkedParts,1);assert.deepEqual(check.issues,[]);
  const cold=open(file,s.save());edit(cold,'none');
  const restored=paragraph(cold,paragraphId);
  assert.equal(restored.text,text);assert.equal(restored.paragraphFormat.pageBreakBefore,true);
  assert.ok(restored.runs.every(r=>r.bold&&r.color==='#252561'));assert.doesNotMatch(xml(cold),/<w:framePr/u);
  assert.ok(cold.undo());assert.equal(lead(cold).id,first.id);assert.ok(cold.redo());
  assert.equal(lead(cold).text,text);cold.close();s.close();
});
test('missing lines default to one and unrelated frame data survives a variant change',()=>{
  const s=sample('After','<w:p><w:pPr><w:framePr w:dropCap="drop" w:anchorLock="1"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>');
  assert.equal(lead(s).paragraphFormat.dropCap.lines,1);
  edit(s,'margin');assert.match(xml(s),/<w:framePr[^>]+w:anchorLock="1"/u);s.close();
});
test('do not convert an ordinary frame, section break, or bookmarked initial into body text',()=>{
  for(const [attr,extra,content] of [['w:wrap="around"','',''],['w:dropCap="drop"','<w:sectPr/>',''],
    ['w:dropCap="margin"','','<w:bookmarkStart w:id="0" w:name="keep"/><w:bookmarkEnd w:id="0"/>']]){
    const s=sample('After','<w:p><w:pPr><w:framePr '+attr+'/>'+extra+'</w:pPr>'+content+'<w:r><w:t>A</w:t></w:r></w:p>');
    const original=xml(s);
    assert.throws(()=>edit(s,'none'));assert.throws(()=>edit(s,'drop'));
    assert.equal(xml(s),original);s.close();
  }
});
