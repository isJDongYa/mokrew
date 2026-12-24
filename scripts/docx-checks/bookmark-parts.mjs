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
const { wordFieldBookmark } = await installed('docx-shared/dist/field-syntax.js');

const file='parts.docx',main='word/document.xml',library='word/glossary/document.xml';
const controls=s=>s.read({scope:'controls',limit:100}).word.items;
const insert={kind:'word.insertContentControl',controlType:'building-block',title:'Review',value:'',emptyPrompt:'Enter review notes'};
const update=(s,id,value)=>s.apply({kind:'word.updateContentControl',contentControlId:id,value});
const xml=s=>strFromU8(unzipSync(s.save())[main]);
test('Quick Parts retain the parent gallery and the child prompt across a cold open and clearing',()=>{
  const s=open(file,createBlankDocx());
  s.apply(insert);
  const [part,child]=controls(s);
  assert.equal(part.type,'building-block');assert.equal(part.title,insert.title);
  assert.deepEqual(part.buildingBlock,{gallery:'Quick Parts',category:'General',unique:false});
  assert.equal(child.parentContentControlId,part.id);assert.ok(child.showingPlaceholder);
  assert.equal(child.text,insert.emptyPrompt);assert.ok(child.placeholderDocumentPart);
  assert.ok(s.undo());assert.deepEqual(controls(s),[]);assert.ok(s.redo());
  update(s,child.id,'First review');
  const bytes=s.save(),cold=open(file,bytes),[outer,inner]=controls(cold);
  assert.equal(inner.text,'First review');assert.equal(inner.showingPlaceholder,undefined);
  assert.equal(inner.placeholderDocumentPart,child.placeholderDocumentPart);assert.deepEqual(outer.buildingBlock,part.buildingBlock);
  const parts=unzipSync(bytes);
  const validation=validateOoxmlSchema(new Map(Object.entries(parts)),[main,library].map(path=>({path,
    contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.'+(path===main?'main':'glossary')+'+xml'})),'transitional');
  assert.deepEqual(validation.issues,[]);assert.ok(validation.checkedParts>=1);
  assert.match(strFromU8(parts[library]),/Enter review notes/u);
  assert.ok(!strFromU8(parts[library]).includes('First review'));
  update(cold,child.id,'');assert.deepEqual(controls(cold),[part,child]);
  cold.apply(insert);assert.equal(new Set(controls(cold).map(c=>c.id)).size,4);
  const another=controls(cold)[3];assert.notEqual(another.placeholderDocumentPart,child.placeholderDocumentPart);
  update(cold,another.id,'Second review');assert.equal(controls(cold)[1].text,insert.emptyPrompt);
  cold.close();s.close();
});
test('A document part cannot overwrite its child or combine an imported entry with a local prompt',()=>{
  const s=open(file,createBlankDocx());s.apply(insert);
  const first=controls(s);
  assert.throws(()=>update(s,first[0].id,'delete child'));
  for(const extra of [{glossaryName:'Existing'},{emptyPrompt:'unsafe\nline'},{value:'existing value'}])
    assert.throws(()=>s.apply({...insert,...extra}));
  assert.deepEqual(controls(s),first);s.close();
});
test('Bookmark rename operand positions preserve leading space and quotes, ignoring unrelated field switches',()=>{
  for(const name of ['REF','PAGEREF','NOTEREF','GOTOBUTTON','XE "name" \\r','TA \\l "case" \\r','TOA \\b','TOC \\b','INDEX \\b','HYPERLINK \\l']){
    const code='  '+name+'  "OldName"  ';
    const hit=wordFieldBookmark(code);assert.equal(hit.name,'OldName');
    assert.equal(code.slice(hit.start,hit.end),'OldName');
  }
  for(const code of ['XE "Name \\r OldName"','REF','SEQ name \\r OldName','TC "Name" \\l OldName','TA \\l "OldName"',
    'HYPERLINK "https://example.org" \\l "OldName"','XE "invalid \\r OldName'])assert.equal(wordFieldBookmark(code),undefined);
});
test('Rename updates quoted simple XE and a split complex TA, retaining separate instruction fragments',()=>{
  const files=unzipSync(createBlankDocx());
  const body='<w:p><w:bookmarkStart w:id="1" w:name="OldName"/><w:r><w:t>Original</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'+
    '<w:p><w:fldSimple w:instr="XE &quot;OldName&quot; \\r &quot;oldNAME&quot;"/></w:p>'+
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TA \\l "OldName" \\r Old</w:instrText></w:r>'+
    '<w:r><w:instrText>Name \\c 2 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'+
    '<w:p><w:fldSimple w:instr="XE &quot;OldName&quot; \\r OldNameExtra"/></w:p>';
  files[main]=strToU8(strFromU8(files[main]).replace('<w:body>','<w:body>'+body));
  const s=open(file,Buffer.from(zipSync(files)));
  s.apply({kind:'word.renameBookmark',bookmarkId:'1',name:'New'});
  const edited=xml(s);
  assert.ok(edited.includes('XE &quot;OldName&quot; \\r &quot;New&quot;'));
  assert.ok(edited.includes('\\r New</w:instrText>'));assert.ok(edited.includes('> \\c 2 </w:instrText>'));
  assert.ok(edited.includes('\\r OldNameExtra'));
  s.undo();assert.ok(xml(s).includes('\\r Old</w:instrText>'));s.redo();assert.equal(xml(s),edited);s.close();
});
