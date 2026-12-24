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
import { documentCheck, installed } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'list-paste');
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { docxClipboardFragment } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/clipboardFragment.js');
import {pair,range,paras,target,collisions} from '../docx-list-paste-fixture.mjs';

const [from,to]=pair;
const read=name=>readFileSync(join(checkFiles.fixtures,name));
const pkg=unzipSync(read(from)),doc='word/document.xml';
pkg[doc]=strToU8(collisions(strFromU8(pkg[doc]),pkg));
const labels=ps=>ps.map(p=>p.listMarker?.text);
for(const mode of ['source','destination'])test('Keep copied list boundaries and use '+mode+' numbering for identical ids',()=>{
  const src=open(from,zipSync(pkg)),dst=open(to,read(to));
  try{
    dst.apply(target(dst.ast().word));
    const rows=range(src.ast().word),[first,a,b]=rows;
    assert.deepEqual(labels(rows),['6.','7.','8.']);
    assert.equal(src.ast().word.sections.length,2);
    const fragment=docxClipboardFragment(src.ast(),{start:{paragraphId:a.id,offset:0},end:{paragraphId:b.id,offset:b.text.length}});
    assert.equal(fragment.completeList,true);assert.equal(first.numberingDefinition.start,6);
    const [c,d]=paras(dst.ast().word).slice(4,6);
    assert.equal(c.numberingId,a.numberingId);assert.equal(d.numberingId,b.numberingId);
    const row=s=>paras(s.ast().word).slice(4,8);
    const expected=mode==='source'?['7.','8.']:['4.','5.'];
    const check=s=>{
      const ps=row(s);
      assert.deepEqual(labels(ps),['2.','3.',...expected]);
      assert.deepEqual(ps.map(p=>p.text),[c,d,a,b].map(p=>p.text));
      assert.deepEqual(ps.map(p=>p.numberingLevel),[0,0,0,0]);
      assert.equal(ps[2].numberingId===ps[0].numberingId,mode==='destination');
      assert.equal(ps[2].numberingId,ps[3].numberingId);
      assert.equal(ps[3].paragraphFormat.leftIndent,mode==='source'?24:42);
      assert.equal(ps[3].numberingDefinition.start,mode==='source'?7:2);
    };
    dst.apply({kind:'word.pasteParagraphs',paragraphId:d.id,startOffset:d.text.length,endOffset:d.text.length,fragment,styleMode:mode});
    check(dst);dst.undo();assert.deepEqual(labels(row(dst)).slice(0,2),['2.','3.']);dst.redo();check(dst);
    const reopened=open(to,dst.serialize());try{check(reopened)}finally{reopened.close()}
    assert.deepEqual(labels(range(src.ast().word)),['6.','7.','8.']);
  }finally{src.close();dst.close()}
});

test('Destination formatting preserves copied list boundaries in an unnumbered paragraph',()=>{
  const src=open(from,zipSync(pkg)),dst=open(to,read(to));
  try{
    const [,a,b]=range(src.ast().word);
    const fragment=docxClipboardFragment(src.ast(),{start:{paragraphId:a.id,offset:0},end:{paragraphId:b.id,offset:b.text.length}});
    const first=paras(dst.ast().word).findIndex(p=>p.text&&!p.numberingId);
    assert.ok(first>=0);
    const p=paras(dst.ast().word)[first];
    const check=s=>{
      const rows=paras(s.ast().word).slice(first,first+2);
      assert.deepEqual(rows.map(row=>row.text),[a.text,b.text]);
      assert.deepEqual(labels(rows),['7.','8.']);
      assert.equal(rows[0].numberingId,rows[1].numberingId);
    };
    dst.apply({kind:'word.pasteParagraphs',paragraphId:p.id,startOffset:0,endOffset:p.text.length,fragment,styleMode:'destination'});
    check(dst);dst.undo();assert.deepEqual(paras(dst.ast().word)[first],p);dst.redo();check(dst);
    const reopened=open(to,dst.serialize());try{check(reopened)}finally{reopened.close()}
  }finally{src.close();dst.close()}
});
