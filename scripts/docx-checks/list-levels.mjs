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
const checkFiles = documentCheck('docx', 'list-levels');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { formatListCounter: label } = await installed('docx-shared/dist/list-numbering.js');
import {fixtures,id,listLevels} from '../docx-list-level-fixture.mjs';

const [name]=fixtures;
const bytes=readFileSync(join(checkFiles.fixtures,name));
const custom=(pattern,...values)=>values.map(value=>label(value,'custom',pattern));

test('Number format tokens are dispatched only under custom',()=>{
  assert.deepEqual(custom('I',1,4,10,99),['I','IV','X','XCIX']);
  assert.deepEqual(custom('i',1,4),['i','iv']);
  assert.deepEqual(custom('A',26,27,28,53),['Z','AA','BB','AAA']);
  assert.deepEqual(custom('0001',3,14),['0003','0014']);
  assert.deepEqual(custom('01, 02, 03, ...',1,7,20),['01','07','20']);
  assert.deepEqual(custom('unknownSequence',3,4000000000),['3','4000000000']);
  assert.equal(label(4,'upperRoman','a'),'IV');
  assert.equal(label(4,'decimal','I'),'4');
});

test('Localized list labels distinguish positional counting, named units and script digits',()=>{
  assert.deepEqual(custom('一, 十, 一○○(简), ...',0,10,21,100,101),['○','十','二十一','一○○','一○一']);
  assert.deepEqual(custom('一, 十, 一百(简), ...',0,10,21,100,101),['零','十','二十一','一百','一百零一']);
  assert.deepEqual(custom('壹, 贰, 叁, ...',3,10005),['叁','壹万零伍']);
  assert.deepEqual(custom('甲子, 乙丑, 丙寅, ...',1,60,61),['甲子','癸亥','甲子']);
  assert.deepEqual(custom('๑, ๒, ๓, ...',12),['๑๒']);
  assert.deepEqual(custom('一, 一〇, 一〇〇, ...',10,102),['一〇','一〇二']);
  assert.deepEqual(custom('一, 一○, 一○○(繁), ...',10,102),['一○','一○二']);
});

test('Greek value groups and non-Latin alphabet cycles have independent limits',()=>{
  assert.deepEqual(custom('Α, Β, Γ, ...',6,96,126,6000,10000),['ΣΤ','ϞΣΤ','ΡΚΣΤ',',ΣΤ','Α']);
  assert.deepEqual(custom('α, β, γ, ...',6,200,9999),['στ','σ',',θϡϟθ']);
  assert.deepEqual(custom('A, Ç, Ĝ, ...',4,9,29,30),['Ç','Ğ','Z','AA']);
  assert.deepEqual(custom('а, й, к, ...',3,28,60),['в','ю','ббб']);
});

for(const standard of [false,true])test('Effective definition, LISTNUM and typed edits retain the original list, standard='+standard,()=>{
  const pkg=unzipSync(bytes),doc='word/document.xml';
  const list=listLevels(strFromU8(pkg[doc]),pkg,standard);
  pkg[doc]=strToU8(list.replace('Follow the safety order</w:t></w:r>',
    'Follow the safety order</w:t></w:r><w:fldSimple w:instr=" LISTNUM \\l 3 "><w:r><w:t>OLD</w:t></w:r></w:fldSimple>'));
  const session=open(name,zipSync(pkg));
  const read=(s,n)=>s.read({scope:'paragraph',id:id(n),explainFormat:true}).word;
  const check=(s,last)=>{
    assert.equal(read(s,3).listMarker.text,'IV.BB)');
    assert.equal(read(s,4).listMarker.text,'4.28.6.');
    assert.equal(read(s,4).text,'Follow the safety order'+last);
    assert.equal(read(s,6).format.numbering.override.start,9);
    assert.equal(read(s,7).listMarker.text,standard?'一百零一、':'一○一、');
    assert.equal(read(s,10).listMarker.customNumberFormat,'unknownSequence');
  };
  try{
    check(session,'OLD');
    session.apply({kind:'word.refreshFields'});
    check(session,'4.28.7.');
    session.undo();check(session,'OLD');
    session.redo();check(session,'4.28.7.');
    const saved=open(name,session.serialize());
    try{check(saved,'4.28.7.')}finally{saved.close()}
  }finally{session.close()}
});
