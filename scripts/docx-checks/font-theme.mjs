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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import { join } from 'node:path';
import {unzipSync,strFromU8} from 'fflate';

const checkFiles = documentCheck('docx', 'font-theme');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const name='docx-01-operations-handbook.docx';
const root=checkFiles.root;
const bytes=readFileSync(join(root,'__echoink_document_fixtures__','docx',name));
const run=s=>s.ast().word.blocks[1].runs.find(r=>r.text==='份测试');
const format=patch=>({kind:'word.setRunFormat',paragraphId:'word:para:E0000001',startOffset:1,endOffset:4,format:patch});
const body=s=>strFromU8(unzipSync(s.serialize())['word/document.xml']);
const modify={kind:'word.setDocumentTheme',colors:{accent1:'#266847'},
  fonts:{major:{latin:'Georgia',ea:'微软雅黑'},minor:{latin:'Arial',ea:'苹方-简'}}};

test('Theme faces and tint follow the document through undo and reopen independently of fixed fonts',()=>{
  const s=open(name,bytes);
  s.apply(format({latinFontTheme:'major',eastAsiaFontTheme:'minor',color:'#95B3D7',themeColor:'accent1',themeTint:'99'}));
  const original=run(s);
  assert.equal(original.color,'#95B3D7');
  assert.deepEqual(original.fontReferences,{asciiTheme:'majorAscii',hAnsiTheme:'majorHAnsi',eastAsiaTheme:'minorEastAsia'});
  s.apply(modify);
  const changed=run(s);
  assert.equal(changed.asciiFont,'Georgia');assert.equal(changed.highAnsiFont,'Georgia');
  assert.equal(changed.eastAsiaFont,'苹方-简');assert.equal(changed.complexScriptFont,'Arial');
  assert.notEqual(changed.color,original.color);assert.equal(changed.themeTint,'99');
  s.undo();assert.deepEqual(run(s),original);s.redo();assert.deepEqual(run(s),changed);
  const cold=open(name,s.serialize());assert.deepEqual(run(cold),changed);
  cold.apply(format({asciiFont:'Cambria',color:'#FF0000'}));
  const direct=run(cold);assert.equal(direct.color,'#FF0000');assert.ok(!direct.themeColor&&!direct.themeTint);
  assert.deepEqual(direct.fontReferences,{ascii:'Cambria',hAnsi:'Cambria',eastAsiaTheme:'minorEastAsia'});
  cold.apply(format({color:'#173E2B',themeColor:'accent1',themeShade:'99'}));
  assert.match(body(cold),/w:themeShade="99"/u);
  cold.apply(format({eastAsiaFont:'宋体',color:'auto'}));
  const final=run(open(name,cold.serialize()));assert.ok(!final.themeShade&&!final.themeColor&&!final.color);
  assert.deepEqual(final.fontReferences,{ascii:'Cambria',hAnsi:'Cambria',eastAsia:'宋体'});
});

test('Invalid or ambiguous theme slots and tones never mutate the AST or package',()=>{
  const s=open(name,bytes);
  const old=body(s),initial=s.ast().word.blocks[1];
  for(const invalid of [{latinFontTheme:'other'},{latinFontTheme:'major',asciiFont:'Arial'},
    {eastAsiaFontTheme:'minor',eastAsiaFont:'Arial'},{themeTint:'99',color:'#00CC00'},
    {themeColor:'accent1',color:'#00CC00',themeTint:'99',themeShade:'AA'},
    {themeColor:'accent1',color:'#00CC00',themeShade:'ZZ'}]){
    assert.throws(()=>s.apply(format(invalid)));
    assert.equal(body(s),old);assert.deepEqual(s.ast().word.blocks[1],initial);
  }
});
