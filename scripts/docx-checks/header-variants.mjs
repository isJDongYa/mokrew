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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'header-variants');
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { RunningTree } = await installed('tree/dist/startup.js');
const filename = 'docx-69-tidal-intake-headers.docx';
const evenText = 'Tidal intake · verified even readings · ';
const expected = [
  ['default', 'word/header3.xml', 'Tidal intake · odd watch · '],
  ['first', 'word/header1.xml', 'Tidal intake · first briefing · '],
  ['even', 'word/header2.xml', 'Tidal intake · even readings · '],
];

test('DOCX-P166 and DOCX-V015 preserve the first, default and even headers when editing the even story and reopening', async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-69-')));
  const path = join(root,filename);
  const original = readFileSync(join(fixtures,filename));
  copyFileSync(join(fixtures,filename),path);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'default');
  const runtime = new RunningTree(join(root,'state'));
  try {
    const workspace = await runtime.dispatch('workspace.add', { path:root, name:'Tidal intake tests' });
    const scope = { workspace:workspace.id, homeWorkspace:workspace.id };
    const run = (action, data) => runtime.dispatch(action,{ ...scope, ...data });
    const preview = async id => (await run('document.preview',{ id })).content;
    const { id } = await run('document.open',{ path });
    const state = await preview(id);
    assert.equal(state.word.evenAndOddHeaders,true);
    assert.equal(state.word.sections.length,2);
    const variants = section => section.headers.map(header => [header.type,header.partPath,header.textParagraphs[0][0]]);
    for (const [index, section] of state.word.sections.entries()) {
      assert.equal(section.differentFirstPage,true);
      assert.deepEqual(variants(section),expected);
      assert.ok(section.headers.every(item => item.inherited === (index > 0) && item.pageNumber === 'page'));
    }
    const sourceCheck = (await run('document.preview',{ id,view:'word-schema-validation' })).content;
    assert.deepEqual([sourceCheck.checkedParts,sourceCheck.invalidParts],[5,0],JSON.stringify(sourceCheck));

    await run('document.mode',{ id,edit:true });
    await run('document.command',{ id,command:{
      kind:'word.editPageStory',action:'setText',story:'header',type:'even',
      sectionId:state.word.sections[0].id,paragraph:0,slot:0,text:evenText,
    } });
    await run('document.save',{ id });
    const saved = readFileSync(path);
    const before = unzipSync(original);
    const after = unzipSync(saved);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    assert.deepEqual(Object.keys(before).filter(part => !Buffer.from(before[part]).equals(Buffer.from(after[part]))), ['word/header2.xml']);
    assert.match(Buffer.from(after['word/header2.xml']).toString(),/<w:fldSimple w:instr=" PAGE ">/u);
    assert.match(Buffer.from(after['word/header2.xml']).toString(),/<w:hyperlink r:id="rGate">/u);
    await run('document.discard',{ id });
    const reopened = await run('document.open',{ path });
    assert.notEqual(reopened.id,id);
    const word = (await preview(reopened.id)).word;
    const revised = expected.map(item => item[0] === 'even' ? [item[0],item[1],evenText] : item);
    for (const [index,section] of word.sections.entries()) {
      assert.deepEqual(variants(section),revised);
      assert.ok(section.headers.every(item => item.inherited === (index > 0)));
    }
    const targetCheck = (await run('document.preview',{ id:reopened.id,view:'word-schema-validation' })).content;
    assert.equal(targetCheck.invalidParts,0,JSON.stringify(targetCheck));
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'docx-69-edited-native.docx'));
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
});
