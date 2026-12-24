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
const checkFiles = documentCheck('docx', 'legacy-media');
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { RunningTree } = await installed('tree/dist/startup.js');
const filename = 'docx-70-archived-gate-markings.docx';
const addition = 'The archive supervisor reviewed the recovered gate markings.';
const main = 'word/document.xml';
const fallbackPart = 'word/media/tidal-seal.png';
const olePart = 'word/embeddings/archive-report.bin';
const inkPart = 'customXml/tidal-ink.xml';

test('DOCX-P260 P261 P262 preserve real fallback, OLE and InkML resources across native AST save and reopen', async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-70-')));
  const path = join(root,filename);
  const initial = readFileSync(join(fixtures,filename));
  copyFileSync(join(fixtures,filename),path);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'default');
  const runtime = new RunningTree(join(root,'state'));
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Archive rendering fixtures' });
    const scope = { workspace:workspace.id, homeWorkspace:workspace.id };
    const call = (action,args) => runtime.dispatch(action,{ ...scope,...args });
    const preview = async id => (await call('document.preview',{ id })).content;
    const verify = async id => {
      const { word } = await preview(id);
      assert.ok(word.compatibility.alternateContent.some(item => item.selected === 'fallback'
        && item.choices[0].requires[0].prefix === 'gateFuture'));
      const fallback = word.blocks.find(block => block.drawingId === 'tidal-vml-fallback');
      assert.deepEqual([fallback.compatibilityMode,fallback.relationshipId,fallback.partPath,fallback.resourceId],
        ['vml','rTidalFallback',fallbackPart,fallbackPart]);
      const ole = word.blocks.find(block => block.drawingKind === 'embedded-object' && block.drawingId === 'archive-capsule-preview');
      assert.deepEqual([ole.objectType,ole.relationshipId,ole.partPath,ole.previewResourceId],
        ['embed','rOpaqueCapsule',olePart,'word/media/image1.png']);
      const artwork = word.blocks.find(block => block.drawingKind === 'ink');
      assert.equal(artwork.partPath,inkPart);
      assert.equal(artwork.relationshipId,'rTidalInk');
      assert.equal(artwork.inParagraph,true);
      assert.deepEqual(artwork.ink.traces.map(trace => [trace.id,trace.points.length]),
        [['sluice',4],['levee',3],['penTravel',2]]);
      assert.deepEqual(artwork.ink.traces[0].points[1],{ x:45,y:18,pressure:0.83,time:24 });
      assert.deepEqual(artwork.ink.brushes.map(brush => [brush.id,brush.color,brush.width]),[['blue','#256383',1.6],['rust','#a34732',3]]);
      assert.ok(word.blocks.some(block => block.runs?.some(run => run.image?.drawingId === '70')));
      return word;
    };
    const { id } = await call('document.open',{ path });
    await verify(id);
    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'word.insertParagraph',text:addition } });
    await call('document.save',{ id });
    const actual = readFileSync(path);
    const before = unzipSync(initial);
    const after = unzipSync(actual);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    assert.deepEqual(Object.keys(before).filter(key => !Buffer.from(before[key]).equals(Buffer.from(after[key]))),[main]);
    assert.equal(Buffer.from(after[olePart]).subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
    assert.match(Buffer.from(after[main]).toString(),/<mc:Choice Requires="gateFuture">[\s\S]*?Inactive future rendering branch/u);
    assert.match(Buffer.from(after[main]).toString(),/<mc:Fallback>[\s\S]*?<v:imagedata\b[^>]*\br:id="rTidalFallback"/u);
    await call('document.discard',{ id });
    const reopened = (await call('document.open',{ path })).id;
    const word = await verify(reopened);
    assert.ok(word.blocks.some(block => block.text === addition));
    mkdirSync(output,{ recursive:true });
    copyFileSync(path,join(output,'docx-70-saved-native.docx'));
  } finally {
    await runtime.close();
    rmSync(root,{ recursive:true,force:true });
  }
});
