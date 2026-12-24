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
const checkFiles = documentCheck('docx', 'group-geometry');
import {assertVmlTitleDiagnostic,validateQualifiedVmlTitle} from '../docx-vml-image-title.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const input = checkFiles.fixtures;
const output = checkFiles.output;
const { RunningTree } = await installed('tree/dist/startup.js');
const updated = 'The intake survey layout was reviewed without reshaping the group.';
const cases = [
  ['DOCX-P259','locked-canvas','docx-75-locked-canvas-strict.docx','strict'],
  ['DOCX-P246','shape-group','docx-75-gantry-word-group.docx','transitional'],
];

for (const [id,kind,name,family] of cases) test(id + ' preserves the native coordinate tree through save and reopen', async () => {
  const sandbox = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-75-')));
  const source = join(input,name);
  const path = join(sandbox,name);
  copyFileSync(source,path);
  if (family === 'transitional') await validateQualifiedVmlTitle(readFileSync(source));
  const checkSchema = result => {
    if (family === 'strict') assert.equal(result.invalidParts,0,JSON.stringify(result));
    else assertVmlTitleDiagnostic(result,'/w:document/w:body/w:p[3]/w:r/w:pict/v:shape/v:imagedata');
  };
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(sandbox,'default');
  const runtime = new RunningTree(join(sandbox,'state'));
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:sandbox,name:'Drawing coordinates' });
    const scope = { workspace:workspace.id,homeWorkspace:workspace.id };
    const run = (action,args) => runtime.dispatch(action,{ ...scope,...args });
    const preview = async id => (await run('document.preview',{ id })).content;
    const validate = async id => (await run('document.preview',{ id,view:'word-schema-validation' })).content;
    const start = (await run('document.open',{ path })).id;
    const view = await preview(start);
    const group = view.word.blocks.find(item => item.drawingKind === kind);
    const tree = group.group;
    assert.equal(view.wordPackage.schemaFamily,family);
    assert.deepEqual([group.width,group.height,group.drawingId],[200,100,'75']);
    assert.deepEqual(tree.viewport,{ x:2040000,y:916000,width:2540000,height:1270000 });
    assert.deepEqual(tree.unsupported,[]);
    const root = tree.items[0];
    assert.deepEqual(root.padding,{ x:100000,y:200000,width:400000,height:200000 });
    const [marker,nested,clip] = root.items;
    assert.deepEqual([marker.kind,marker.modelId,marker.x,marker.y,marker.width,marker.height,marker.fill],
      ['shape','101',150000,225000,100000,50000,'#28647A']);
    assert.deepEqual([nested.modelId,nested.rotation,nested.flipH,nested.flipV],['102',90,true,false]);
    assert.deepEqual(nested.padding,{ x:10,y:20,width:100,height:100 });
    assert.deepEqual(nested.items.map(item => [item.kind,item.modelId,item.x,item.y,item.width,item.height]),
      [['shape','103',20,40,20,40],['picture','104',70,70,30,30]]);
    assert.deepEqual([nested.items[1].relationshipId,nested.items[1].resourceId],
      ['rObservation','word/media/observation-tile.png']);
    if (family === 'strict') assert.deepEqual([clip.modelId,clip.x,clip.width],['105',50000,100000]);
    else assert.equal(view.word.compatibility.alternateContent[0].selected,0);

    const beforeValidation = await validate(start);
    checkSchema(beforeValidation);
    await run('document.mode',{ id:start,edit:true });
    await run('document.command',{ id:start,command:{ kind:'word.insertParagraph',text:updated } });
    await run('document.save',{ id:start });
    const before = unzipSync(readFileSync(source));
    const bytes = readFileSync(path);
    const after = unzipSync(bytes);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    assert.deepEqual(Object.keys(before).filter(name => !Buffer.from(before[name]).equals(Buffer.from(after[name]))),['word/document.xml']);
    if (family === 'transitional') assert.match(Buffer.from(after['word/document.xml']).toString(),/<mc:Fallback>[\s\S]*?original-group-preview/u);
    await run('document.discard',{ id:start });
    const reopened = (await run('document.open',{ path })).id;
    const saved = await preview(reopened);
    assert.ok(saved.word.blocks.some(item => item.text === updated));
    assert.deepEqual(saved.word.blocks.find(item => item.drawingKind === kind).group,tree);
    const afterValidation = await validate(reopened);
    checkSchema(afterValidation);
    mkdirSync(output,{ recursive:true });
    copyFileSync(path,join(output,name.replace('.docx','-saved.docx')));
  } finally {
    await runtime.close();
    rmSync(sandbox,{ recursive:true,force:true });
  }
});
