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
import { downloadedZip as download } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const conventionalPathFixtures = ['pptx-36-dispatch-package.pptx', 'pptx-38-interleaved-dispatch.pptx'];
const sha = value => createHash('sha256').update(value).digest('hex');

export async function checkConventionalPaths(ctx) {
  const { openOffice, activeDocument, call, evaluate, hit, host, project, resize, savedChecklistSamples,
    shot, toggleMax, ui, until } = ctx;
  const ribbon = '.document-ribbon:not([hidden]) ';
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const modal = 'dialog.office-dependency-bundle[open]';
  const exportButton = modal + ' button[aria-label="下载清理后的副本"]';
  const output = join(savedChecklistSamples, 'compatibility');
  mkdirSync(output, {recursive:true});
  const records = [];
  await resize(1650, 1020);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  try {
    for (const name of conventionalPathFixtures) {
      const input = readFileSync(join(project,name));
      await openOffice(name, page);
      const enter = 'button.document-mode[aria-label="编辑"]';
      if (await evaluate('Boolean(' + ui(enter) + ')')) await hit('enter native edit mode',enter);
      await until(() => evaluate('Boolean(' + ui('button.document-mode[aria-label="只读"]:not([aria-busy])') + ')'),'show editor ribbon');
      const id = await activeDocument();
      const status = () => host.runtime.dispatch('document.status',{id});
      const before = await status();
      await hit('open File menu',ribbon + '.office-file-menu');
      await hit('prepare a delivery copy','[role=menuitem][aria-label="清理交付副本"]');
      await until(() => evaluate(ui(exportButton)+'?.disabled === true'),'explicit consent before export');
      await hit('standardize package paths only',modal + ' input[name=conventionalPaths]');
      await until(() => evaluate(ui(exportButton)+'?.disabled === false'),'finish AST preflight');
      assert.equal(await evaluate('Array.from('+ui(modal)+'.querySelectorAll("input:checked")).map(e=>e.name).join(",")'),'conventionalPaths');
      const plan = await evaluate(ui(modal + ' input[name=conventionalPaths]')+'.closest("section").textContent');
      for (const move of ['package/dispatch.xml → ppt/presentation.xml','package/hall/inspection.xml → ppt/slides/slide1.xml','ppt/media/DECK%20detail.png → ppt/media/image1.png']) {
        assert.ok(plan.includes(move),plan);
      }
      await shot('conventional-paths-' + name.slice(5,7));
      const target = join(output,name.replace('.pptx','-交付副本.pptx'));
      assert.equal(existsSync(target),false);
      await hit('export a separate native copy',exportButton);
      const result = await until(() => download(target),'finish writing the separate PPTX');
      const first = unzipSync(input), after = unzipSync(result);
      const owner = 'package/hall/inspection.xml';
      const beforePage = first[owner] ?? Buffer.concat([first[owner + '/[0].piece'],first[owner + '/[1].last.piece']]);
      assert.deepEqual(Buffer.from(after['ppt/slides/slide1.xml']), Buffer.from(beforePage));
      assert.deepEqual(after['ppt/presentation.xml'],first['package/dispatch.xml']);
      assert.deepEqual(after['ppt/media/image1.png'],first['ppt/media/DECK%20detail.png']);
      assert.equal(Object.keys(after).some(f => f.endsWith('.piece')),false);
      const saved = await status();
      assert.equal(saved.revision,before.revision);
      assert.equal(saved.dirty,false);
      assert.deepEqual(readFileSync(join(project,name)),input);
      await toggleMax(false);
      records.push({ name, plan, input:sha(input), output:sha(result), revision:saved.revision });
    }
  } finally {
    await call('Page.setDownloadBehavior',{behavior:'default'});
  }
  assert.equal(records[0].output,records[1].output);
  writeFileSync(join(output,'paths.json'),JSON.stringify(records,null,2)+'\n');
  console.log('PPTX exported conventional package paths', records[0].output);
}
