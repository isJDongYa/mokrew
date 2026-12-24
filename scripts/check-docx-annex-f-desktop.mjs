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
import { packageFile } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const wordAnnexFArtFixtures = ['docx-99-strict-annex-f-art-borders.docx', 'docx-99-transitional-annex-f-art-borders.docx'];
const artPath = packageFile('growth.document.docx/assets/ooxml-art-borders/OfficeOpenXML-WordprocessingMLArtBorders.zip');
const positions = ['bottom', 'bottomLeft', 'bottomRight', 'left', 'right', 'top', 'topLeft', 'topRight'];
const named = [['apples','apples'], ['palmsColor','palmsColo'], ['waveline','waveLine']];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

export async function checkDocxAnnexFArt(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, resize, project,
    savedChecklistSamples, toggleMax, ui, click, valueOf, waitForForm } = context;
  const art = unzipSync(readFileSync(artPath));
  const paper = '.document-body .office-page';
  const nativeBorderXml = path => Buffer.from(unzipSync(readFileSync(path))['word/document.xml']).toString()
    .match(/<w:pgBorders\b[\s\S]*?<\/w:pgBorders>/gu);
  await resize(1640, 1000);
  async function inspect(page, style, archiveName, exact) {
    const pageSelector = `${paper}[data-document-page="${page}"]`;
    const found = pageSelector + ' [data-word-page-border-art]';
    await until(() => evaluate(`Boolean(${ui(pageSelector)})`), 'find the real page ' + style);
    await evaluate(`${ui(pageSelector)}.scrollIntoView({ block: 'start' })`);
    await until(() => evaluate(`(() => {
      const tiles = [...document.querySelectorAll(${JSON.stringify(found)})];
      return tiles.length === 8 && tiles.every(tile => {
        const img = tile.querySelector('img');
        const rect = tile.getBoundingClientRect();
        const side = tile.dataset.wordPageBorderArt;
        const { width, height } = getComputedStyle(tile);
        const twentyPoints = css => Math.abs(parseFloat(css) - 20*4/3) < .02;
        if (side !== 'top' && side !== 'bottom' && !twentyPoints(width)) return false;
        if (side !== 'left' && side !== 'right' && !twentyPoints(height)) return false;
        return img?.complete && img.naturalWidth > 0 && getComputedStyle(tile).backgroundImage.includes('/office-art-borders/') && rect.width > 5 && rect.height > 5;
      });
    })()`), 'the eight official artwork images actually paint for ' + style);
    assert.equal(await evaluate(`${ui(pageSelector + ' .word-page-border')}.dataset.borderTop`), style);
    const mapped = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(found)}), tile => [tile.dataset.wordPageBorderArt,
      new URL(tile.querySelector('img').src).pathname.split('/').at(-1)])`);
    assert.deepEqual(mapped.sort((a,b) => a[0].localeCompare(b[0])), positions.map(position => [position, `${archiveName}_${position}.png`]));
    if (exact) {
      const digests = await evaluate(`Promise.all([...document.querySelectorAll(${JSON.stringify(found + ' img')})].map(async img => {
        const bytes = await (await fetch(img.src)).arrayBuffer();
        const digest = [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(byte => byte.toString(16).padStart(2, '0')).join('');
        return [new URL(img.src).pathname.split('/').at(-1), digest];
      }))`);
      for (const [filename, digest] of digests) assert.equal(digest, hash(art[filename]));
    }
  }
  for (const file of wordAnnexFArtFixtures) {
    const path = join(project, file);
    const before = nativeBorderXml(path);
    assert.equal(before.length, 3);
    await openOffice(file, paper);
    for (const [index, [style, archiveName]] of named.entries()) await inspect(index + 1, style, archiveName, true);
    await evaluate(`${ui(paper + '[data-document-page="1"]')}.scrollIntoView({ block: 'start' })`);
    await hit('edit native body with Annex F borders', 'button.document-mode[aria-label="编辑"]');
    await hit('open the insert ribbon', '[role=tab][aria-label="插入"]');
    await hit('insert a native sentence under page art', '.document-ribbon button[aria-label="插入段落"]');
    await until(() => evaluate(`Boolean(${ui('.form-popover textarea')})`), 'the native paragraph text entry appears');
    await valueOf('.form-popover textarea', 'Annex F artwork retained after native edit.');
    await click('.form-popover form button[type=submit]');
    await waitForForm();
    const text='Annex F artwork retained after native edit.';
    const check=present=>until(()=>evaluate(`[...document.querySelectorAll('${paper} p')].some(n=>n.textContent===${JSON.stringify(text)})===${present}`),'body sentence and artwork history');
    await check(true);
    for(const [label,present] of [['撤销',false],['重做',true]]){
      await hit('check native art history '+label,'.document-ribbon button[aria-label="'+label+'"]:enabled');
      await check(present);
      await inspect(1,...named[0],true);
    }
    await saveDocument();
    assert.deepEqual(nativeBorderXml(path), before);
    if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, file.replace('.docx', '-edited.docx')));
    await reopenSavedOffice(file, paper);
    await check(true);
    for (const [index, [style, archiveName]] of named.entries()) {
      await inspect(index + 1, style, archiveName, false);
      await shot('docx-44-annex-f-' + style + '-' + file.split('-')[2]);
    }
    await toggleMax(false);
  }
  await resize(1280, 900);
  passed('DOCX-V006');
}
