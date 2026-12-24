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
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const documentName = 'docx-96-water-shift-icon-legend.docx';
const suppliedIcon = 'docx-96-intake-signal.svg';
export const vectorIconFixtures = [documentName, suppliedIcon];

export async function checkDocxVectorIcons({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host,
  evaluate, until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, ui }) {
  const paper = '.document-body .office-page';
  const ribbon = '.document-ribbon:not([hidden])';
  const picker = '.path-picker[open]';
  const q = JSON.stringify;
  const ready = (selector, detail) => until(() => evaluate('Boolean(' + ui(selector) + ')'), detail);
  const svgButton = ribbon + ' button[aria-label="矢量图标"]:not(:disabled)';
  const picture = alt => paper + ' .word-picture img[alt=' + q(alt) + ']';
  const visibleSvg = (alt, width, height, visualWidth) => until(() => evaluate('(() => { const image = ' + ui(picture(alt))
    + '; return image?.naturalWidth === ' + width + ' && image.naturalHeight === ' + height
    + ' && image.getBoundingClientRect().width >= ' + visualWidth + '; })()'), 'Actual rendered SVG art for ' + alt);
  const select = async name => {
    const address = picker + ' .path-picker-toolbar input';
    const idle = picker + ' .path-picker-list[aria-busy="false"]';
    await ready(address, 'The vector icon chooser opens');
    await ready(idle, 'The directory finishes loading');
    if (await evaluate(ui(address) + '.value') !== project) {
      await evaluate('(() => { const input = ' + ui(address) + '; input.value = ' + q(project) + '; input.form.requestSubmit(); })()');
    }
    const row = idle + ' .path-picker-row[data-path=' + q(join(project, name)) + ']';
    await hit('Choose the synthetic SVG source from test1', row);
    await ready(row + '[aria-selected=true]', 'The intended SVG item is selected');
    await hit('Confirm the SVG source', picker + ' .path-picker-accept:not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'The SVG is accepted and the picker closes');
  };
  const instances = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.blocks.filter(item => item.vectorResourceId);
  const paint = async () => {
    await visibleSvg('仪表', 24, 24, 42);
    await visibleSvg(suppliedIcon, 160, 100, 96);
    for (const label of ['仪表', suppliedIcon]) {
      const url = await evaluate(ui(picture(label)) + '.currentSrc');
      assert.match(url, /^(?:data:image\/svg\+xml;base64,|blob:)/u);
    }
  };

  await resize(1800, 1000);
  await openOffice(documentName, paper);
  await until(() => evaluate(ui(paper) + '?.innerText.includes("Water Shift Icon Legend")'), 'The authored relay icon legend paints');
  await hit('Enter editable Word document', 'button.document-mode[aria-label="编辑"]');
  const insert = ribbon + ' [role=tab][aria-label="插入"]';
  await hit('Open the Word Insert tools', insert);
  await hit('Open the native vector icon gallery', svgButton);
  await hit('Choose the built-in Gauge icon', '[role=menuitem][aria-label="仪表"]');
  await visibleSvg('仪表', 24, 24, 42);

  if (!await evaluate('Boolean(' + ui(insert + '[aria-selected=true]') + ')')) {
    await hit('Return from the selected picture to the Insert tools', insert);
  }
  await hit('Open the vector icon gallery again', svgButton);
  await hit('Choose a local original vector file', '[role=menuitem][aria-label="从 SVG 文件插入"]');
  await select(suppliedIcon);
  await paint();
  await shot('docx-96-vector-icons-edit');
  const receipt = await instances();
  assert.equal(receipt.length, 2);
  const imported = receipt.find(item => item.alt === suppliedIcon);
  const gauge = receipt.find(item => item.alt === '仪表');
  assert.deepEqual([gauge.width, gauge.height], [42, 42]);
  assert.deepEqual([imported.width, imported.height], [96, 60]);
  await hit('Undo the inserted local icon', '.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async () => (await instances()).length === 1 && await evaluate('!' + ui(picture(suppliedIcon))),
    'only the built-in icon remains after undo');
  await visibleSvg('仪表', 24, 24, 42);
  await hit('Redo the inserted local icon', '.office-quick-actions button[aria-label="重做"]:enabled');
  await paint();
  assert.deepEqual(await instances(), receipt);
  await saveDocument();

  const bytes = readFileSync(join(project, documentName));
  const saved = unzipSync(bytes);
  assert.deepEqual(Buffer.from(saved[imported.vectorPartPath]), readFileSync(join(project, suppliedIcon)));
  assert.match(Buffer.from(saved[gauge.vectorPartPath]).toString(), /<svg\b/u);
  for (const [item, width, height] of [[imported, 320, 200], [gauge, 48, 48]]) {
    const raster = Buffer.from(saved[item.fallbackResourceId]);
    assert.equal(raster.toString('ascii', 12, 16), 'IHDR');
    assert.deepEqual([raster.readUInt32BE(16), raster.readUInt32BE(20)], [width, height]);
  }
  const xml = Buffer.from(saved['word/document.xml']).toString();
  assert.equal((xml.match(/<asvg:svgBlip\b/gu) ?? []).length, 2);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-96-vector-icons-saved.docx'), bytes);
  }

  await reopenSavedOffice(documentName, paper);
  await paint();
  assert.deepEqual(await instances(), receipt);
  await shot('docx-96-vector-icons-reopened');
  await toggleMax(false);
  passed('DOCX-E183');
}
