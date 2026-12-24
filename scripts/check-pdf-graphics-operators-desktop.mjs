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
import { assertGraphicsAtlasPixels, graphicsFixture, graphicsDiagnosticFixture, graphicsProbes, atlasHeight, atlasWidth }
  from './pdf-graphics-operator-fixture.mjs';

export const pdfGraphicsOperatorFixtures = [graphicsFixture,graphicsDiagnosticFixture];
export const pdfGraphicsOperatorIds = [
  ...Array.from({length:23},(_,i)=>'PDF-P'+(133+i)),
  'PDF-P165','PDF-P166','PDF-P167','PDF-P176','PDF-P178','PDF-P193',
  'PDF-R038','PDF-R039','PDF-R040','PDF-R041','PDF-R042','PDF-R052',
  ...Array.from({length:8},(_,i)=>'PDF-V'+String(44+i).padStart(3,'0')),
  'PDF-V053',
  ...Array.from({length:20},(_,i)=>'PDF-V'+String(54+i).padStart(3,'0')),
  ...Array.from({length:24},(_,i)=>'PDF-V'+String(93+i).padStart(3,'0')),
];

export async function checkPdfGraphicsOperatorsDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm, toggleMax } = context;
  const paper = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const layer = '.pdf-stage[data-page="1"] .pdf-text';
  const points = graphicsProbes.flatMap(item=>item.pixels.map(([x,y])=>[x,atlasHeight-y]));
  const canvas = () => evaluate(`(() => {
    const page = ${ui(paper)};
    if (!page?.width || !page.height) return;
    const context = page.getContext('2d');
    return ${JSON.stringify(points)}.map(([x,y])=>[
      ...context.getImageData(Math.floor((x+.5)*page.width/${atlasWidth}),Math.floor((y+.5)*page.height/${atlasHeight}),1,1).data
    ]);
  })()`);
  async function verifyPixels(label) {
    const samples = await until(canvas,'visible engine canvas for ' + label);
    const tolerance = 12;
    let sample = 0;
    assertGraphicsAtlasPixels(()=>samples[sample++],label,tolerance);
  }

  const before = readFileSync(join(project,graphicsFixture));
  await resize(1440,1000);
  await openOffice(graphicsFixture,paper);
  await verifyPixels('Canvas actual first open');
  await shot('checklist-pdf-39-graphics-operator-atlas');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field = label => '.form-popover input[aria-label=' + JSON.stringify(label) + ']';
  await until(()=>evaluate('Boolean(' + ui(field('文字')) + ')'),'PDF text insertion form');
  await valueOf(field('文字'),'Atlas native saved');
  await valueOf(field('字号'),'4');
  await valueOf(field('颜色'),'#000000');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved = readFileSync(join(project,graphicsFixture));
  assert.ok(saved.length > before.length);
  assert.deepEqual(saved.subarray(0,before.length),before);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-39-graphics-ui-reopened.pdf'),saved);
  }
  await reopenSavedOffice(graphicsFixture,paper);
  await until(()=>evaluate(ui(layer)+'?.textContent.includes("Atlas native saved")'),'actual native inserted text reopens');
  await verifyPixels('Canvas after AST save and reopen');
  await shot('checklist-pdf-39-graphics-operator-atlas-reopened');
  await toggleMax(false);
  await openOffice(graphicsDiagnosticFixture,paper);
  const id = await activeDocument();
  const snap = (await host.runtime.dispatch('document.preview',{id,page:1})).content;
  assert.deepEqual(snap.pages[0].diagnostics.filter(item=>item.source==='pdf-content').map(item=>item.code),[
    'pdf-content.operand-type','pdf-content.operand-count','pdf-content.unsupported-operator',
  ]);
  const blue = await evaluate(`(() => {
    const page = ${ui(paper)};
    return [...page.getContext('2d').getImageData(Math.floor(page.width/4), Math.floor(page.height*.64), 1, 1).data];
  })()`);
  assert.ok(blue[2] > 235 && blue[0] < 20,'unknown compatible content does not halt the supported following paint');
  passed(...pdfGraphicsOperatorIds);
}
