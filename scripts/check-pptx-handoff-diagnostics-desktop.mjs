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
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { cases } from './pptx-handoff-diagnostic-samples.mjs';

export const diagnosticFixtures = [cases[0][1]];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const sample = key => 'External-' + key + '.pptx';

export function prepareHandoffDiagnostics(project) {
  for (const [key, , , , expected] of cases) {
    const bytes = readFileSync(join(process.env.MOKREW_PPTX_EXTERNAL_CONTROLS, key + '.pptx'));
    assert.equal(hash(bytes), expected, key + ' External control');
    writeFileSync(join(project, sample(key)), bytes, { flag: 'wx' });
  }
}

export async function checkHandoffDiagnostics({
  activeDocument, evaluate, hit, host, ui, until, shot, project, savedChecklistSamples, passed,
}) {
  const results = [];
  const open = name => hit('open ' + name + ' from file tree', '.file-row[aria-label=' + JSON.stringify(name) + ']');
  const comments = ['slide1.xml', '0 references, 1 relationships', '[rId5]', 'slide2.xml', '[rId4]'];
  // Separate identical comment notices so a previous message cannot satisfy this step.
  for (const [key, expected] of [
    ['P099', comments],
    ['P124', ['ppt/charts/_rels/chartEx1.xml.rels', 'external Target missing or empty', '[rId1]']],
    ['P144', comments],
    ['P115', ['slide103.xml', 'drawing35.xml', '52 relationships', '[rId5]']],
  ]) {
    const name = sample(key);
    const original = cases.find(([id]) => id === key)[4];
    const sha = () => hash(readFileSync(join(project, name)));
    assert.equal(sha(), original);
    await open(name);
    let message;
    await until(async () => {
      const texts = await evaluate(`['#notice', '.document-pane'].map(selector => {
        const node = document.querySelector(selector);
        return node && node.getClientRects().length ? node.innerText : '';
      })`);
      message = texts.find(text => expected.every(token => text.includes(token)));
      return Boolean(message);
    }, key + ' relationship error with source identifiers');
    const enabled = selector => evaluate('Boolean(' + ui(selector) + ')');
    assert.equal(await enabled('.document-pane .office-quick-actions button[aria-label="保存"]:not(:disabled)'), false);
    assert.equal(await enabled('.slide-surface'), false);
    assert.equal(await enabled('.presentation-recovery-dialog[open]'), false);
    assert.equal(sha(), original);
    await shot('pptx-handoff-error-' + key);
    results.push({ key, name, sha256: original, diagnostic: message, save: false, slide: false, repair: false });
  }
  const [, valid, count, validHash] = cases[0];
  // Sample the first painted slide, before AST queries and screenshot I/O
  // could hide a lingering error by exhausting its five-second timer.
  const previousMessage = await evaluate("document.querySelector('#notice')?.textContent");
  assert.match(previousMessage, /drawing35\.xml/);
  await evaluate(`(() => {
    const start = performance.now();
    window.__handoffFirstSlide = null;
    function inspect() {
      const slide = document.querySelector('.slide-surface[data-document-page="1"]');
      if (slide?.getClientRects().length) {
        const notice = document.querySelector('#notice');
        window.__handoffFirstSlide = { ms: performance.now()-start, message: notice?.textContent };
      } else if (performance.now()-start < 15000) requestAnimationFrame(inspect);
    }
    requestAnimationFrame(inspect);
  })()`);
  await open(valid);
  const surface = '.slide-surface[data-document-page="1"]';
  await until(() => evaluate('Boolean(' + ui(surface) + ')'), 'open intact original after rejecting External resaves');
  await until(() => evaluate('Boolean(window.__handoffFirstSlide)'), 'first painted slide after error');
  const firstFrame = await evaluate('window.__handoffFirstSlide');
  const id = await activeDocument();
  const overview = (await host.runtime.dispatch('document.preview', {
    id, view: 'pptx-agent-ast', selector: { scope: 'overview', detail: true },
  })).content.pptx;
  assert.equal(overview.slides.total, count);
  assert.equal(hash(readFileSync(join(project, valid))), validHash);
  for (const row of results) assert.equal(hash(readFileSync(join(project, row.name))), row.sha256);
  await shot('pptx-handoff-errors-valid-control');
  const start = performance.now();
  await until(() => evaluate("document.querySelector('#notice')?.textContent === ''"), 'previous failure notice cleared');
  const clearWaitMs = performance.now() - start;
  assert.equal(await activeDocument(), id);
  assert(await evaluate('Boolean(' + ui(surface) + ')'));
  assert.equal(hash(readFileSync(join(project, valid))), validHash);
  await shot('pptx-handoff-errors-cleared');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'handoff-diagnostics.json'), JSON.stringify({
    results, control: { file: valid, sha256: validHash, slides: count, clearWaitMs, firstFrame, noticeCleared: true },
  }, null, 2) + '\n');
  assert.equal(firstFrame.message, '', 'stale error covers the new PPTX reading controls');
  assert(firstFrame.ms < 5000, 'slow open cannot establish notice clearance before the original timeout');
  passed('P099 P115 P124 P144 reject External resaves and reopen a valid control');
}
