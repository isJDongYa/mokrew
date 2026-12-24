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
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixture = 'pptx-06-embedded-pictures-and-links.pptx';
const originalTarget = 'https://example.com/';
const target = 'https://example.org/frozen-pptx-verification?app=Mokrew&kind=shape';
const tooltip = 'Open the frozen shape action';
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
export const pptxShapeLinkFixtures = [fixture];

export async function checkPptxShapeLinkDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, waitForForm } = context;
  const file = join(project, fixture);
  const sourceBytes = readFileSync(file);
  const part = 'ppt/slides/slide1.xml';
  const relationships = 'ppt/slides/_rels/slide1.xml.rels';
  const action = async () => {
    const id = await activeDocument();
    const { content } = await host.runtime.dispatch('document.preview', { id });
    const elements = content.presentation.slides[0].elements;
    return { added: elements.find(shape => shape.id === '2').clickAction, sibling: elements.find(shape => shape.id === '6').clickAction };
  };

  await resize(1540, 950);
  await openOffice(fixture, page);
  const original = await action();
  assert.equal(original.added, undefined);
  assert.equal(original.sibling.target, originalTarget);
  await hit('edit the source presentation', '.document-mode[aria-label="编辑"]');
  const shape = page + ' [data-slide-shape="2"]';
  await until(() => evaluate('Boolean(' + ui(shape) + ')'), 'the linked shape appears in edit mode');
  await mouseClick(shape);
  await hit('show native drawing actions', '.document-ribbon:not([hidden]) [role=tab][data-office-tab="shape"]');
  await hit('open the selected shape’s hyperlink dialog', '.document-ribbon:not([hidden]) button[aria-label="对象超链接"]:not(:disabled)');
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    form.querySelector('input[aria-label="对象的网址或本机文件"]').value = ${JSON.stringify(target)};
    form.querySelector('input[aria-label="屏幕提示"]').value = ${JSON.stringify(tooltip)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  const edited = await until(async () => {
    const value = await action();
    return value.added?.target === target && value.added.tooltip === tooltip ? value : undefined;
  }, 'show the changed native external action without saving');
  assert.deepEqual(readFileSync(file), sourceBytes);
  await saveDocument();

  const bytes = readFileSync(file);
  const source = unzipSync(sourceBytes);
  const saved = unzipSync(bytes);
  assert.deepEqual(Object.keys(source).sort(), Object.keys(saved).sort());
  const changed = Object.keys(source).filter(name => !Buffer.from(source[name]).equals(saved[name])).sort();
  assert.deepEqual(changed, [relationships, part].sort());
  assert.match(Buffer.from(saved[part]).toString(), /Open the frozen shape action/u);
  const rels = Buffer.from(saved[relationships]).toString();
  assert.ok(rels.includes(target.replace('&', '&amp;')));
  assert.ok(rels.includes(originalTarget));

  await reopenSavedOffice(fixture, page);
  const cold = await action();
  assert.equal(cold.added.kind, 'external');
  assert.equal(cold.added.target, edited.added.target);
  assert.equal(cold.added.tooltip, edited.added.tooltip);
  assert.ok(cold.added.relationshipId && cold.added.relationshipId !== cold.sibling.relationshipId);
  assert.ok(rels.includes('Id="' + cold.added.relationshipId + '"'));
  assert.deepEqual(cold.sibling, original.sibling);
  const link = page + ' .office-slide-link[role=link][title=' + JSON.stringify(tooltip) + ']';
  await until(() => evaluate('Boolean(' + ui(link) + ')'), 'show the link and screen tip read from the cold file');
  await evaluate(`${ui(link)}.scrollIntoView({ block: 'center', inline: 'center', behavior: 'instant' })`);
  await until(() => evaluate(`(() => {
    const node = ${ui(link)}, bounds = node.getBoundingClientRect();
    return node.contains(document.elementFromPoint(bounds.x + bounds.width/2, bounds.y + bounds.height/2));
  })()`), 'bring the saved shape link into the visible canvas');
  // Record the call after a trusted click without starting a browser or making a request.
  await evaluate(`(() => {
    window.pptxExternalAudit = [];
    window.pptxOriginalOpen = window.open;
    document.addEventListener('click', event => {
      if (event.target.closest('.office-slide-link')) window.pptxExternalAudit.push({ trusted: event.isTrusted });
    }, { capture: true, once: true });
    window.open = (...args) => { window.pptxExternalAudit.push({ args }); };
  })()`);
  try {
    await mouseClick(link);
  } finally {
    await evaluate('window.open = window.pptxOriginalOpen; delete window.pptxOriginalOpen');
  }
  const dispatch = await evaluate('window.pptxExternalAudit');
  assert.deepEqual(dispatch, [{ trusted: true }, { args: [target, '_blank', 'noopener,noreferrer'] }]);
  await shot('checklist-pptx-e303-cold-external-shape-link');

  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  for (const packageBytes of [sourceBytes, bytes]) {
    const standalone = createPptxDocumentSession(file, packageBytes);
    try { assert.equal((await standalone.validateSchema({})).invalidParts, 0); }
    finally { standalone.close(); }
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-06-external-action-desktop-reopened.pptx'), bytes);
    writeFileSync(join(savedChecklistSamples, 'external-action-proof.json'), JSON.stringify({ changed, edited, cold, dispatch }, null, 2) + '\n');
  }
  passed('PPTX-E303');
  await toggleMax(false);
}
