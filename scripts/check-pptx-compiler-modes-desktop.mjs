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
import { chmodSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const original = 'pptx-06-embedded-pictures-and-links.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const pieces = 'pptx-38-interleaved-dispatch.pptx';
const initialTitle = 'Embedded artwork and links';
const title = 'Embedded artwork verified in both compilation modes';
const surface = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const filename = mode => 'comparison-06-' + mode + '-compiler.pptx';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
export const pptxCompilerModeFixtures = [original, strict, pieces];

export async function checkPptxCompilerModesDesktop({ activeDocument, call, evaluate, hit, host, openOffice, passed,
  project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, tree, ui, until, waitForForm }) {
  const from = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
  const engine = 'growth.document.pptx/dist/engine/pptxRuntime/';
  const { createPptxDocumentSession } = await from(engine + 'session.js');
  const { compilePptxArchive } = await from(engine + 'compiler/package.js');
  const { readOoxmlArchive, writeOoxmlArchive } = await from('document/dist/opc/opc/package.js');
  const shots = savedChecklistSamples ?? join(project, 'compiler-evidence');
  mkdirSync(shots, { recursive: true });
  const bytes = readFileSync(join(project, original));
  const reference = createPptxDocumentSession(original, bytes);
  const archived = before => {
    const parts = new Map();
    const entries = readOoxmlArchive(before, {}, undefined, (part, data) => parts.set(part, data));
    return { entries, parts, sha256: hash(before) };
  };
  async function compare(native, source, expectedPart) {
    const ast = native.ast();
    const predecessor = archived(source);
    const full = compilePptxArchive(ast, predecessor.entries);
    const local = compilePptxArchive(ast, predecessor.entries, predecessor.entries, { incrementalFrom: source });
    assert.deepEqual(full.changedParts, [expectedPart]);
    assert.deepEqual(local.changedParts, full.changedParts);
    assert.equal(full.archiveMode, 'full');
    assert.deepEqual(full.reusedParts, []);
    assert.equal(local.archiveMode, 'incremental');
    assert.ok(local.reusedParts.length > 12);
    assert.ok(!local.reusedParts.includes(expectedPart));
    assert.notDeepEqual(local.bytes, full.bytes);
    assert.deepEqual(native.serialize({ archiveMode: 'incremental' }), local.bytes);
    const rewritten = archived(local.bytes);
    assert.deepEqual(rewritten.entries, readOoxmlArchive(full.bytes));
    for (const part of local.reusedParts) {
      assert.deepEqual(Buffer.from(rewritten.parts.get(part).payload), Buffer.from(predecessor.parts.get(part).payload), part);
    }
    const untouchedPicture = local.reusedParts.find(part => /\/media\/.+\.(png|jpg)$/iu.test(part));
    if (untouchedPicture) {
      const stale = new Map(predecessor.entries);
      const wrong = Buffer.from(stale.get(untouchedPicture));
      wrong[wrong.length - 1] ^= 1;
      stale.set(untouchedPicture, wrong);
      const independent = compilePptxArchive(ast, predecessor.entries, predecessor.entries,
        { incrementalFrom: writeOoxmlArchive(stale) });
      assert.ok(!independent.reusedParts.includes(untouchedPicture));
      assert.deepEqual(readOoxmlArchive(independent.bytes), rewritten.entries);
    }
    const complete = createPptxDocumentSession(original, full.bytes);
    const incremental = createPptxDocumentSession(original, local.bytes);
    try {
      assert.deepEqual(complete.preview().presentation, incremental.preview().presentation);
      const schemas = await Promise.all([complete.validateSchema({}), incremental.validateSchema({})]);
      const comparable = schemas.map(({ outputSnapshot, ...report }, index) => {
        assert.equal(outputSnapshot, [complete, incremental][index].preview().snapshot);
        return report;
      });
      assert.notEqual(schemas[0].outputSnapshot, schemas[1].outputSnapshot);
      assert.deepEqual(comparable[0], comparable[1]);
      const inherited = expectedPart === 'package/hall/inspection.xml';
      if (inherited) {
        const before = createPptxDocumentSession(pieces, source);
        try {
          const existing = await before.validateSchema({});
          assert.equal(existing.invalidParts, 1);
          assert.deepEqual(existing.issues.map(item => [item.sourcePart, item.relationshipId, item.target, item.code, item.origin]),
            [[expectedPart, 'invalidExampleUri', 'https://example.com/a%Q0', 'invalid-target-uri', 'inherited']]);
          assert.equal(schemas[0].invalidParts, existing.invalidParts);
          assert.deepEqual(schemas[0].issues, existing.issues);
          const rels = 'package/hall/_rels/inspection.xml.rels';
          assert.deepEqual(rewritten.entries.get(rels), predecessor.entries.get(rels));
        } finally { before.close(); }
      } else assert.equal(schemas[0].invalidParts, 0, JSON.stringify(schemas[0].issues?.slice(0, 3)));
      return { full, local, receipt: { changedParts: full.changedParts, reusedParts: local.reusedParts,
        inheritedIssues: schemas[0].issues, checkedParts: schemas[0].checkedParts, source: predecessor.sha256, full: hash(full.bytes), incremental: hash(local.bytes) } };
    } finally {
      complete.close();
      incremental.close();
    }
  }
  const editorMode = 'button.document-mode[aria-label="编辑"]';
  const native = '.document-ribbon:not([hidden])';
  const painted = async expected => {
    await until(() => evaluate(`(() => {
      const page = ${ui(surface)};
      return page?.textContent.includes(${JSON.stringify(expected)}) && Array.from(page.querySelectorAll('img'))
        .some(image => image.complete && image.naturalWidth > 0 && image.getBoundingClientRect().width > 10);
    })()`), 'paint the exact revised title and the original image on a fresh native canvas');
  };
  async function capture(mode) {
    await painted(title);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))');
    const clip = await evaluate(`(() => {
      const rect = ${ui(surface)}.getBoundingClientRect();
      return { x:Math.round(rect.x)+3,y:Math.round(rect.y)+3,
        width:Math.floor(rect.width)-6,height:Math.floor(rect.height)-6,scale:1 };
    })()`);
    const { data } = await call('Page.captureScreenshot', { format: 'png', clip, fromSurface: true });
    const png = Buffer.from(data, 'base64');
    writeFileSync(join(shots, 'pptx-06-' + mode + '-canvas.png'), png);
    const image = await loadImage(png);
    const canvas = createCanvas(image.width, image.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(image, 0, 0);
    return Buffer.from(pixels.getImageData(0, 0, image.width, image.height).data);
  }

  await resize(1540, 1020);
  await openOffice(original, surface);
  await painted(initialTitle);
  const id = await activeDocument();
  const state = () => host.runtime.dispatch('document.status', { id });
  const first = reference.ast().presentation.slides[0];
  const readDraft = () => host.runtime.dispatch('document.preview', {
    id, view: 'pptx-agent-ast', selector: { scope: 'slide', slideId: first.id },
  });
  const command = { kind: 'presentation.replaceText', slideId: first.id, search: initialTitle, replacement: title };
  await hit('enter the actual presentation editor', editorMode);
  await hit('use the Home ribbon', native + ' [role=tab][aria-label="开始"]');
  await hit('open the existing native Replace Text command', native + ' button[aria-label="替换文字"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replace] = form.querySelectorAll('input');
    search.value = ${JSON.stringify(initialTitle)};
    replace.value = ${JSON.stringify(title)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await painted(title);
  const pending = await state();
  assert.equal(pending.dirty, true);
  const pendingAst = (await readDraft()).content;
  assert.ok(pendingAst.pptx.shapes.items.some(shape => shape.text === title));
  assert.equal(pendingAst.revision, pending.astRevision);
  assert.deepEqual(readFileSync(join(project, original)), bytes);

  const denied = join(project, 'compiler-write-denied');
  mkdirSync(denied);
  const rejectedTarget = join(denied, 'interrupted-save.pptx');
  chmodSync(denied, 0o555);
  try {
    await assert.rejects(() => host.runtime.dispatch('document.save', { id, path: rejectedTarget }),
      error => error.code === 'EACCES' || error.code === 'EPERM' || /EACCES|EPERM/u.test(error.message));
    assert.deepEqual(readdirSync(denied), []);
    assert.deepEqual(readFileSync(join(project, original)), bytes);
    const status = await state();
    for (const key of ['astRevision', 'path', 'version', 'cursor', 'cleanCursor', 'dirty', 'canUndo']) {
      assert.equal(status[key], pending[key], key);
    }
    assert.deepEqual((await readDraft()).content, pendingAst);
    await painted(title);
    await shot('checklist-pptx-06-atomic-write-failed-draft-still-rendered');
  } finally {
    chmodSync(denied, 0o755);
  }

  reference.apply(command);
  const result = await compare(reference, bytes, first.partPath);
  reference.close();
  try { await saveDocument() }
  catch (error) {
    const current = await state();
    const diagnostic = await evaluate(`({
      activity: document.querySelector('.slide-activity-status')?.textContent,
      notice: document.querySelector('#notice')?.textContent,
      dirtyTab: Boolean(document.querySelector('.tab[data-active=true] .tab-dirty:not([hidden])')),
      surface: document.querySelector('.slide-surface[data-document-page="1"]')?.dataset.documentRevision,
      active: document.activeElement?.tagName,
    })`);
    throw new Error(JSON.stringify({ revisionBeforeDeniedWrite:pending.revision, actual:current.revision,
      dirty:current.dirty, ...diagnostic }),{cause:error});
  }
  // The production save path should emit precisely the reuse-enabled archive.
  const saved = readFileSync(join(project, original));
  assert.equal(hash(saved), hash(result.local.bytes));
  assert.deepEqual(readOoxmlArchive(saved), readOoxmlArchive(result.full.bytes));
  await reopenSavedOffice(original, surface);
  await painted(title);
  passed('PPTX-V510');
  await toggleMax(false);

  const receipts = { [original]: result.receipt };
  for (const [name, label] of [[strict, 'Strict channel survey'], [pieces, 'Dock transfer inspection']]) {
    const previous = readFileSync(join(project, name));
    const document = createPptxDocumentSession(name, previous);
    try {
      const slide = document.ast().presentation.slides[0];
      assert.equal(document.apply({ kind: command.kind, slideId: slide.id, search: label, replacement: label + ' approved' }).changed, true);
      receipts[name] = (await compare(document, previous, slide.partPath)).receipt;
    } finally { document.close(); }
  }

  for (const [mode, value] of [['full', result.full], ['incremental', result.local]]) {
    writeFileSync(join(project, filename(mode)), value.bytes);
    writeFileSync(join(shots, filename(mode)), value.bytes);
  }
  await evaluate(`document.querySelector('.file-panel .file-list').dispatchEvent(new KeyboardEvent('keydown',
    { key:'ContextMenu', bubbles:true }))`);
  await hit('refresh the actual workspace file tree', '[role=menuitem][aria-label="刷新"]');
  const pixels = [];
  for (const mode of ['full', 'incremental']) {
    await openOffice(filename(mode), surface);
    pixels.push(await capture(mode));
    await toggleMax(false);
  }
  assert.deepEqual(pixels[0], pixels[1], 'same edited AST produces identical rendered pixels on fresh desktop opens');
  writeFileSync(join(shots, 'pptx-06-compiler-modes-evidence.json'), JSON.stringify({
    receipts, exactPixels: hash(pixels[0]), failedWrite: { directoryEntries: [], astRevision: pending.astRevision },
  }, null, 2) + '\n');
  passed('PPTX-C007');
}
