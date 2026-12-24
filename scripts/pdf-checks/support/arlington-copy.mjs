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
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { installed } from '../../document-check.mjs';
import { checkedEdit } from './history.mjs';
import { canvas, environmentBonds, paintPage } from './raster.mjs';
import { compile, engine, fixtures, out, parse, sample, sha } from './runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { countPdfSignatures } = await engine('editing/pdfSignatureEditingPolicy');
const { isPdfRef, objectKey } = await installed('document/dist/pdf/syntax/pdfValues.js');
const { create } = await installed('growth.document.pdf/dist/format.js');
const { createCanvas, DOMMatrix, Image, loadImage } = canvas;
const sheetSize = 900;

function ink(surface) {
  const { width, height } = surface;
  const rgba = surface.getContext('2d').getImageData(0, 0, width, height).data;
  let painted = 0;
  for (let i = 0; i < rgba.length; i += 4) {
    if (rgba[i + 3] > 16 && Math.min(rgba[i], rgba[i + 1], rgba[i + 2]) < 242) painted++;
  }
  return { width, height, painted };
}

async function pages(path, ast) {
  const marks = [];
  for (const { pageNumber, mediaBox, cropBox } of ast.pages) {
    const [x1, y1, x2, y2] = cropBox ?? mediaBox;
    const scale = Math.min(1, sheetSize / Math.max(x2 - x1, y2 - y1));
    const { canvas, page } = await paintPage(path, ast, pageNumber, scale);
    assert.equal(page.pageNumber, marks.length + 1);
    assert.ok(Number.isFinite(page.width) && page.width > 0 && Number.isFinite(page.height) && page.height > 0);
    const native = { ...ink(canvas), sha256: sha(canvas.toBuffer('image/png')) };
    const bytes = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', [
      '-cropbox', '-scale-to', String(sheetSize), '-f', String(pageNumber), '-l', String(pageNumber), '-singlefile', '-png', path,
    ], { maxBuffer: 32 * 1024 * 1024, timeout: 12000, stdio: 'pipe' });
    const image = await loadImage(bytes);
    const surface = createCanvas(image.width, image.height);
    surface.getContext('2d').drawImage(image, 0, 0);
    const reference = { ...ink(surface), sha256: sha(bytes) };
    assert.ok(Math.min(native.painted, reference.painted) >= 8 || Math.max(native.painted, reference.painted) <= 80,
      'Only one renderer paints visible material on page ' + pageNumber);
    marks.push({ pageNumber, native, reference });
  }
  return marks;
}

function hybridHistory(before, after) {
  const records = [];
  for (const table of before.xref.sections) {
    const { XRefStm: offset } = table.trailer.entries;
    if (table.kind !== 'table' || !Number.isSafeInteger(offset)) continue;
    const stream = before.xref.sections.find(s => s.kind === 'stream' && s.startOffset === offset &&
      s.source.kind === 'hybrid-reference' && s.source.tableOffset === table.startOffset);
    assert.ok(stream, 'Missing companion xref stream');
    const prior = after.xref.revisions.find(r => r.startOffset === table.startOffset);
    const section = location => prior.sections.find(s => s.startOffset === location);
    assert.deepEqual(section(table.startOffset).trailer, table.trailer);
    assert.deepEqual(section(offset).entries, stream.entries);
    if (table.startOffset === before.xref.revisions[0].startOffset) {
      const next = after.xref.revisions.find(r => r.previousOffset === table.startOffset);
      assert.ok(next, 'The new revision must still reach the hybrid xref table');
      records.push({ path: 'trailer/XRefStm', offset: table.startOffset, streamOffset: offset, newRevision: next.startOffset });
    }
  }
  return records;
}

function verifyGraph(before, after, ModDate) {
  const a = before.model, b = after.model, info = a.trailer.entries.Info;
  const excluded = isPdfRef(info) ? objectKey(info.objectNumber, info.generationNumber) : undefined;
  const linear = before.source.linearization, retired = new Set();
  if (linear?.status === 'valid') {
    assert.equal(after.source.linearization, undefined);
    const hints = new Set(linear.hints.streams.map(stream => stream.offset));
    for (const [key, origin] of a.objectSources) {
      if (key !== linear.parameterRef.replace(':', ' ') && !hints.has(origin.offset)) continue;
      const next = objectKey(origin.objectNumber, Math.min(origin.generationNumber + 1, 65535));
      assert.equal(b.xref.entries.get(next)?.kind, 'free');
      assert.ok(!b.objects.has(key) && !a.objectReferences.incoming.has(key));
      retired.add(key);
    }
    assert.equal(retired.size, 1 + hints.size);
  }
  let initialView;
  if (linear?.status === 'valid' && linear.firstPage.index > 0) {
    const action = a.resolve(a.catalog.entries.OpenAction);
    if (Array.isArray(action)) {
      assert.deepEqual(action[0], before.pages[linear.firstPage.index].pageRef);
      assert.deepEqual(b.resolve(b.catalog.entries.OpenAction), action);
      initialView = { page: linear.firstPage.index + 1, action };
    }
  }
  let preserved = 0;
  for (const [key, object] of before.objectNodes) {
    if (key === excluded || retired.has(key)) continue;
    assert.deepEqual(after.objectNodes.get(key)?.value, object.value, 'Original object ' + key);
    preserved++;
  }
  assert.deepEqual(b.resolve(b.trailer.entries.Info)?.entries, { ...a.resolve(info)?.entries, ModDate });
  assert.equal(a.header.version, b.header.version);
  assert.deepEqual(a.catalog.entries.Version, b.catalog.entries.Version);
  assert.deepEqual(a.catalog.entries.Extensions, b.catalog.entries.Extensions);
  assert.deepEqual(before.pages.map(page => page.pageRef), after.pages.map(page => page.pageRef));
  return { preserved, initialView, retired: [...retired].map(key => key.replace(' ', ':')), hybrid: hybridHistory(a, b) };
}

async function unchanged(id, name, bytes) {
  const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, {});
  try {
    await driver.open({ id, name, bytes, history: [], cursor: 0, cleanCursor: 0 });
    try {
      const saved = Buffer.from(await driver.serialize(id, true));
      assert.deepEqual(saved, bytes);
      return saved;
    } finally { await driver.close(id) }
  } finally { await driver.release() }
}

export async function checkCopy(source, readOnly = false) {
  const { name, file, path = join(fixtures, file) } = source;
  if (basename(name) === 'comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf') {
    return { name, status: 'unverified', phase: 'license', reason: 'The published sample must remain unchanged' };
  }
  const bytes = file ? sample(file) : readFileSync(path), sourceSha256 = sha(bytes);
  if (source.sha256) assert.equal(sourceSha256, source.sha256);
  const before = parse(bytes, { repairPageTree: false });
  assert.ok(before.pages.length > 0);
  const signatures = countPdfSignatures(before.model);
  const sourceRender = await pages(path, before);
  const info = before.model.resolve(before.model.trailer.entries.Info);
  const first = 'D:20261203000000Z';
  const ModDate = info?.entries.ModDate === first ? 'D:20261203000001Z' : first;
  let saved;
  if (readOnly || signatures) {
    saved = await unchanged(sourceSha256, basename(name), bytes);
  } else {
    const doc = open(path, bytes, { environmentBonds });
    try {
      const edited = checkedEdit(doc, { operation: 'setMetadata', values: { ModDate } });
      saved = Buffer.from(doc.serialize());
      assert.deepEqual(compile(edited), saved);
    } finally { doc.close() }
    assert.ok(saved.length > bytes.length);
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  }
  const reopenedSha256 = sha(saved);
  const copy = join('copies', reopenedSha256 + '.pdf');
  mkdirSync(join(out, 'copies'), { recursive: true });
  const destination = join(out, copy);
  writeFileSync(destination, saved);
  const reloaded = readFileSync(destination);
  assert.equal(sha(reloaded), reopenedSha256);
  const after = parse(reloaded, { repairPageTree: false });
  assert.deepEqual(compile(after), reloaded);
  const graph = readOnly || signatures
    ? { preserved: after.objectNodes.size, retired: [], hybrid: [] }
    : verifyGraph(before, after, ModDate);
  const reopenedRender = await pages(destination, after);
  assert.deepEqual(reopenedRender, sourceRender);
  assert.deepEqual(readFileSync(path), bytes);
  return { name, sourceSha256, reopenedSha256, copy, signatures, pages: after.pages.length,
    behavior: readOnly || signatures ? 'read-only' : 'metadata', ...graph,
    linearization: { before: before.source.linearization?.status, after: after.source.linearization?.status },
    sourceRender, reopenedRender, status: 'verified' };
}
