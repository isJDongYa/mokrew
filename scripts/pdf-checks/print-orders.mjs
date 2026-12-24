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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { packageFile } from '../document-check.mjs';
import { comparePage } from './support/compare-render.mjs';
import { printOrder } from './support/print-orders.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { pdfDocumentPartIndex } = await engine('document/pdfDocumentPartStructure');
const qpdf = packageFile('sand.process/qpdf/bin/qpdf');
const dir = 'arlington-authored-cip4';
const issuer = metadata => metadata.CIP4_Root.CIP4_Metadata.CIP4_Creator;

async function generate(folder, book, URL, output) {
  const name = book.filename, file = folder + '/' + name, stem = name.slice(0, -4);
  assert.match(name, /^harbour-[a-z-]+\.pdf$/u);
  const input = sample(file), original = parse(input);
  assert.equal(sha(input), book.sha256);
  const first = pdfDocumentPartIndex(original.model).snapshot;
  const printer = issuer(first.nodes[0].metadata).replace(/ synthetic prepress specimens$/u, '');
  // Reconstruct the historical proof exactly before changing the producer on the new run.
  assert.deepEqual(printOrder(book, URL, printer), input);
  const next = printOrder(book, URL);
  const path = join(output, name);
  writeFileSync(path, next);
  execFileSync(qpdf, ['--check', path], { timeout: 10000 });
  const tree = parse(readFileSync(path));
  assert.deepEqual(compile(tree), next);
  assert.equal(tree.source.effectiveVersion, '2.0');
  assert.equal(tree.pages.length, book.pageTitles.length);
  const parts = pdfDocumentPartIndex(tree.model).snapshot;
  assert.equal(issuer(parts.nodes[0].metadata), 'mokrew synthetic prepress specimens');
  assert.deepEqual(parts.issues, []);
  assert.deepEqual(parts.pageLinks, first.pageLinks);
  // Assembly links also reach the owning job through their parent chain.
  const adjusted = structuredClone(first.nodes);
  function updateIssuer(node) {
    if (!node || typeof node !== 'object') return;
    if ('CIP4_Creator' in node) {
      assert.equal(node.CIP4_Creator, printer + ' synthetic prepress specimens');
      node.CIP4_Creator = 'mokrew synthetic prepress specimens';
    }
    for (const value of Object.values(node)) updateIssuer(value);
  }
  updateIssuer(adjusted);
  assert.deepEqual(parts.nodes, adjusted);
  const pages = [];
  for (const [i, title] of book.pageTitles.entries()) {
    const page = i + 1;
    const before = await comparePage(join(fixtures, file), original, stem + '-' + page + '-original', undefined, page);
    const after = await comparePage(path, tree, stem + '-' + page + '-generated', undefined, page);
    assert.ok(after.page.textItems.some(item => item.text === title));
    const insert = !!book.assembly && page === 2;
    if (insert) assert.deepEqual(after.rendered, before.rendered);
    else assert.ok(after.page.textItems.some(item => item.text === 'mokrew production proof'));
    for (const mode of ['native', 'reference']) {
      const aboveFooter = surface => surface.getContext('2d').getImageData(0, 0, surface.width, surface.height - 42).data;
      assert.deepEqual(aboveFooter(after[mode]), aboveFooter(before[mode]));
    }
    pages.push({ page, title, archived: before.rendered, generated: after.rendered });
  }
  assert.deepEqual(readFileSync(join(fixtures, file)), input);
  save(stem, { file, archive: sha(input), generated: sha(next), pages });
  return { ...book, sha256: sha(next) };
}

for (const [folder, count] of [[dir, 3], [dir + '-assembly', 4]]) {
  test('Generate print orders and a fresh manifest for ' + folder, async () => {
    const { books, sources } = JSON.parse(sample(folder + '/fixture-source.json'));
    assert.equal(books.length, count);
    const output = join(out, '__echoink_document_fixtures__', 'pdf', folder);
    mkdirSync(output, { recursive: true });
    const generated = [];
    for (const book of books) generated.push(await generate(folder, book, sources[1], output));
    writeFileSync(join(output, 'fixture-source.json'), JSON.stringify({ sources, books: generated }, null, 2) + '\n');
  });
}
