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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { checkedEdit } from './history.mjs';
import { canvas, environmentBonds, paintPage } from './raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');

export async function comparePage(path, ast, stage, equivalent = file => file, number = 1, inspectImage) {
  const { canvas: native, page } = await paintPage(path, ast, number, 1, environmentBonds, inspectImage);
  const png = native.toBuffer('image/png');
  const external = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-f', String(number), '-l', String(number), '-singlefile', '-png', equivalent(path, ast.model, stage)],
    { maxBuffer: 32 * 1024 * 1024, timeout: 30000 });
  const image = await canvas.loadImage(external);
  const reference = canvas.createCanvas(image.width, image.height);
  reference.getContext('2d').drawImage(image, 0, 0);
  writeFileSync(join(out, stage + '-native.png'), png);
  writeFileSync(join(out, stage + '-poppler.png'), external);
  return { native, reference, page, model: ast.model, rendered: { native: sha(png), reference: sha(external) } };
}

// Only the independent comparison may substitute an equivalent encoding.
// The editor always starts with the original bytes and a live AST.
export async function compareEdit(file, label, command, equivalent) {
  return compareFileEdit({ file, label, path: join(fixtures, file), input: sample(file), equivalent,
    edit(doc, before) {
      const edits = command(before);
      for (const action of Array.isArray(edits) ? edits : [edits]) checkedEdit(doc, action);
    },
  });
}

export async function compareFileEdit({ file, path, input, label, edit, equivalent, inspectImage }) {
  const doc = open(path, input, { environmentBonds });
  let before, bytes;
  try {
    before = await comparePage(path, doc.ast(), label + '-input', equivalent, 1, inspectImage);
    const original = doc.ast();
    await edit(doc, before);
    const edited = doc.ast();
    assert.notStrictEqual(edited, original);
    bytes = Buffer.from(doc.serialize());
    assert.deepEqual(bytes, Buffer.from(compile(edited)));
  } finally { doc.close() }
  assert.deepEqual(bytes.subarray(0, input.length), input);
  const output = join(out, label + '-saved.pdf');
  writeFileSync(output, bytes);
  const saved = readFileSync(output);
  const reopened = parse(saved);
  assert.deepEqual(Buffer.from(compile(reopened)), bytes);
  const after = await comparePage(output, reopened, label + '-saved', equivalent, 1, inspectImage);
  assert.deepEqual(readFileSync(path), input);
  save(label + '-render', { file, source: sha(input), result: sha(saved), before: before.rendered, after: after.rendered });
  return { before, after, output };
}
