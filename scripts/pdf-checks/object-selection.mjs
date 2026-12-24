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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import * as paths from '../pdf-path-hit-fixture.mjs';
import * as objects from '../pdf-object-picks-fixture.mjs';
import { compareFileEdit } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { engine, fixtures, parse, sample, save } from './support/runtime.mjs';

const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { readPdfAstContentStream: content } = await engine('document/pdfDocumentAst');
const { pdfRef: ref } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { pdfPathAt, pdfPathShapes } = await installed('growth.document.pdf/dist/ui/pdf-path-hit.js');
const { containingPdfObjects, nextPdfObject, pdfObjectPicks, updatePdfObjectSelection } =
  await installed('growth.document.pdf/dist/ui/pdf-object-picks.js');

function selection(label, file, build, testSelection) {
  test(label, async t => {
    const original = globalThis.Path2D;
    globalThis.Path2D = canvas.Path2D;
    t.after(() => {
      if (original === undefined) delete globalThis.Path2D;
      else globalThis.Path2D = original;
    });
    const input = sample(file), path = join(fixtures, file);
    assert.deepEqual(input, build());
    async function page(ast) {
      const source = reader(file, ast, { environmentBonds });
      const url = (_, id) => 'echo-resource:' + id;
      assert.equal((await source.createPreviewSnapshot(url)).pages[0].pathHits, undefined);
      const view = await source.createPreviewSnapshot(url, { textHitGeometry: true });
      assert.deepEqual(view.astRevision, { documentId: ast.documentId, revision: ast.revision });
      return view.pages[0];
    }
    let inspectSaved;
    const result = await compareFileEdit({ file, label, input, path,
      async edit(doc, frame) {
        inspectSaved = testSelection(doc, await page(doc.ast()), frame);
      },
    });
    const reopened = parse(readFileSync(result.output));
    inspectSaved(reopened, await page(reopened), result);
  });
}

function checkPoint(frame, { width, height }, x, y, color, opaque) {
  for (const image of [frame.native, frame.reference]) {
    assert.deepEqual([image.width, image.height], [width, height]);
    const pixel = [...image.getContext('2d').getImageData(x, height - y, 1, 1).data];
    const alpha = pixel[3] / 255;
    if (opaque) assert.equal(alpha, 1);
    assert.ok(color.every((value, i) => Math.abs(pixel[i] * alpha + 255 * (1 - alpha) - value) < (opaque ? 9 : 8)),
      JSON.stringify({ x, y, color, pixel }));
  }
}

function hitSources(ast, page, frame) {
  assert.equal(page.pathHits.length, 3);
  const shapes = pdfPathShapes(page.pathHits), hits = [];
  for (const { x, y, color, operator } of paths.targets) {
    checkPoint(frame, paths, x, y, color, true);
    const hit = pdfPathAt(frame.native.getContext('2d'), shapes, x, y, 1);
    if (!operator) {
      assert.equal(hit, undefined, JSON.stringify({ x, y }));
      continue;
    }
    const { nodes } = content(ast, ref(hit.streamObjectNumber));
    const start = nodes[hit.startOperatorIndex], paint = nodes[hit.operatorIndex];
    assert.equal(start.operator, 'm');
    assert.equal(paint.operator, operator);
    assert.equal(hit.start, start.sourceSpan.start);
    assert.equal(hit.end, paint.sourceSpan.end);
    hits.push(hit);
  }
  assert.deepEqual(hits.map(hit => hit.streamObjectNumber), [4, 4, 5]);
  return hits;
}

selection('path-selection', paths.pathHitFixture, paths.buildPathHitFixture, (doc, page, frame) => {
  const ast = doc.ast(), before = hitSources(ast, page, frame), [target] = before;
  const tag = target => ({ operation: 'tagContent', role: 'Artifact', pageNumber: 1, target });
  assert.throws(() => doc.apply(tag({ ...target, startOperatorIndex: target.startOperatorIndex - 1 })),
    /contiguous, editable path/u);
  assert.strictEqual(doc.ast(), ast);
  checkedEdit(doc, tag(target));
  return (saved, current, { after }) => {
    const hits = hitSources(saved, current, after);
    assert.deepEqual(after.rendered, frame.rendered);
    assert.deepEqual(after.model.resolve(ref(5)), frame.model.resolve(ref(5)));
    assert.ok(current.markedContent.some(item => item.artifact && item.properties.Type === '/Layout'));
    const { nodes } = content(saved, ref(4));
    assert.equal(nodes[target.startOperatorIndex].operator, 'BDC');
    assert.equal(nodes[target.operatorIndex + 1].operator, 'f*');
    assert.equal(nodes[target.operatorIndex + 2].operator, 'EMC');
    save('path-targets', { before, after: hits });
  };
});

const kinds = items => items.map(item => item.kind);
function candidates(page) {
  return pdfObjectPicks(page, pdfPathShapes([...page.pathHits, ...(page.formHits ?? [])]), objects.width, objects.height);
}

selection('object-selection', objects.objectPickFixture, objects.buildObjectPickFixture, (doc, page, frame) => {
  for (const [x, y, color] of Object.values(objects.picks)) checkPoint(frame, objects, x, y, color, false);
  const items = candidates(page);
  assert.deepEqual(kinds(items), ['path', 'form', 'image', 'path']);
  const region = containingPdfObjects(items, [23, 162, 363, 257]);
  assert.deepEqual(kinds(region), ['path', 'form', 'image']);
  const image = region.at(-1), reduced = updatePdfObjectSelection(region, [image], true);
  assert.deepEqual(kinds(reduced), ['path', 'form']);
  assert.deepEqual(updatePdfObjectSelection(reduced, [image], true), region);
  const form = nextPdfObject(items, [image], -1);
  assert.equal(form.kind, 'form');
  assert.strictEqual(nextPdfObject(items, [items[0]], -1), items.at(-1));
  checkedEdit(doc, { operation: 'deleteFormInstance', pageNumber: 1, target: form.value });
  return (_saved, current, { after }) => {
    for (const [kind, [x, y, color]] of Object.entries(objects.picks)) {
      checkPoint(after, objects, x, y, kind === 'form' ? [255, 255, 255] : color, false);
    }
    const remaining = candidates(current);
    assert.deepEqual(kinds(remaining), ['path', 'image', 'path']);
    save('object-targets', { before: kinds(items), region: kinds(region), after: kinds(remaining) });
  };
});
