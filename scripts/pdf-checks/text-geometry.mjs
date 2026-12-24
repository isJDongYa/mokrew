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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { compareFileEdit } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { environmentBonds, raster } from './support/raster.mjs';
import { engine, fixtures, out, read, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const report = 'pdf-01-operations-report.pdf', entry = 'Record NB-001', heading = 'Operations report';
const near = (a, b) => assert.ok(Math.abs(a - b) < .0001, JSON.stringify({ a, b }));
const width = block => block.bounds[2] - block.bounds[0];
const geometry = ({ target }, change) => ({ operation: 'setTextBlockGeometry', pageNumber: 1, target, ...change });
const style = ({ target, text }, color, end = text.length) =>
  ({ operation: 'setTextStyle', pageNumber: 1, target, start: 0, end, style: { color } });
const operation = (doc, block) => read(doc.ast(), { scope: 'node', nodeId: block.target.nodeId }).node;
const collision = kind => error => error.code === 'PDF_TEXT_COLLISION' && error.conflict.obstacle.kind === kind;

async function project(doc, prefix) {
  const ast = doc.ast(), source = reader('geometry.pdf', ast, { environmentBonds });
  const view = await source.createPreviewSnapshot((_, id) => 'echo-resource:' + id, { textHitGeometry: true, pageLimit: 1 });
  assert.deepEqual(view.astRevision, { documentId: ast.documentId, revision: ast.revision });
  const page = view.pages[0];
  function find(start) {
    const block = page.textBlocks.find(item => item.text.startsWith(start));
    assert.ok(block, start);
    return block;
  }
  const block = find(prefix);
  return { page, block, find, runs: page.textItems.filter(row => row.textBlockId === block.id) };
}

function geometryTest(label, file, prefix, change) {
  test(label, async t => {
    let draft, edited, inspect, savedPrefix;
    const { after, output } = await compareFileEdit({ file, label, path: join(fixtures, file), input: sample(file),
      async edit(doc, before) {
        const initial = doc.ast(), source = await project(doc, prefix);
        const result = change(doc, source);
        inspect = result.inspect;
        savedPrefix = result.prefix ?? prefix;
        assert.equal(doc.cursor, 1);
        const changed = doc.ast();
        edited = await project(doc, savedPrefix);
        result.draft(edited);
        draft = await raster(file, changed, 1, 1);
        assert.notEqual(sha(draft), before.rendered.native);
        writeFileSync(join(out, label + '-draft.png'), draft);
        assert.equal(doc.undo(), true);
        assert.strictEqual(doc.ast(), initial);
        assert.deepEqual((await project(doc, prefix)).block.bounds, source.block.bounds);
        assert.equal(doc.redo(), true);
        assert.strictEqual(doc.ast(), changed);
      },
    });
    assert.equal(after.rendered.native, sha(draft));
    const reopened = open(output, readFileSync(output), { environmentBonds });
    t.after(() => reopened.close());
    const fresh = await project(reopened, savedPrefix);
    assert.equal(fresh.block.text, edited.block.text);
    fresh.block.bounds.forEach((n, i) => near(n, edited.block.bounds[i]));
    assert.deepEqual(await raster(output, reopened.ast(), 1, 1), draft);
    save(label + '-geometry', { file, text: fresh.block.text, live: edited.block.bounds, saved: fresh.block.bounds,
      runs: fresh.runs.map(row => [row.text, row.textBlockStart, row.textBlockEnd]), rendered: after.rendered });
    if (inspect) await inspect(reopened, fresh);
  });
}

geometryTest('move-and-reflow', report, entry, (doc, { block, find }) => {
  assert.equal(block.canMove, true);
  assert.equal(block.canResize, true);
  const { documentId, nodeId, revision, ...position } = block.target;
  assert.throws(() => doc.apply(geometry({ target: position }, { dx: 1 })), /current PDF AST/u);
  const nextWidth = width(block) * .58;
  const result = doc.apply(geometry(block, { dx: 45, dy: -87, width: nextWidth }));
  assert.equal(result.changed, true);
  assert.ok(result.changedNodeIds.includes(nodeId));
  assert.throws(() => doc.apply(geometry(block, { dx: 1 })), /stale/u);
  return {
    draft({ block: moved, runs, find: current }) {
      assert.equal(moved.text, block.text);
      assert.equal(moved.target.nodeId, nodeId);
      near(moved.bounds[0], block.bounds[0] + 45);
      near(moved.bounds[3], block.bounds[3] - 87);
      near(width(moved), nextWidth);
      assert.ok(runs.length >= 2);
      assert.equal(new Set(runs.map(run => run.fontName)).size, 1);
      assert.ok(runs[0].y > runs.at(-1).y);
      assert.deepEqual(current(heading).bounds, find(heading).bounds);
      assert.equal(current(heading).target.nodeId, find(heading).target.nodeId);
    },
    async inspect(doc, { block }) {
      assert.equal(doc.apply(geometry(block, { width: nextWidth })).changed, false);
      checkedEdit(doc, geometry(block, { width: 400 }));
      assert.equal((await project(doc, entry)).runs.length, 1);
    },
  };
});

geometryTest('move-rotated', 'pdf-27-rotated-text-and-native-ocr-redaction.pdf', 'LEFT SPACED',
  (doc, { page, block, find }) => {
    assert.equal(page.rotation, 90);
    assert.equal(block.canMove, true);
    assert.equal(block.canResize, false);
    const quote = operation(doc, block);
    assert.equal(quote.operator, '"');
    assert.throws(() => doc.apply(geometry(block, { width: 120 })), /重排/u);
    assert.equal(doc.cursor, 0);
    checkedEdit(doc, geometry(block, { dx: -24, dy: 36 }));
    return {
      draft({ block: moved, find: current }) {
        assert.equal(operation(doc, moved).operator, quote.operator);
        assert.deepEqual(operation(doc, moved).operands, quote.operands);
        assert.equal(moved.target.nodeId, block.target.nodeId);
        assert.deepEqual(current('LEFT QUOTE').bounds, find('LEFT QUOTE').bounds);
        moved.bounds.forEach((n, i) => near(n, block.bounds[i] + (i % 2 ? 36 : -24)));
      },
    };
  });

geometryTest('blank-line-offsets', report, entry, (doc, { block }) => {
  const text = '\nAlpha one\n\nAlpha one\n', prefix = '\nAlpha one';
  assert.equal(block.canEditText, true);
  const initial = doc.ast();
  assert.throws(() => doc.apply(geometry(block, { text })), collision('相邻文字'));
  assert.strictEqual(doc.ast(), initial);
  checkedEdit(doc, geometry(block, { text, dy: -102 }));
  const ranges = runs => runs.map(row => [row.text, row.textBlockStart, row.textBlockEnd]);
  const expected = [['Alpha one', 1, 10], ['Alpha one', 12, 21]];
  return {
    prefix,
    draft({ block: edited, runs }) {
      assert.equal(edited.text, text);
      assert.equal(edited.id, block.id);
      near(width(edited), width(block));
      assert.deepEqual(ranges(runs), expected);
    },
    async inspect(doc, { block: fresh, runs }) {
      assert.deepEqual(ranges(runs), expected);
      checkedEdit(doc, geometry(fresh, { width: width(block) * .7 }));
      const resized = (await project(doc, prefix)).block;
      assert.equal(resized.text, text);
      near(resized.bounds[3], fresh.bounds[3]);
    },
  };
});

geometryTest('relative-source-style', report, entry, (doc, { block, find }) => {
  const color = [.75, .15, .35];
  checkedEdit(doc, style(block, color));
  return {
    draft({ block: changed, page, find: current }) {
      assert.equal(changed.id, block.id);
      assert.deepEqual(changed.bounds, block.bounds);
      assert.deepEqual(current(heading).bounds, find(heading).bounds);
      assert.ok(page.renderOps.some(op => op.type === 'setFillColor' && color.every((n, i) => op.color[i] === n)));
    },
  };
});

geometryTest('shared-TJ', 'pdf-26-native-removal-and-revisions.pdf', 'PUBLIC A ARRAY', (doc, { block, runs }) => {
  assert.equal(operation(doc, block).operator, 'TJ');
  assert.ok(runs.length > 1);
  assert.equal(block.canResize, true);
  assert.throws(() => doc.apply(style(block, [1, 0, 0], 4)), /共享文字格式块/u);
  assert.equal(doc.cursor, 0);
  const initial = doc.ast(), next = width(block) * .60;
  assert.throws(() => doc.apply(geometry(block, { width: next })), collision('批注或表单域'));
  assert.strictEqual(doc.ast(), initial);
  assert.equal(doc.cursor, 0);
  checkedEdit(doc, geometry(block, { width: next, dy: -105 }));
  return {
    draft({ block: resized }) {
      assert.equal(resized.text, block.text);
      assert.equal(resized.id, block.id);
      assert.equal(operation(doc, resized).operator, 'Tj');
    },
  };
});
