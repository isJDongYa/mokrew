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
// Replay each archived command on its original slide and inspect the cold AST and actual modified parts.
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { test } from 'node:test';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { applyWithHistory, archiveModes, rejectEdit, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { sharedCases } from './pptx-checks/support/shared-declarations.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const { directory, fixtures, output, source, read, record, checked, records } = sharedCases('shared-actions');
const independent = mode => verifyParts('shared-action-parts', [mode, directory, fixtures, output]);
independent('plan');

function target(doc, action) {
  const page = doc.ast().presentation.slides.find(p => p.id === action.slideId);
  const shape = page.elements.find(s => s.id === action.shapeId);
  assert.ok(shape, action.shapeId);
  return { page, shape };
}

function inspect(doc, { action, connector, part, actualPart }) {
  const { shape } = target(doc, action);
  switch (action.kind) {
    case 'presentation.setShapeTransform':
      if (connector) {
        assert.deepEqual([shape.startConnection, shape.endConnection], connector.endpoints);
        assert.notDeepEqual(shape.bounds, connector.initial);
        assert.deepEqual(shape.bounds, connector.resolved);
      } else assert.deepEqual(shape.bounds, action.bounds);
      break;
    case 'presentation.setShapeName': assert.equal(shape.name, action.name); break;
    case 'presentation.setShapeText': assert.equal(shape.text, action.paragraphs[0].runs[0].text); break;
    case 'presentation.setImageCrop': assert.deepEqual(shape.crop, action.crop); break;
    case 'presentation.setChartTitle': assert.equal(shape.title, action.text); break;
    case 'presentation.setChartData':
      for (const edit of action.series) {
        const series = shape.series.find(s => s.index === edit.index);
        for (const [key, value] of Object.entries(edit)) assert.deepEqual(series[key], value);
      }
      break;
    case 'presentation.setTableCellText': {
      const cell = shape.rows.flatMap(r => r.cells).find(c => c.id === action.cellId);
      assert.equal(cell.text, action.paragraphs[0].runs[0].text);
      break;
    }
    case 'presentation.setDiagramNodeText':
      assert.equal(shape.diagram.nodes.find(node => node.id === action.nodeId).text, action.text);
      assert.equal(shape.diagram.parts.data, actualPart);
      return;
    default: assert.fail(action.kind);
  }
  assert.equal(actualPart, part);
}

async function replay(doc, name, data, entries, prior) {
  const { part, actualPart, action, connector, unavailable } = prior;
  const base = doc.ast();
  const initial = target(doc, action).shape;
  if (connector) {
    assert.deepEqual([initial.startConnection, initial.endConnection], connector.endpoints);
    assert.deepEqual(initial.bounds, connector.initial);
  }
  if (unavailable) {
    assert.deepEqual(prior.writes, []);
    rejectEdit(doc, action, { message: unavailable });
    return { action, unavailable };
  }
  const receipt = applyWithHistory(doc, action);
  inspect(doc, prior);
  const writes = [];
  for (const mode of archiveModes) {
    const expected = prior.writes.find(saved => saved.file.endsWith('-' + mode + '.pptx'));
    const file = name + '-' + mode + '.pptx';
    const path = join(output, file);
    const bytes = writeCopy(doc, path, mode);
    const changed = changedParts(data, bytes);
    assert.deepEqual(changed, [...expected.changed].sort());
    assert.ok(changed.includes(actualPart));
    assert.ok(changed.every(item => receipt.changedParts.includes(item)));
    const cold = open(path, bytes);
    try {
      inspect(cold, prior);
      if (part !== actualPart) {
        const { page, shape } = target(cold, action);
        const rels = page.partPath.replace(/([^/]+)$/, '_rels/$1.rels');
        const drawing = shape.diagram.parts.drawing;
        assert.ok(!entries.has(actualPart) && !entries.has(drawing));
        assert.deepEqual(readOoxmlArchive(bytes).get(part), entries.get(part));
        assert.deepEqual(changed, ['[Content_Types].xml', page.partPath, rels, actualPart, drawing].sort());
        assert.deepEqual(receipt.changedParts, changed);
      }
      const validation = await validateParts(cold, actualPart);
      writes.push({ file, mode, changed, validation, sha256: sha256(bytes) });
    } finally { cold.close() }
  }
  assert.ok(doc.undo());
  assert.equal(doc.ast(), base);
  assert.equal(doc.state().dirty, false);
  return { action, part, actualPart, writes };
}

let completed = 0;
for (const [key, row] of Object.entries(records)) {
  if (!row.directed?.length) continue;
  test('Shared declaration writes ' + key, async () => {
    const name = key.replace('/', '-');
    const data = source(key);
    const entries = readOoxmlArchive(data);
    const doc = open(join(output, name + '.pptx'), data);
    const actions = [];
    try {
      for (const [i, item] of row.directed.entries()) {
        actions.push(await replay(doc, name + '-' + i, data, entries, item));
      }
    } finally { doc.close() }
    record(name, actions);
    completed++;
  });
}
test('Every directed field and its unchanged peers match the package records', () => {
  assert.equal(completed, 67);
  checked();
  independent('verify');
  record('summary', { sets: completed, ...read('independent') });
});
