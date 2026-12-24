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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-table-style-presence');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(runtime, 'session.js')));
const { readPptxAgentView } = await import(pathToFileURL(join(runtime, 'ast/agentView.js')));

const coloredStyle = '{76A140E5-9A47-40FE-8E93-AEB739DBEB90}';
const emptyStyle = '{87C4DA29-8B9F-4550-B3E3-62F0BF695F33}';
const unavailableStyle = '{87E286F5-5814-4D81-A8D9-81B1DE3F65A8}';
const targets = [[1, '6'], [2, '6'], [3, '6'], [3, '8']];

function tableShapes(presentation) {
  const [first, second, third] = presentation.slides;
  return [first.elements.find(shape => shape.id === '6'), second.elements.find(shape => shape.id === '6'),
    third.elements.find(shape => shape.id === '70').children[0], third.elements.find(shape => shape.id === '8')];
}

function verify(ast, defaultId) {
  const { presentation } = ast;
  const [inline, defined, unavailable, usesDefault] = tableShapes(presentation);
  assert.equal(presentation.tableStyles.defaultId, defaultId);
  const palette = presentation.tableStyles.themes[presentation.slides[0].tableStyleThemeKey];
  assert.deepEqual(palette[emptyStyle], {});
  assert.equal(palette[coloredStyle].firstRow.fill.color, '#F2AD62');
  assert.equal(palette[unavailableStyle], undefined);
  assert.deepEqual(inline.inlineTableStyle, {});
  assert.equal(inline.styleId, undefined);
  assert.equal(defined.styleId, emptyStyle);
  assert.equal(unavailable.styleId, unavailableStyle);
  assert.equal(usesDefault.styleId, undefined);
  for (const table of [inline, unavailable]) {
    const cell = table.rows[1].cells[1];
    assert.equal(cell.fill.color, '#DB8053');
    assert.equal(cell.borders.left.color, '#722022');
    assert.equal(cell.borders.left.width, 3);
  }
  const views = targets.map(([page, shapeId]) => readPptxAgentView(ast, { scope:'table', page, shapeId, offset:0, limit:1 }).pptx);
  assert.deepEqual(views[0].appearance.style, {});
  assert.deepEqual(views[1].appearance.style, {});
  assert.equal(views[2].appearance.styleId, unavailableStyle);
  assert.equal(views[2].appearance.style, undefined);
  assert.equal(views[3].appearance.styleId, defaultId);
  if (defaultId === emptyStyle) assert.deepEqual(views[3].appearance.style, {});
  else assert.equal(views[3].appearance.style.firstRow.fill.color, '#F2AD62');
  assert.ok(views.every(view => view.cells.items.length === 1));
  return tableShapes(presentation);
}

for (const [variant, defaultId] of [['colored', coloredStyle], ['empty', emptyStyle]]) {
  test('PPTX preserves an empty inline style, empty catalog style and unresolved ID with the ' + variant + ' declared default', async () => {
    const fixture = join(root, 'regressions/table-styles', `pptx-87-style-presence-${variant}-default.pptx`);
    const bytes = readFileSync(fixture);
    const session = createPptxDocumentSession(fixture, bytes);
    try {
      const ast = session.ast();
      const shapes = verify(ast, defaultId);
      const initial = await session.validateSchema({});
      assert.equal(initial.invalidParts, 0);
      assert.ok(initial.checkedParts >= 26);
      const nodes = shapes.map(table => table.meta.nodeId);
      for (const [index, table] of shapes.entries()) {
        const [page] = targets[index];
        const edit = session.apply({ kind:'presentation.setTableCellText', slideId:ast.presentation.slides[page - 1].id,
          shapeId:table.id, cellId:table.rows[0].cells[0].id, paragraphs:[{ runs:[{ text:'Verified table ' + (index + 1) }] }] });
        assert.ok(edit.changed);
      }
      assert.equal(session.ast().sourceEntries, ast.sourceEntries);
      assert.deepEqual(readFileSync(fixture), bytes);
      const after = session.serialize();
      const original = unzipSync(bytes);
      const compiled = unzipSync(after);
      assert.deepEqual(Object.keys(original).sort(), Object.keys(compiled).sort());
      const changes = Object.keys(original).filter(part => !Buffer.from(original[part]).equals(compiled[part])).sort();
      assert.deepEqual(changes, ['ppt/slides/slide1.xml','ppt/slides/slide2.xml','ppt/slides/slide3.xml']);
      assert.match(Buffer.from(compiled['ppt/slides/slide1.xml']).toString(), /<a:tableStyle\b[^>]*styleName="Explicit empty inline"\s*\/>/u);
      assert.ok(Buffer.from(compiled['ppt/slides/slide3.xml']).toString().includes('<a:tableStyleId>' + unavailableStyle));

      const reopened = createPptxDocumentSession(fixture, after);
      try {
        const saved = await reopened.validateSchema({});
        assert.equal(saved.invalidParts, 0);
        assert.equal(saved.checkedParts, initial.checkedParts);
        const persisted = verify(reopened.ast(), defaultId);
        assert.deepEqual(persisted.map(table => table.meta.nodeId), nodes);
        assert.deepEqual(persisted.map(table => table.rows[0].cells[0].text),
          ['Verified table 1','Verified table 2','Verified table 3','Verified table 4']);
        mkdirSync(output, { recursive:true });
        writeFileSync(join(output, `pptx-87-${variant}-default-native-reopened.pptx`), after);
        writeFileSync(join(output, `pptx-87-${variant}-default-native.json`), JSON.stringify({
          changes, nodes, sourceSchemaParts:initial.checkedParts, reopenedSchemaParts:saved.checkedParts,
          invalidParts:saved.invalidParts, defaultId, unavailableStyle,
        }, null, 2) + '\n');
      } finally { reopened.close() }
    } finally { session.close() }
  });
}
