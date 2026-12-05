import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-chart-ownership');
const load = (pkg, member) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', member)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { readChartWorkbookValues } = await load('document', 'drawing/chartWorkbook.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await load('document', 'opc/ooxml/packageModel.js');
const { readOoxmlArchive } = await load('document', 'opc/opc/package.js');
const original = 'pptx-07-tables-and-charts.pptx';
const primary = '257';
const neighbor = '258';
const chart = (doc, id) => doc.ast().presentation.slides.find(slide => slide.id === id).elements.find(item => item.type === 'chart');
const read = name => readFileSync(join(fixtures, name));
const open = (name, bytes = read(name)) => createPptxDocumentSession(name.split('/').at(-1), bytes);

function update(doc, slideId, first) {
  const selected = chart(doc, slideId);
  const series = selected.series.map((item, position) => ({
    index: item.index,
    values: position ? item.values : [first, ...item.values.slice(1)],
  }));
  assert.equal(doc.apply({ kind: 'presentation.setChartData', slideId, shapeId: selected.id, series }).changed, true);
}

function verifyWorkbook(entries, item, value) {
  const { partPath } = item.sourceWorkbook;
  const series = item.series[0];
  assert.equal(series.values[0], value);
  assert.deepEqual(readChartWorkbookValues(entries.get(partPath), series.valueFormula, series.values.length), series.values);
}

function save(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}

test('PPTX-E046/E245/E246 preserves the chart and workbook snapshot when a source and its copy are edited independently', async () => {
  const doc = open(original);
  const source = doc.ast().source;
  try {
    const untouched = doc.ast().presentation.slides.find(slide => slide.id === neighbor);
    update(doc, primary, 71);
    const copy = doc.apply({ kind: 'presentation.duplicateSlide', slideId: primary, name: 'Independent data copy' });
    const copyId = copy.structuralChanges.find(change => change.kind === 'insert').nodeId.split(':').at(-1);
    assert.equal(chart(doc, copyId).series[0].values[0], 71);
    update(doc, primary, 124);
    assert.equal(chart(doc, copyId).series[0].values[0], 71);
    const intermediate = doc.serialize();
    const snapshot = open(original, intermediate);
    try {
      const parts = readOoxmlArchive(intermediate);
      verifyWorkbook(parts, chart(snapshot, primary), 124);
      verifyWorkbook(parts, chart(snapshot, copyId), 71);
    } finally { snapshot.close(); }
    update(doc, copyId, 98);
    assert.equal(doc.ast().source, source);
    assert.equal(doc.ast().presentation.slides.find(slide => slide.id === neighbor), untouched);
    const view = doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'chart', slideId: copyId, shapeId: chart(doc, copyId).id } });
    assert.equal(view.revision, doc.preview().revision);
    assert.equal(view.pptx.chart.series.points.items[0].value, 98);
    const bytes = doc.save();
    const entries = readOoxmlArchive(bytes);
    const reopened = open(original, bytes);
    try {
      const a = chart(reopened, primary);
      const b = chart(reopened, copyId);
      assert.notEqual(a.partPath, b.partPath);
      assert.notEqual(a.sourceWorkbook.partPath, b.sourceWorkbook.partPath);
      verifyWorkbook(entries, a, 124);
      verifyWorkbook(entries, b, 98);
      assert.deepEqual(chart(reopened, neighbor).series, chart(doc, neighbor).series);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-07-duplicated-chart-and-workbook-reopened.pptx', bytes);
  } finally { doc.close(); }
});

for (const [name, sharedChart] of [['part', true], ['workbook', false]]) {
  test('PPTX chart data write isolates an originally shared ' + name + ' without altering the other slide', async () => {
    const fixture = 'regressions/chart-ownership/pptx-07-shared-chart-' + name + '.pptx';
    const doc = open(fixture);
    try {
      const initial = readOoxmlArchive(read(fixture));
      const previous = chart(doc, neighbor);
      const first = chart(doc, primary);
      assert.equal(first.partPath === previous.partPath, sharedChart);
      assert.equal(first.sourceWorkbook.partPath, previous.sourceWorkbook.partPath);
      update(doc, primary, 131);
      assert.equal(chart(doc, neighbor), previous);
      const bytes = doc.save();
      const reopened = open(fixture, bytes);
      try {
        const current = chart(reopened, primary);
        const unaffected = chart(reopened, neighbor);
        const after = readOoxmlArchive(bytes);
        assert.notEqual(current.partPath, unaffected.partPath);
        assert.notEqual(current.sourceWorkbook.partPath, unaffected.sourceWorkbook.partPath);
        assert.equal(unaffected.partPath, previous.partPath);
        assert.equal(unaffected.sourceWorkbook.partPath, previous.sourceWorkbook.partPath);
        assert.deepEqual(unaffected.series, previous.series);
        assert.deepEqual(after.get(previous.partPath), initial.get(previous.partPath));
        assert.deepEqual(after.get(previous.sourceWorkbook.partPath), initial.get(previous.sourceWorkbook.partPath));
        verifyWorkbook(after, current, 131);
        assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      } finally { reopened.close(); }
      save('pptx-07-isolated-chart-' + name + '-reopened.pptx', bytes);
    } finally { doc.close(); }
  });
}

test('Deleting copied charts reclaims their parts and never removes a workbook used by another chart', async () => {
  const fixture = 'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx';
  const doc = open(fixture);
  try {
    const copied = doc.apply({ kind: 'presentation.duplicateSlide', slideId: primary });
    const copyId = copied.structuralChanges[0].nodeId.split(':').at(-1);
    const pair = doc.save();
    const reopened = open(fixture, pair);
    try {
      const copy = chart(reopened, copyId);
      const originalChart = chart(reopened, primary);
      const survivor = chart(reopened, neighbor);
      assert.notEqual(copy.sourceWorkbook.partPath, survivor.sourceWorkbook.partPath);
      assert.equal(originalChart.sourceWorkbook.partPath, survivor.sourceWorkbook.partPath);
      assert.equal(reopened.apply({ kind: 'presentation.deleteShape', slideId: copyId, shapeId: copy.id }).changed, true);
      assert.equal(reopened.apply({ kind: 'presentation.deleteSlide', slideId: primary }).changed, true);
      const saved = reopened.save();
      const entries = readOoxmlArchive(saved);
      assert.ok(!entries.has(copy.partPath) && !entries.has(copy.sourceWorkbook.partPath));
      assert.ok(!entries.has(originalChart.partPath));
      const cold = open(fixture, saved);
      try {
        assert.deepEqual(chart(cold, neighbor).series, survivor.series);
        assert.ok(entries.has(survivor.sourceWorkbook.partPath));
        assert.equal((await cold.validateSchema({})).invalidParts, 0);
      } finally { cold.close(); }
      save('pptx-07-chart-owned-resources-after-deletion.pptx', saved);
    } finally { reopened.close(); }
  } finally { doc.close(); }
});

test('PPTX-C024/V010 preserves ChartEx and appearance relationships within their proper owner scope', async () => {
  const fixture = 'pptx-79-chart-compatibility-and-secondary-axis.pptx';
  const doc = open(fixture);
  try {
    const before = readOoxmlArchive(read(fixture));
    const model = parseOoxmlPackageModel(before);
    const originalSlide = doc.ast().presentation.slides.find(slide => slide.id === neighbor);
    const changed = doc.apply({ kind: 'presentation.duplicateSlide', slideId: neighbor });
    const copyId = changed.structuralChanges.find(item => item.kind === 'insert').nodeId.split(':').at(-1);
    const bytes = doc.save();
    const after = readOoxmlArchive(bytes);
    const reopened = open(fixture, bytes);
    try {
      const owned = reopened.ast().presentation.slides.find(slide => slide.id === copyId);
      const saved = parseOoxmlPackageModel(after);
      const links = (graph, source) => graph.relationshipSets.find(item => item.sourcePart === source)?.relationships ?? [];
      const chartLinks = (graph, source) => links(graph, source).filter(rel => /\/(chart|chartEx)$/u.test(rel.type));
      const previous = chartLinks(model, originalSlide.partPath);
      assert.equal(previous.length, 2);
      for (const relation of chartLinks(saved, owned.partPath)) {
        const initial = previous.find(item => item.id === relation.id);
        assert.ok(initial);
        assert.notEqual(relation.resolvedTarget, initial.resolvedTarget);
        assert.deepEqual(after.get(relation.resolvedTarget), before.get(initial.resolvedTarget));
        assert.equal(ooxmlContentTypeForPart(saved.contentTypes, relation.resolvedTarget),
          ooxmlContentTypeForPart(model.contentTypes, initial.resolvedTarget));
        const sourceLinks = links(model, initial.resolvedTarget);
        const copiedLinks = links(saved, relation.resolvedTarget);
        assert.equal(copiedLinks.length, sourceLinks.length);
        for (const edge of copiedLinks) {
          const originalEdge = sourceLinks.find(item => item.id === edge.id);
          assert.equal(edge.type, originalEdge.type);
          if (edge.targetMode === 'Internal' && edge.type.endsWith('/package')) {
            assert.notEqual(edge.resolvedTarget, originalEdge.resolvedTarget);
            assert.deepEqual(after.get(edge.resolvedTarget), before.get(originalEdge.resolvedTarget));
          } else {
            assert.equal(edge.targetMode, originalEdge.targetMode);
            assert.equal(edge.resolvedTarget, originalEdge.resolvedTarget);
          }
        }
      }
      assert.equal(chartLinks(saved, owned.partPath).length, previous.length);
      assert.deepEqual(chart(reopened, copyId).series, chart(reopened, neighbor).series);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-79-owned-chartex-and-compatibility-reopened.pptx', bytes);
  } finally { doc.close(); }
});
