import { cases, data } from './pptx-chart-family-cases.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { cpSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve, basename } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixture = join(resolve(process.argv[2]), 'pptx-07-tables-and-charts.pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-chart-families');
const schemas = resolve(process.argv[4] ?? process.env.MOKREW_PPTX_SCHEMAS ?? 'schemas');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree, 'growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const sha = data => createHash('sha256').update(data).digest('hex');
const original = readFileSync(fixture);
const open = (bytes = original) => createPptxDocumentSession(fixture, bytes);
const first = doc => doc.ast().presentation.slides[0];
const chart = doc => first(doc).elements.find(shape => shape.id === '9001');
const schemaTargets = new Map();
const checkPart = (name, xsd, bytes) => {
  const path = join(output, name + '-' + xsd + '.xml');
  writeFileSync(path, bytes);
  if (!schemaTargets.has(xsd)) schemaTargets.set(xsd, []);
  schemaTargets.get(xsd).push(path);
};
const signature = node => ({
  chartType: node.chartType, axes: node.axes, plotAxisIds: node.plotAxisIds, direction: node.direction,
  options: node.plotOptions, series: node.series, workbook: { ...node.workbookAst.sheets[0].cells },
});
const edit = (doc, delta) => {
  const before = chart(doc);
  const changed = before.series.map(({ index, values, xValues, bubbleSizes }) => ({
    index, values: values.map((v,i) => i ? v : v + delta),
    ...(xValues ? { xValues: xValues.map((v,i) => i ? v : v + delta) } : {}),
    ...(bubbleSizes.length ? { bubbleSizes: bubbleSizes.map((v,i) => i ? v : v + delta) } : {}),
  }));
  const cmd = { kind: 'presentation.setChartData', shapeId: before.id, slideId: first(doc).id, series: changed };
  assert.equal(doc.preflight(cmd).changed, true);
  assert.strictEqual(chart(doc), before);
  assert.equal(doc.apply(cmd).changed, true);
  const after = chart(doc);
  doc.undo();
  assert.deepEqual(signature(chart(doc)), signature(before));
  doc.redo();
  assert.deepEqual(signature(chart(doc)), signature(after));
  const cells = after.workbookAst.sheets[0].cells;
  assert.equal(cells.B2.value, changed[0].values[0]);
  if (changed[0].xValues) assert.equal(cells.A2.value, changed[0].xValues[0]);
  if (changed[0].bubbleSizes) assert.equal(cells.C2.value, changed[0].bubbleSizes[0]);
  return signature(after);
};
function save(doc, name) {
  const path = join(output, name + '.pptx');
  writeFileSync(path, doc.serialize());
  const bytes = readFileSync(path);
  const parts = unzipSync(bytes);
  const node = chart(doc);
  const sheet = unzipSync(parts[node.sourceWorkbook.partPath])['xl/worksheets/sheet1.xml'];
  const chartPart = parts[node.partPath];
  const xml = Buffer.from(chartPart).toString();
  assert.ok(xml.includes('<c:' + node.chartType + 'Chart>'));
  const rels = Buffer.from(parts['ppt/charts/_rels/' + basename(node.partPath) + '.rels']).toString();
  assert.ok(rels.includes(basename(node.sourceWorkbook.partPath)));
  assert.ok(Buffer.from(parts['ppt/slides/_rels/slide1.xml.rels']).toString().includes(basename(node.partPath)));
  if (node.chartType === 'stock') {
    assert.ok(xml.includes('<c:dateAx>') && xml.includes('<c:hiLowLines'));
    assert.equal(xml.includes('<c:upDownBars>'), node.series.length === 4);
  }
  if (node.chartType === 'area' || node.plotOptions.radarStyle === 'filled') assert.ok(xml.includes('<a:solidFill>'));
  if (!name.startsWith('AB-') && (node.chartType === 'line' || node.chartType === 'bubble' || node.plotOptions.radarStyle === 'filled')) {
    const points = (node.series[0].sources.values ?? node.series[0].sources.yValues).cache.levels[0];
    assert.deepEqual(points.map(point => point.index), [0,2,3]);
    if (node.chartType === 'line') assert.equal(points[1].value, '0');
  }
  checkPart(name, 'dml-chart', chartPart);
  checkPart(name, 'sml', sheet);
  checkPart(name, 'pml', parts[first(doc).partPath]);
  assert.equal(doc.state().legacyFallbackCount, 0);
  return { bytes, digest: { sha256: sha(bytes), chartSHA256: sha(chartPart), sheetSHA256: sha(sheet) } };
}
const report = [], dispatch = [];
mkdirSync(output, { recursive: true });
for (const chartType of new Set(cases.map(entry => entry[1]))) {
  const deck = open();
  try {
    const ast = deck.ast();
    const input = { kind: 'presentation.addChart', slideId: first(deck).id, shapeId: '9001', chartType,
      bounds: { x: 400000, y: 700000, width: 5400000, height: 2800000 }, series: [data('A & B', [1,3], ['A','B'])] };
    if (['scatter','bubble','stock','surface'].includes(chartType)) {
      assert.throws(() => deck.preflight(input), /xValues|Stock series|Surface charts/u);
      assert.throws(() => deck.apply(input), /xValues|Stock series|Surface charts/u);
      assert.strictEqual(deck.ast(), ast);
      assert.equal(deck.state().dirty, false);
      dispatch.push({ chartType, result: 'requires dimensional data', unchanged: true });
    } else {
      assert.equal(deck.preflight(input).changed, true);
      deck.apply(input);
      const saved = save(deck, 'AB-' + chartType);
      const cold = open(saved.bytes);
      try { assert.deepEqual(signature(chart(cold)), signature(chart(deck))) } finally { cold.close() }
      dispatch.push({ chartType, result: 'AB 1,3', ...saved.digest });
    }
  } finally { deck.close() }
}
for (const [i, [number, chartType, series, options]] of cases.entries()) {
  const id = 'CTY-' + number, name = id + '-' + i;
  console.log(name, chartType);
  const deck = open();
  let firstSave, expected;
  try {
    const start = deck.ast();
    const insert = { kind: 'presentation.addChart', slideId: first(deck).id, shapeId: '9001', chartType,
      title: '折线 & 业务 ' + id, bounds: { x: 400000, y: 700000, width: 5400000, height: 2800000 }, series, ...options };
    assert.equal(deck.preflight(insert).changed, true);
    assert.strictEqual(deck.ast(), start);
    assert.equal(deck.state().dirty, false);
    deck.apply(insert);
    const node = chart(deck);
    assert.equal(node.chartType, chartType);
    assert.equal(node.editableData, true);
    assert.equal(node.series.length, series.length);
    if (['pie','doughnut'].includes(chartType)) assert.ok(!node.axes);
    else {
      assert.deepEqual(node.plotAxisIds, node.axes.map(axis => axis.id));
      assert.ok(node.axes.every(axis => node.axes.some(other => other.id === axis.crossAxisId && other !== axis)));
    }
    if (node.chartType === 'scatter') assert.deepEqual(node.axes.map(a => [a.type, a.minimum, a.maximum]),
      [['value',-2,15],['value',0,12]]);
    if (node.chartType === 'surface') assert.deepEqual(node.axes.map(a => a.type), ['category','value','series']);
    deck.undo();
    assert.equal(chart(deck), undefined);
    assert.equal(deck.state().dirty, false);
    deck.redo();
    assert.deepEqual(signature(chart(deck)), signature(node));
    expected = edit(deck, 1);
    firstSave = save(deck, name);
  } finally { deck.close() }
  const cold = open(firstSave.bytes);
  let secondSave;
  try {
    assert.equal(chart(cold).editableData, true);
    assert.deepEqual(signature(chart(cold)), expected);
    expected = edit(cold, 2);
    secondSave = save(cold, name + '-reedit');
  } finally { cold.close() }
  const again = open(secondSave.bytes);
  try {
    assert.deepEqual(signature(chart(again)), expected);
    report.push({ id, chartType, options, axes: chart(again).axes, series: series.length,
      preflight: true, nativeHistory: true, firstSave: firstSave.digest, reedited: secondSave.digest });
  } finally { again.close() }
}
for (const [xsd, files] of schemaTargets) for (const schema of ['ET', 'IT']) {
  let path = join(schemas, schema, xsd + '.xsd');
  // The ISO Transitional worksheet schema references xml:space without importing its namespace.
  // Two unsigned attributes in the ISO copy also have invalid Boolean defaults. Keep these
  // supplemental worksheet checks distinct from validation against the unmodified schemas.
  if (schema === 'IT' && xsd === 'sml') {
    const raw = readFileSync(path, 'utf8');
    if (raw.includes('ref="xml:space"') && !raw.includes('namespace="http://www.w3.org/XML/1998/namespace"')) {
      const local = join(output, 'IT-with-xml-import');
      cpSync(join(schemas, schema), local, { recursive: true });
      cpSync(resolve(process.argv[5] ?? join(schemas, 'xml.xsd')), join(local, 'xml.xsd'));
      path = join(local, 'sml.xsd');
      writeFileSync(path, raw
        .replace('name="numFmtId" type="ST_NumFmtId" use="optional" default="true"', 'name="numFmtId" type="ST_NumFmtId" use="optional" default="1"')
        .replace('name="readingOrder" type="xsd:unsignedInt" use="optional" default="false"', 'name="readingOrder" type="xsd:unsignedInt" use="optional" default="0"')
        .replace('<xsd:import ', '<xsd:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>\n  <xsd:import '));
    }
  }
  execFileSync('xmllint', ['--nonet', '--noout', '--schema', path, ...files], { stdio: 'pipe' });
}
writeFileSync(join(output, 'charts.json'), JSON.stringify({ sample: basename(fixture), sha256: sha(original), dispatch, cases: report,
  unmodifiedSchemas: { ET: [...schemaTargets.values()].flat().length, IT: schemaTargets.get('pml').length + schemaTargets.get('dml-chart').length },
  supplementalWorksheetChecksWithThreeLocalSchemaRepairs: schemaTargets.get('sml').length }, null, 2) + '\n');
console.log('CTY-01 through CTY-10 native create, edit, reopen, reedit and schema checks passed.');
