import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readChartWorkbookValues } from '../dist/tree/node_modules/@mokrew/document/dist/drawing/chartWorkbook.js';

const samples = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const name = 'docx-45-pressure-trends-during-drawdown.docx';
const input = readFileSync(join(samples, '__echoink_document_fixtures__', 'docx', name));
const chartPart = 'word/charts/inspection-pressure.xml';
const workbookPart = 'word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const oldRange = "'Review Data'!$B$2:$B$4";
const range = "'Review Data'!$D$2:$D$4";
const original = () => open(name, input);
const drawings = session => session.ast().word.blocks.flatMap(block =>
  (block.runs ?? []).map(run => run.image).filter(image => image?.drawingKind === 'chart'));
const plot = session => drawings(session)[0].chart.plots[0];
const series = session => plot(session).series[0];
const update = changes => ({ kind: 'word.updateChart', drawingId: '11', ...changes });
const editSeries = changes => update({ embeddedSeries: { plotIndex: 0, seriesIndex: 0, ...changes } });
const nativeText = (session, part) => Buffer.from(session.readPart(part)).toString();

test('DOCX-P254 reads the independent name, category and value source ranges', () => {
  const session = original();
  assert.equal(series(session).nameFormula, "'Review Data'!$B$1");
  assert.equal(series(session).categoryFormula, "'Review Data'!$A$2:$A$4");
  assert.equal(series(session).valueFormula, oldRange);
  assert.equal(plot(session).series[1].valueFormula, "'Review Data'!$C$2:$C$4");
  assert.equal(drawings(session)[0].partPath, chartPart);
  assert.equal(drawings(session)[0].placement, 'inline');
});
test('DOCX-P255 retains original cached series and chart axes', () => {
  const session = original();
  assert.deepEqual(series(session).categories, ['Batch 31', 'Batch 32', 'Batch 33']);
  assert.deepEqual(plot(session).series.map(item => item.values), [[42, 39, 52], [35, 35, 35]]);
  assert.equal(drawings(session)[0].chart.axes.length, 2);
  assert.deepEqual(session.serialize(), input);
});
test('DOCX-P256 resolves the chart workbook relative to its chart part', () => {
  const session = original();
  assert.deepEqual(drawings(session)[0].chart.workbook,
    { kind: 'embedded', relationshipId: 'rId1', partPath: workbookPart });
  assert.deepEqual(readChartWorkbookValues(session.readPart(workbookPart), oldRange, 3), [42, 39, 52]);
});

function trip(id, description, command, verify) {
  test(id + ' ' + description, () => {
    const session = original();
    const change = session.apply(command(session));
    assert.ok(change.changed && change.changedNodeIds.length);
    assert.equal(session.state().legacyFallbackCount, 0);
    verify(session);
    const saved = session.serialize();
    assert.ok(session.undo());
    assert.deepEqual(session.serialize(), input);
    assert.ok(session.redo());
    assert.deepEqual(session.serialize(), saved);
    verify(open(name, saved));
    if (output) {
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, id.toLowerCase() + '.docx'), saved);
    }
  });
}

trip('DOCX-E185', 'inserts a classic chart part and an editable workbook', session => ({
  kind: 'word.insertChart', title: 'Valve staging', chartType: 'pie', series: [
    { name: 'Stage totals', categories: ['Pump', 'Return', 'Reserve'], values: [12, 7, 5] },
  ], afterParagraphId: session.ast().word.blocks.find(block => block.text?.startsWith('Batch 33')).id,
}), session => {
  const [old, added] = drawings(session);
  assert.equal(old.partPath, chartPart);
  assert.deepEqual(session.readPart(chartPart), original().readPart(chartPart));
  assert.notEqual(old.drawingId, added.drawingId);
  assert.equal(added.chart.title, 'Valve staging');
  assert.equal(added.chart.plots[0].type, 'pie');
  assert.deepEqual(added.chart.plots[0].series[0].values, [12, 7, 5]);
  assert.equal((nativeText(session, added.partPath).match(/<c:dPt>/gu) ?? []).length, 3);
  assert.match(nativeText(session, added.partPath), /<c:legend>.*<c:legendPos val="r"/su);
  const reference = added.chart.plots[0].series[0].valueFormula;
  assert.deepEqual(readChartWorkbookValues(session.readPart(added.chart.workbook.partPath), reference, 3), [12, 7, 5]);
  assert.ok(nativeText(session, '[Content_Types].xml').includes('PartName="/' + added.chart.workbook.partPath + '"'));
});

trip('DOCX-E186', 'repoints a real series to another range on the same sheet', () =>
  editSeries({ valueFormula: range }), session => {
    assert.equal(series(session).valueFormula, range);
    assert.deepEqual(series(session).values, [46, 47, 58]);
    assert.deepEqual(plot(session).series[1].values, [35, 35, 35]);
    assert.deepEqual(session.readPart(workbookPart), original().readPart(workbookPart));
    assert.ok(nativeText(session, chartPart).includes(range));
  });

trip('DOCX-E187', 'converts a column plot to native line without changing axes or workbook', () =>
  update({ chartType: 'line' }), session => {
    assert.equal(plot(session).type, 'line');
    assert.equal(plot(session).grouping, 'standard');
    assert.deepEqual(plot(session).axisIds, plot(original()).axisIds);
    assert.deepEqual(series(session).values, [42, 39, 52]);
    assert.deepEqual(session.readPart(workbookPart), original().readPart(workbookPart));
    assert.match(nativeText(session, chartPart), /<c:lineChart>/u);
    assert.doesNotMatch(nativeText(session, chartPart), /<c:barDir/u);
    assert.equal((nativeText(session, chartPart).match(/<a:ln w="25400">/gu) ?? []).length, 2);
  });

trip('DOCX-E188', 'updates the native rich title independently of the axis title', () =>
  update({ title: 'Pressure verification' }), session => {
    assert.equal(drawings(session)[0].chart.title, 'Pressure verification');
    assert.ok(drawings(session)[0].chart.axes.some(axis => axis.title === 'Pressure (kPa)'));
    assert.match(nativeText(session, chartPart), /<a:t>Pressure verification<\/a:t>/u);
  });

trip('DOCX-E189', 'updates the numeric workbook cells and matching cache in one native write', () =>
  editSeries({ values: [40, 44, 57] }), session => {
    assert.deepEqual(series(session).values, [40, 44, 57]);
    const before = original().readPart(workbookPart);
    const after = session.readPart(workbookPart);
    assert.deepEqual(readChartWorkbookValues(after, oldRange, 3), [40, 44, 57]);
    assert.deepEqual(readChartWorkbookValues(after, range, 3), [46, 47, 58]);
    const prior = unzipSync(before);
    const saved = unzipSync(after);
    assert.deepEqual(Object.keys(prior).sort(), Object.keys(saved).sort());
    const changes = Object.keys(prior).filter(path => !Buffer.from(prior[path]).equals(saved[path]));
    assert.ok(changes.includes('xl/worksheets/sheet1.xml'));
    assert.ok(changes.every(path => ['xl/workbook.xml', 'xl/worksheets/sheet1.xml'].includes(path)));
  });

test('external or mismatched chart references and writes overlapping another series leave the original bytes intact', () => {
  const session = original();
  assert.throws(() => session.apply(editSeries({ valueFormula: "'[outside.xlsx]Sheet1'!A2:A4" })), /local cell range/u);
  assert.throws(() => session.apply(editSeries({ valueFormula: "'Review Data'!D2:D3" })), /category count/u);
  assert.deepEqual(session.serialize(), input);
  session.apply(editSeries({ valueFormula: "'Review Data'!$C$2:$C$4" }));
  const saved = session.serialize();
  assert.throws(() => session.apply(editSeries({ values: [40, 44, 57] })), /share these cells/u);
  assert.deepEqual(session.serialize(), saved);
});
