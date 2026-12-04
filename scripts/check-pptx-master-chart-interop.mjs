import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const [mode, inputPath, evidencePath] = process.argv.slice(2);
if (!['prepare', 'verify-office-saved'].includes(mode) || !inputPath || !evidencePath) {
  throw new Error('Usage: node check-pptx-master-chart-interop.mjs prepare|verify-office-saved INPUT_DIRECTORY EVIDENCE_DIRECTORY');
}
const input = resolve(inputPath);
const evidence = resolve(evidencePath);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const engine = format => join(tree, 'node_modules', `@mokrew/growth.document.${format}`, 'dist', 'engine');
const { createPptxDocumentSession } = await import(pathToFileURL(join(engine('pptx'), 'pptxRuntime/session.js')));
const { createXlsxDocumentSession } = await import(pathToFileURL(join(engine('xlsx'), 'xlsxRuntime/session.js')));
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const changedParts = (before, after) => {
  const original = unzipSync(before), changed = unzipSync(after);
  return [...new Set([...Object.keys(original), ...Object.keys(changed)])].filter(part =>
    !original[part] || !changed[part] || !Buffer.from(original[part]).equals(changed[part])).sort();
};

const masterSource = 'pptx-17-master-layout-design.pptx';
const chartSource = 'pptx-07-tables-and-charts.pptx';
const masterOutput = 'V011-master-font-and-placeholder.pptx';
const chartOutput = 'V013-edited-chart-and-workbook.pptx';
const expectedBounds = { x:1524000, y:304800, width:9144000, height:914400 };
const originalBounds = { x:667512, y:493776, width:10744200, height:868680 };
const categories = ['QA pier', 'Outer Bay', 'Tide Beacon'];

function titleOf(slide) {
  const title = slide.elements.find(shape => shape.placeholder?.type === 'title');
  assert.ok(title, 'The first slide retains a native title placeholder.');
  return title;
}

function chartOf(deck) {
  const chart = deck.slides[1].elements.find(shape => shape.type === 'chart');
  assert.ok(chart, 'Slide two retains a native chart.');
  return chart;
}

function checkMaster(deck, requireInheritance) {
  const slide = deck.slides[0];
  const title = titleOf(slide);
  const master = deck.masters.find(item => item.partPath === slide.master.partPath);
  const layout = deck.layouts.find(item => item.partPath === slide.layout.partPath);
  assert.equal(title.text, 'Arrival checks');
  assert.equal(title.placeholder.index ?? 0, 0);
  assert.equal(layout.master.partPath, master.partPath);
  assert.equal(master.theme.fonts.majorLatin, 'Georgia');
  const paragraph = title.textBody.paragraphs[0];
  assert.equal(paragraph.runs[0].resolvedFontFamily ?? paragraph.runs[0].fontFamily, 'Georgia');
  assert.equal(paragraph.alignment, 'center');
  const layoutTitle = titleOf(layout);
  const tolerance = requireInheritance ? 0 : 127;
  for (const [property, value] of Object.entries(expectedBounds)) {
    assert.ok(Math.abs(value - title.bounds[property]) <= tolerance, 'Title ' + property);
    assert.ok(Math.abs(value - layoutTitle.bounds[property]) <= tolerance, 'Layout title ' + property);
  }
  assert.equal(title.placeholderSources.layout.partPath, layout.partPath);
  assert.equal(title.placeholderSources.master.partPath, master.partPath);
  if (requireInheritance) {
    assert.equal(title.placeholderSources.transform, 'layout');
    assert.equal(slide.directElements.find(shape => shape.id === title.id).transformExplicit, false);
    assert.deepEqual(titleOf(deck.slides[1]).bounds, originalBounds);
  }
  return { title:title.text, type:title.placeholder.type, index:title.placeholder.index ?? 0, alignment:paragraph.alignment, bounds:title.bounds,
    layoutBounds:layoutTitle.bounds, transformSource:title.placeholderSources.transform, master:master.partPath,
    layout:layout.partPath, theme:master.theme.partPath, font:master.theme.fonts.majorLatin };
}

function checkChart(deck, bytes) {
  const chart = chartOf(deck);
  assert.deepEqual(chart.series.map(item => [item.name, item.categories, item.values]), [
    ['QA readings', categories, [137, 38, 50]], ['Prior period', categories, [40, 35, 46]],
  ]);
  assert.equal(chart.sourceWorkbook.kind, 'embedded');
  const labels = chart.chartAppearance.labels;
  assert.equal(labels.showValue, true);
  const workbook = unzipSync(bytes)[chart.sourceWorkbook.partPath];
  const workbookSession = createXlsxDocumentSession('Chart Data.xlsx', workbook);
  try {
    const sheet = workbookSession.ast().preview.workbook.sheets[0];
    const data = [
      ['A2', 'QA pier'], ['A3', 'Outer Bay'], ['A4', 'Tide Beacon'], ['B1', 'QA readings'], ['C1', 'Prior period'],
      ['B2', '137'], ['B3', '38'], ['B4', '50'], ['C2', '40'], ['C3', '35'], ['C4', '46'],
    ];
    for (const [address, expected] of data) {
      const cell = sheet.rows.flatMap(row => row.cells).find(cell => cell.ref === address);
      assert.equal(String(cell?.value), expected, address);
    }
    return { chart:chart.partPath, workbook:chart.sourceWorkbook.partPath, sheet:sheet.name, labels,
      series:chart.series.map(item => ({ name:item.name, categories:item.categories, values:item.values })), data };
  } finally { workbookSession.close(); }
}

function prepareMaster(session) {
  const deck = session.ast().presentation;
  const slide = deck.slides[0];
  const master = deck.masters.find(item => item.partPath === slide.master.partPath);
  const layout = deck.layouts.find(item => item.partPath === slide.layout.partPath);
  assert.deepEqual(titleOf(slide).bounds, originalBounds);
  assert.equal(titleOf(slide).placeholderSources.transform, 'direct');
  assert.equal(master.theme.fonts.majorLatin, 'Calibri');
  return [
    { kind:'presentation.setSlideMasterFonts', masterPartPath:master.partPath, name:'Interop master fonts',
      fonts:{ ...master.theme.fonts, majorLatin:'Georgia' } },
    { kind:'presentation.setLayoutPlaceholder', layoutPartPath:layout.partPath, shapeId:titleOf(layout).id, bounds:expectedBounds },
    { kind:'presentation.resetSlidePlaceholders', slideId:slide.id },
  ];
}

function prepareChart(session) {
  const deck = session.ast().presentation;
  const chart = chartOf(deck);
  assert.equal(chart.editableData, true);
  assert.deepEqual(chart.series[0].values, [42, 38, 50]);
  return [
    { kind:'presentation.setChartData', slideId:deck.slides[1].id, shapeId:chart.id, series:[
      { index:0, name:'QA readings', categories, values:[137, 38, 50] },
      { index:1, categories:chart.series[1].categories, values:chart.series[1].values },
    ] },
    { kind:'presentation.setChartDataLabels', slideId:deck.slides[1].id, shapeId:chart.id,
      position:'outEnd', showValue:true, showSeries:false, showCategory:false, separator:'\n' },
  ];
}

async function inspect(path, bytes, check) {
  const session = createPptxDocumentSession(path, bytes);
  try {
    const schema = await session.validateSchema({});
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    return { schemaChecked:schema.checkedParts, ...check(session.ast().presentation, bytes) };
  } finally { session.close(); }
}

async function prepare(sourceName, outputName, commands, check, expectedParts) {
  const source = join(input, sourceName);
  const original = readFileSync(source);
  const output = join(evidence, outputName);
  const session = createPptxDocumentSession(source, original);
  try {
    const edits = commands(session);
    for (const command of edits) assert.equal(session.apply(command).changed, true, command.kind);
    assert.equal(session.state().legacyFallbackCount, 0);
    const saved = Buffer.from(session.serialize());
    const parts = changedParts(original, saved);
    assert.deepEqual(parts, expectedParts);
    const checks = await inspect(output, saved, check);
    writeFileSync(output, saved);
    return { source, sourceSha256:sha256(original), output, outputSha256:sha256(saved), commands:edits.map(edit => edit.kind),
      changedParts:parts, checks };
  } finally { session.close(); }
}

function verifyDirectParagraphOverride(path) {
  const session = createPptxDocumentSession(path, readFileSync(path));
  try {
    const slide = session.ast().presentation.slides[0];
    const title = titleOf(slide);
    assert.equal(session.apply({ kind:'presentation.setParagraphProperties', slideId:slide.id, shapeId:title.id,
      properties:{ alignment:'right' } }).changed, true);
    const reopened = createPptxDocumentSession(path, session.serialize());
    try {
      const after = titleOf(reopened.ast().presentation.slides[0]);
      assert.equal(after.textBody.paragraphs[0].alignment, 'right');
      assert.equal(after.placeholderSources.transform, 'layout');
      assert.deepEqual(after.bounds, expectedBounds);
    } finally { reopened.close(); }
  } finally { session.close(); }
}

mkdirSync(evidence, { recursive:true });
const results = {};
if (mode === 'prepare') {
  results['PPTX-V011'] = await prepare(masterSource, masterOutput, prepareMaster, deck => checkMaster(deck, true), [
    '[Content_Types].xml', 'ppt/slideLayouts/slideLayout6.xml', 'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    'ppt/slides/slide1.xml', 'ppt/theme/theme4.xml',
  ]);
  verifyDirectParagraphOverride(results['PPTX-V011'].output);
  results['PPTX-V011'].checks.directParagraphOverride = 'right';
  results['PPTX-V013'] = await prepare(chartSource, chartOutput, prepareChart, checkChart, [
    'ppt/embeddings/fixture-chart-1.xlsx', 'ppt/slides/charts/chart1.xml',
  ]);
} else {
  for (const [id, filename, check] of [['PPTX-V011', masterOutput, deck => checkMaster(deck, false)],
     ['PPTX-V013', chartOutput, checkChart]]) {
    const file = join(input, filename);
    const bytes = readFileSync(file);
    results[id] = { file, sha256:sha256(bytes), checks:await inspect(basename(file), bytes, check) };
  }
}
const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
const report = { treeLock, mode, results };
writeFileSync(join(evidence, `${mode}.json`), JSON.stringify(report, null, 2) + '\n');
console.log(JSON.stringify(report, null, 2));
