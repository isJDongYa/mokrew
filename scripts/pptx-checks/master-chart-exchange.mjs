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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { changedParts, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { declarationSamples } from './support/declaration-samples.mjs';
import { open } from './support/declaration-imports.mjs';
import { applyWithHistory, archiveModes, writeCopy } from './support/native-edits.mjs';

const { catalog, sample, output } = declarationSamples('master-chart-exchange');
const { records } = catalog('源包与编译');
const original = { x:667512, y:493776, width:10744200, height:868680 };
const moved = { x:1524000, y:304800, width:9144000, height:914400 };
const categories = ['QA pier', 'Outer Bay', 'Tide Beacon'];
const title = page => page.elements.find(s => s.placeholder?.type === 'title');
const plot = deck => deck.slides[1].elements.find(s => s.type === 'chart');
const masterParts = ['[Content_Types].xml', 'ppt/slideLayouts/slideLayout6.xml',
  'ppt/slideMasters/_rels/slideMaster1.xml.rels', 'ppt/slides/slide1.xml', 'ppt/theme/theme4.xml'];
const chartParts = ['ppt/embeddings/fixture-chart-1.xlsx', 'ppt/slides/charts/chart1.xml'];

function masterState(deck, alignment = 'center') {
  const [page, other] = deck.slides;
  const shape = title(page);
  const master = deck.masters.find(m => m.partPath === page.master.partPath);
  const layout = deck.layouts.find(l => l.partPath === page.layout.partPath);
  assert.equal(layout.master.partPath, master.partPath);
  assert.equal(shape.text, 'Arrival checks');
  assert.equal(shape.placeholder.index ?? 0, 0);
  assert.equal(shape.placeholderSources.layout.partPath, layout.partPath);
  assert.equal(shape.placeholderSources.master.partPath, master.partPath);
  assert.equal(shape.placeholderSources.transform, 'layout');
  assert.equal(page.directElements.find(s => s.id === shape.id).transformExplicit, false);
  assert.deepEqual(title(layout).bounds, moved);
  assert.deepEqual(shape.bounds, moved);
  assert.deepEqual(title(other).bounds, original);
  const paragraph = shape.textBody.paragraphs[0];
  assert.equal(paragraph.alignment, alignment);
  assert.equal(master.theme.fonts.majorLatin, 'Georgia');
  assert.equal(paragraph.runs[0].resolvedFontFamily ?? paragraph.runs[0].fontFamily, 'Georgia');
  return { source:shape.placeholderSources, bounds:shape.bounds, font:master.theme.fonts.majorLatin, alignment };
}

function chartState(deck, value = 137) {
  const chart = plot(deck);
  assert.ok(chart.editableData);
  assert.equal(chart.sourceWorkbook.kind, 'embedded');
  assert.equal(chart.chartAppearance.labels.showValue, true);
  const first = [value, 38, 50], last = [40, 35, 46];
  const series = chart.series.map(s => [s.name, s.categories, s.values]);
  assert.deepEqual(series, [['QA readings', categories, first], ['Prior period', categories, last]]);
  const sheet = chart.workbookAst.sheets[0];
  const cells = { B1:'QA readings', C1:'Prior period' };
  for (const [i, category] of categories.entries()) {
    cells['A' + (i+2)] = category;
    cells['B' + (i+2)] = first[i];
    cells['C' + (i+2)] = last[i];
  }
  for (const [key, content] of Object.entries(cells)) assert.equal(sheet.cells[key].value, content, key);
  return { series, cells, part:chart.sourceWorkbook.partPath };
}

function chartData(deck, value) {
  const chart = plot(deck);
  const [first, other] = chart.series;
  return { kind:'presentation.setChartData', slideId:deck.slides[1].id, shapeId:chart.id, series:[
    { index:0, name:'QA readings', categories, values:[value, ...first.values.slice(1)] },
    { index:1, categories:other.categories, values:other.values },
  ] };
}

function setAlignment(deck) {
  const [page] = deck.slides;
  return { kind:'presentation.setParagraphProperties', slideId:page.id, shapeId:title(page).id,
    properties:{ alignment:'right' } };
}

const override = {
  edit:setAlignment, inspect:deck => masterState(deck, 'right'), parts:['ppt/slides/slide1.xml'],
};
const update = {
  edit:deck => chartData(deck, 138), inspect:deck => chartState(deck, 138), parts:chartParts,
};

async function exchange(id, edit, inspect, expectedParts, continuation) {
  const { name, hash } = records.find(r => r.id === id);
  const bytes = sample(name);
  assert.equal(sha256(bytes), hash);
  const doc = open(name, bytes);
  const writes = [];
  try {
    const commands = edit(doc.ast().presentation);
    for (const command of commands) applyWithHistory(doc, command);
    const staged = inspect(doc.ast().presentation);
    for (const mode of archiveModes) {
      const file = id + '-' + mode + '.pptx';
      const saved = writeCopy(doc, join(output, file), mode);
      const changed = changedParts(bytes, saved);
      assert.deepEqual(changed, expectedParts);
      const cold = open(file, saved);
      try {
        const schema = await cold.validateSchema({});
        assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
        assert.ok(schema.checkedParts > 0);
        assert.deepEqual(inspect(cold.ast().presentation), staged);
        const result = { file, sha256:sha256(saved), changed, checked:schema.checkedParts };
        if (continuation) {
          applyWithHistory(cold, continuation.edit(cold.ast().presentation));
          const next = id + '-trial-' + mode + '.pptx';
          const trial = writeCopy(cold, join(output, next), mode);
          assert.deepEqual(changedParts(saved, trial), continuation.parts);
          const reopened = open(next, trial);
          try {
            result.trial = { file:next, sha256:sha256(trial), state:continuation.inspect(reopened.ast().presentation) };
          } finally { reopened.close(); }
        }
        writes.push(result);
      } finally { cold.close(); }
    }
    const result = { id, hash, commands:commands.map(c => c.kind), staged, writes };
    writeFileSync(join(output, id + '.json'), JSON.stringify(result));
  } finally { doc.close(); }
}

test('V011 master font and layout placeholder still apply after a direct paragraph override', async () => {
  await exchange('P063', deck => {
    const [page] = deck.slides;
    const master = deck.masters.find(m => m.partPath === page.master.partPath);
    const layout = deck.layouts.find(l => l.partPath === page.layout.partPath);
    assert.deepEqual(title(page).bounds, original);
    assert.equal(title(page).placeholderSources.transform, 'direct');
    assert.equal(master.theme.fonts.majorLatin, 'Calibri');
    return [
      { kind:'presentation.setSlideMasterFonts', masterPartPath:master.partPath, name:'Interop master fonts',
        fonts:{ ...master.theme.fonts, majorLatin:'Georgia' } },
      { kind:'presentation.setLayoutPlaceholder', layoutPartPath:layout.partPath, shapeId:title(layout).id, bounds:moved },
      { kind:'presentation.resetSlidePlaceholders', slideId:page.id },
    ];
  }, masterState, masterParts, override);
  await exchange('P041', deck => {
    masterState(deck);
    return [override.edit(deck)];
  }, override.inspect, override.parts);
});

test('V013 chart, labels, categories and embedded sheet agree before and after a returned edit', async () => {
  await exchange('P052', deck => {
    const chart = plot(deck);
    assert.ok(chart.editableData);
    assert.deepEqual(chart.series[0].values, [42,38,50]);
    return [chartData(deck, 137), { kind:'presentation.setChartDataLabels', slideId:deck.slides[1].id, shapeId:chart.id,
      position:'outEnd', showValue:true, showSeries:false, showCategory:false, separator:'\n' }];
  }, chartState, chartParts, update);
  await exchange('P042', deck => {
    chartState(deck);
    return [update.edit(deck)];
  }, update.inspect, update.parts);
});
