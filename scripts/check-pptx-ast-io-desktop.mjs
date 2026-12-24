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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const strict = 'pptx-37-strict-channel-survey.pptx';
const opaque = 'comparison-36-opaque-mce-lexicals.pptx';
const charts = 'pptx-31-native-chart-workbooks-and-series-ranges.pptx';
const slide = page => '.slide-surface[data-document-page="' + page + '"]:not([hidden])';
const replacement = 'Inspection approved from the workbench';
export const pptxAstIoFixtures = [strict, opaque, charts];

function branch(xml, marker, closing) {
  const start = xml.indexOf(marker);
  assert.ok(start >= 0, marker);
  const end = xml.indexOf(closing, start + marker.length);
  assert.ok(end > start, closing);
  return xml.slice(start, end + closing.length);
}

export async function checkPptxAstIoDesktop({ openOffice, reopenSavedOffice, activeDocument, saveDocument,
  evaluate, until, hit, ui, shot, resize, project, host, savedChecklistSamples, passed, toggleMax, valueOf }) {
  const dispatch = (action, args) => host.runtime.dispatch(action, args);
  const title = page => slide(page) + ' [data-slide-text-object="slide:2"]';
  const checkTitle = (selector, text) => until(() => evaluate(`(() => {
    const element = ${ui(selector)};
    const bounds = element?.getBoundingClientRect();
    return bounds && bounds.width > 0 && bounds.height > 0 && element.textContent.trim() === ${JSON.stringify(text)};
  })()`), 'painted slide title ' + text);
  async function editMode() {
    await hit('open presentation editor', 'button.document-mode[aria-label="编辑"]');
    await until(async () => (await dispatch('document.status', { id: await activeDocument() })).mode === 'edit', 'ready to edit');
    await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden]) .office-file-menu') + ')'), 'editing controls mounted');
    return activeDocument();
  }
  await resize(1660, 940);
  const compilerSamples = [[strict, 'Strict channel survey', 'ppt/slides/slide1.xml', 'strict'],
    [opaque, 'Dock transfer inspection', 'package/hall/inspection.xml', 'mce']];
  const scenario = process.env.MOKREW_PPTX_AST_IO_CASE;
  for (const [name, prior, part, key] of scenario === 'chart' ? [] : compilerSamples) {
    await openOffice(name, slide(1));
    await checkTitle(title(1), prior);
    const path = join(project, name);
    const input = readFileSync(path);
    const id = await editMode();
    const { revision } = await dispatch('document.status', { id });
    const result = await dispatch('document.command', { id, revision, command: {
      kind: 'presentation.replaceText', slideId: '256', search: prior, replacement,
    } });
    assert.equal(result.revision, revision + 1);
    await checkTitle(title(1), replacement);
    assert.deepEqual(readFileSync(path), input);
    await shot('pptx-ast-compiler-' + key + '-before-save');
    await saveDocument();
    const saved = readFileSync(path);
    const before = unzipSync(input), after = unzipSync(saved);
    assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
    const changed = Object.keys(after).filter(name => !Buffer.from(after[name]).equals(before[name]));
    assert.deepEqual(changed, [part]);
    if (name === opaque) {
      const oldXml = Buffer.from(before[part]).toString();
      const xml = Buffer.from(after[part]).toString();
      for (const [start, end] of [['<mc:Fallback>', '</mc:Fallback>'], ['<mc:Choice Requires="a q">', '</mc:Choice>']]) {
        assert.equal(branch(xml, start, end), branch(oldXml, start, end));
      }
      assert.ok(branch(xml, '<mc:Choice Requires="a">', '</mc:Choice>').includes(replacement));
    }
    await reopenSavedOffice(name, slide(1));
    await checkTitle(title(1), replacement);
    const reopened = await activeDocument();
    const reread = await dispatch('document.preview', { id: reopened, view: 'pptx-agent-ast', selector: { scope: 'text', slideId: '256', shapeId: '2' } });
    assert.equal(reread.content.pptx.paragraphs.items[0].text, replacement);
    await shot('pptx-ast-compiler-' + key + '-reopened');
    if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, key + '-desktop-compiled-reopened.pptx'));
    await toggleMax(false);
  }
  if (scenario !== 'chart') passed('PPTX-C018', 'PPTX-V509');
  if (scenario === 'compiler') return;

  await openOffice(charts, slide(1));
  const chartId = await editMode();
  const openChartPage = async (editing) => {
    const number = '.document-reading-controls:not([hidden]) input[aria-label="页码"]';
    if (editing) await hit('select the slide with the linked data chart', '.office-nav [data-slide-number="2"]');
    else {
      await until(() => evaluate('Boolean(' + ui(number) + ')'), 'presentation page input mounted');
      await valueOf(number, '2');
    }
  };
  const readChart = id => dispatch('document.preview', { id, view: 'pptx-agent-ast', selector: {
    scope: 'chart', slideId: '257', shapeId: '6',
  } });
  await openChartPage(true);
  const node = slide(2) + ' [data-slide-text-object="slide:6"]';
  const chartPaint = () => evaluate(`(() => {
    const graphics = ${ui(node + ' canvas')};
    return graphics && graphics.getBoundingClientRect().width > 0 && graphics.toDataURL();
  })()`);
  const priorPaint = await until(chartPaint, 'actual initial chart graphics');
  const beforeChart = await readChart(chartId);
  const { series } = beforeChart.content.pptx.chart;
  assert.equal(beforeChart.content.pptx.chart.seriesCount, 2);
  const nextValues = [123.25, ...series.points.items.slice(1).map(point => point.value)];
  const secondary = await dispatch('document.preview', { id: chartId, view: 'pptx-agent-ast',
    selector: { scope: 'chart', slideId: '257', shapeId: '6', seriesIndex: 1 } });
  const otherSeries = secondary.content.pptx.chart.series;
  await dispatch('document.command', { id: chartId, revision: beforeChart.document.revision, command: {
    kind: 'presentation.setChartData', slideId: '257', shapeId: '6', series: [
      { index: series.index, values: nextValues },
      { index: otherSeries.index, values: otherSeries.points.items.map(point => point.value) },
    ],
  } });
  await until(async () => {
    const data = await chartPaint();
    return data && data !== priorPaint;
  }, 'chart graphics changed from current AST');
  await saveDocument();
  await reopenSavedOffice(charts, slide(1));
  const newChart = await readChart(await activeDocument());
  assert.deepEqual(newChart.content.pptx.chart.series.points.items.map(point => point.value), nextValues);
  assert.deepEqual(newChart.content.pptx.chart.source, beforeChart.content.pptx.chart.source);
  await openChartPage(false);
  await until(async () => {
    const data = await chartPaint();
    return data && data !== priorPaint;
  }, 'saved series renders after reopening');
  await shot('pptx-31-live-ast-chart-reopened');
  if (savedChecklistSamples) copyFileSync(join(project, charts), join(savedChecklistSamples, 'pptx-31-desktop-compiled-chart-reopened.pptx'));
  passed('PPTX-E520', 'PPTX-C026');
}
