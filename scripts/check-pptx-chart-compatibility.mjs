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

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-chart-compatibility');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file = 'pptx-79-chart-compatibility-and-secondary-axis.pptx';
const choice = /<mc:Choice\b[^>]*>[\s\S]*?<\/mc:Choice>/u;

function check(presentation, revised) {
  const chart = presentation.slides[1].elements.find(s => s.type === 'chart');
  const fallback = presentation.slides[2].elements.find(s => s.type === 'chart');
  assert.equal(chart.name, revised ? 'Survey axes verified' : 'Chart');
  assert.equal(fallback.name, revised ? 'Compatible chart verified' : 'Chart');
  assert.deepEqual(chart.compatibility.values.map(x => [x.path,x.source,x.percentage]), [
    ['view3D/hPercent','115',115],['view3D/depthPercent','142',142],
    ['plotArea/barChart/gapWidth','96',96],['plotArea/barChart/overlap','-18',-18],
    ['plotArea/catAx/lblOffset','114',114],['floor/thickness','23',23],
  ]);
  assert.deepEqual(chart.compatibility.legacyDrawing, { relationshipId: 'rIdPaperHeader', partPath: 'ppt/drawings/legacyIndicator1.vml',
    imageParts: [{ relationshipId: 'rIdRaster', partPath: 'ppt/media/legacyIndicator.png' }] });
  assert.deepEqual(chart.plots.map(plot => [plot.type,plot.axisIds]), [['bar',['48650112','48672768']],['line',['900','901']]]);
  assert.deepEqual(chart.axes.filter(axis => axis.type === 'value').map(axis => [axis.position,axis.minimum,axis.maximum]),
    [['left',0,75],['right',10,100]]);
  assert.deepEqual(chart.plots[1].series[0].values,[20,42,62,85]);
  assert.equal(chart.stylePart.partPath,'ppt/slides/charts/survey-style.xml');
  assert.equal(chart.stylePart.id,'221');
  assert.ok(chart.stylePart.elementStyles.includes('dataPointLine'));
  assert.equal(chart.colorStyle.partPath,'ppt/slides/charts/survey-colors.xml');
  assert.equal(chart.colorStyle.id,'41');
  assert.deepEqual(chart.colorStyle.colors.map(color => color.value),['D53768','237748','0059B3']);
  const [extended] = presentation.slides[2].chartExtensions;
  assert.equal(extended.partPath, 'ppt/slides/charts/survey-extended.xml');
  assert.deepEqual(extended.extensionTypes, ['column','pareto-line']);
  assert.deepEqual(extended.series.map(series => [series.layoutId,series.categories,series.values]), [
    ['clusteredColumn',['North','East','South','West'],[12,28,36,24]], ['paretoLine',['North','East','South','West'],[12,40,76,100]],
  ]);
  assert.equal(fallback.chartType,'line');
}

test('PPTX-P114/P186/P187/P188 maps Transitional source properties, secondary scales, ChartEx choice and related style parts', async () => {
  const original = readFileSync(join(fixtures,file));
  const session = createPptxDocumentSession(file, original);
  try {
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const presentation = session.preview().presentation;
    check(presentation,false);
    for (const [index,name] of [[1,'Survey axes verified'],[2,'Compatible chart verified']]) {
      const page = presentation.slides[index];
      const chart = page.elements.find(shape => shape.type === 'chart');
      assert.equal(session.apply({ kind:'presentation.setShapeName',slideId:page.id,shapeId:chart.id,name }).changed,true);
    }
    const saved = session.save(), before=unzipSync(original), after=unzipSync(saved);
    for (const part of Object.keys(before)) if (!['ppt/slides/slide2.xml','ppt/slides/slide3.xml'].includes(part)) assert.deepEqual(after[part],before[part],part);
    assert.equal(Buffer.from(after['ppt/slides/slide3.xml']).toString().match(choice)?.[0],
      Buffer.from(before['ppt/slides/slide3.xml']).toString().match(choice)?.[0]);
    const reopen = createPptxDocumentSession(file,saved);
    try {
      check(reopen.preview().presentation,true);
      assert.equal((await reopen.validateSchema({})).invalidParts,0);
    } finally { reopen.close(); }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'comparison-79-chart-source-preserved.pptx'),saved);
  } finally { session.close(); }
});
