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
// The ownership check uses the actual relationship chain. Identical workbook
// bytes alone must never cause a later edit to link two independent charts.
import assert from 'node:assert/strict';
import { posix, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, strFromU8 } from 'fflate';
import { changedParts, runHandoff, sha256 } from './pptx-external-agent-roundtrip.mjs';

export const sharedPhase = process.env.MOKREW_PPTX_SHARED_PHASE;
export const partCase = sharedPhase?.startsWith('137-');
export const sharedFile = 'pptx-07-shared-chart-' + (partCase ? 'part' : 'workbook') + '.pptx';
export const sharedFixture = 'regressions/chart-ownership/' + sharedFile;
const saveAs = process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1';
const originalWidth = 10306050;
const slideTwo = { slideId:'257', shapeId:'5' };
const categories = ['North Pier','Outer Bay','Tide Beacon'];
const sizes = [9846310,9773920];
const resized = sizes[Number(saveAs)];
export const verify = sharedPhase?.endsWith('-verify');

export function expectedShared(page, changed) {
  assert.ok(['137-A','137-B','137-C','137-verify','138-A','138-B','138-C','138-verify'].includes(sharedPhase));
  const first = page === 2;
  const shared = sharedPhase.endsWith('-A');
  const externalFirst = verify || sharedPhase.endsWith('-B');
  const width = first ? (partCase && (!shared || changed) ? resized : originalWidth) : 10287000;
  const afterSecondResize = partCase && (verify || sharedPhase === '137-C' && changed);
  const bounds = { x:838200, y:first ? 2009775 : 2019300, width, height:first ? (afterSecondResize ? 3408680 : 3790950) : 3714750 };
  let name = 'Readings';
  if (first && partCase) {
    if (sharedPhase === '137-C') name = '2137';
    if (verify || sharedPhase === '137-B' && changed) name = 'Local ' + (saveAs ? '1371' : '1370');
  }
  const b2 = !partCase && (!shared || changed) && (first || !externalFirst) ? 97 : 42;
  const b3 = first && !partCase && (verify || sharedPhase === '138-C' && changed) ? 83 : 38;
  const values = [[b2,b3,50], [40,35,46]];
  const legend = !first && !partCase && !shared && (sharedPhase !== '138-B' || changed) ? 'r' : 'b';
  return { bounds, shared, name, values, legend };
}

function mutation() {
  const next = expectedShared(2,true);
  if (sharedPhase === '138-A') return { kind:'presentation.setEmbeddedWorkbookCells', ...slideTwo,
    dataScope:'shared', changes:[{ sheet:'Chart Data', cell:'B2', expected:42, value:97 }] };
  if (sharedPhase === '138-B') return { kind:'presentation.setChartLegend', slideId:'258', shapeId:'5', position:'r' };
  if (sharedPhase === '137-A' || sharedPhase === '137-C') return { kind:'presentation.setShapeTransform', ...slideTwo, bounds:next.bounds };
  return { kind:'presentation.setChartData', ...slideTwo, series:next.values.map((values,index) =>
    ({ index, values, ...(index === 0 && partCase ? { name:next.name } : {}) })) };
}

export async function inspectShared(read, changed) {
  const charts = [];
  for (const page of [2,3]) {
    const target = { slideId:String(255 + page), shapeId:'5' };
    const expected = expectedShared(page,changed);
    const { shape } = await read({ scope:'shape', ...target });
    assert.equal(shape.type,'chart');
    assert.deepEqual(shape.bounds,expected.bounds);
    let workbook;
    for (const [seriesIndex,values] of expected.values.entries()) {
      for (const [pointIndex,value] of values.entries()) {
        const { chart } = await read({ scope:'chart', ...target, seriesIndex, pointIndex });
        assert.equal(chart.source.kind,'embedded');
        workbook ??= chart.source.partPath;
        assert.equal(chart.source.partPath,workbook);
        assert.equal(chart.series.name,seriesIndex ? 'Prior period' : expected.name);
        assert.equal(chart.series.selectedPoint.category,categories[pointIndex]);
        assert.equal(chart.series.selectedPoint.value,value);
        assert.equal(chart.pointSource.sheet,'Chart Data');
        assert.equal(chart.pointSource.reference,(seriesIndex ? 'C' : 'B') + (2 + pointIndex));
        assert.equal(chart.pointSource.matchesCache,true);
        assert.equal(chart.pointSource.value,value);
        assert.equal(chart.appearance.legend.position,expected.legend);
        if (expected.shared) {
          assert.equal(chart.sharedData.references,2);
          assert.equal(chart.sharedData.charts,partCase ? 1 : 2);
        } else {
          assert.equal(chart.sharedData,undefined);
        }
      }
    }
    charts.push({ page, workbook, ...expected });
  }
  assert.equal(charts[0].workbook === charts[1].workbook,charts[0].shared);
  return { charts };
}

export function checkSharedParts(before, after, state) {
  const parts = unzipSync(after);
  const xml = name => strFromU8(parts[name]);
  function target(source,kind) {
    const rels = xml(posix.join(posix.dirname(source),'_rels',posix.basename(source)+'.rels'));
    const matches = (rels.match(/<Relationship\b[^>]*>/gu) ?? []).filter(r => r.includes('/' + kind + '"'));
    assert.equal(matches.length,1);
    const id = matches[0].match(/\bId="([^"]+)"/u)[1];
    assert.ok(xml(source).includes(':id="' + id + '"'));
    const to = matches[0].match(/\bTarget="([^"]+)"/u)[1];
    return posix.resolve('/',posix.dirname(source),to).slice(1);
  }
  const books = state.charts.map(({page, workbook, values, legend, name}) => {
    const chart = target('ppt/slides/slide' + page + '.xml','chart');
    assert.equal(target(chart,'package'),workbook);
    const chartXml = xml(chart);
    const cached = [...chartXml.matchAll(/<c:val>(.*?)<\/c:val>/gsu)].flatMap(([,num]) =>
      [...num.matchAll(/<c:v>([0-9]+)<\/c:v>/gu)].map(([,v]) => Number(v)));
    assert.deepEqual(cached,values.flat());
    assert.ok(chartXml.includes('<c:v>'+name+'</c:v>'));
    assert.ok(chartXml.includes('<c:legendPos val="'+legend+'"'));
    const book = unzipSync(parts[workbook]);
    const sheet = strFromU8(book['xl/worksheets/sheet1.xml']);
    const cells = Object.fromEntries([...sheet.matchAll(/<(?:\w+:)?c\b[^>]* r="([BC][2-4])"[^>]*>\s*<(?:\w+:)?v>([0-9]+)</gu)].map(([,addr,n]) => [addr,Number(n)]));
    assert.deepEqual(cells,{ B2:values[0][0], B3:values[0][1], B4:50, C2:40, C3:35, C4:46 });
    const [cell, data] = sheet.match(/<(?:\w+:)?c\b[^>]* r="B1"[^>]*>(.*?)<\/(?:\w+:)?c>/su);
    if (cell.includes('t="s"')) {
      const sharedStrings = [...strFromU8(book['xl/sharedStrings.xml']).matchAll(/<t[^>]*>(.*?)<\/t>/gsu)];
      assert.equal(sharedStrings[Number(data.match(/<v>(\d+)<\/v>/u)[1])][1],name);
    } else assert.ok(data.includes('>'+name+'<'));
    return { page, chart, workbook, cells, cached, series:name, legend, sha256:sha256(parts[workbook]) };
  });
  assert.equal(books[0].chart === books[1].chart,partCase && state.charts[0].shared);
  const modified = changedParts(before,after).sort();
  const expected = {
    '137-A':['ppt/slides/slide2.xml'], '137-C':['ppt/slides/slide2.xml'],
    '138-B':[books[1].chart], '138-A':[books[0].chart,books[1].chart,books[0].workbook].sort(),
  };
  assert.deepEqual(modified,verify ? [] : expected[sharedPhase] ?? [books[0].chart,books[0].workbook].sort());
  return { books, modified, linked:state.charts[0].shared };
}

if (process.argv[1] && pathToFileURL(resolve(process.argv[1])).href === import.meta.url) {
  await runHandoff(resolve(process.argv[2]),resolve(process.argv[3]),{
    inspect:inspectShared, command:verify ? undefined : mutation, packageCheck:checkSharedParts, saveAs,
  });
}
