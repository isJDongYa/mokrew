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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const engine = join(resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree'),
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(engine, 'session.js')));
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-chart-axis-ids');
mkdirSync(output, { recursive: true });
const part = 'ppt/charts/chart1.xml';
const fixturesWithNegativeIds = [
  ...['e240','e241','e242','e243-add','e243-remove','e244-point','e244'].map(name => 'comparison-32-' + name),
  ...['e264','e265','e266','e267-remove','e267','e268'].map(name => 'comparison-33-' + name),
  'pptx-31-native-chart-workbooks-and-series-ranges',
  'pptx-32-native-chart-layout-style-and-labels',
  'pptx-33-native-chart-series-axes-and-data-table',
].map(name => name + '.pptx');
const target = { slideId:'257', shapeId:'6' };
const query = d => d.preview({ view:'pptx-agent-ast', selector:{ scope:'chart', ...target } }).pptx.chart;
const repair = { kind:'presentation.repairChartAxisIds', ...target };
const read = name => readFileSync(join(fixtures, name));
const text = bytes => Buffer.from(bytes).toString('utf8');
const xmlIds = xml => [...xml.matchAll(/<c:(axId|crossAx) val="([^"]+)"/gu)].map(([, tag, id]) => [tag, id]);
function checkHistory(d, before, after) {
  assert.notEqual(before, after);
  d.undo();
  assert.equal(d.ast(), before);
  d.redo();
  assert.equal(d.ast(), after);
}

for (const name of fixturesWithNegativeIds) test('DR-10 | ' + name, () => {
  const bytes = read(name), original = unzipSync(bytes);
  const d = open(name, bytes);
  const before = d.ast(), old = query(d);
  assert.equal(old.axisIds.repairable, true);
  assert.equal(old.axisIds.invalid.length, 2);
  assert.equal(xmlIds(text(original[part])).length, 6);
  for (const axisId of ['4294967296', '0.25', '-1']) {
    assert.throws(() => d.apply({ kind:'presentation.setChartMinorGridlines', ...target, axisId, visible:true }),
      /unsigned 32-bit/u);
    assert.equal(d.ast(), before);
  }
  const receipt = d.apply(repair, { baseRevision:0 });
  assert.deepEqual(receipt.changedParts, [part]);
  const after = d.ast(), now = query(d);
  assert.deepEqual(now.axisIds, { repairable:false, invalid:[], ambiguous:false, dangling:[] });
  const remap = new Map(old.axes.map((axis,i) => [axis.id, now.axes[i].id]));
  assert.equal(remap.size, 2);
  assert.equal(new Set(remap.values()).size, 2);
  assert.deepEqual(now.axes, old.axes.map(axis => ({ ...axis, id:remap.get(axis.id), crossAxisId:remap.get(axis.crossAxisId) })));
  assert.deepEqual(now.plotAxisIds, old.plotAxisIds.map(id => remap.get(id)));
  assert.equal(now.appearance.valueAxisId, remap.get(old.appearance.valueAxisId));
  assert.deepEqual(now.series, old.series);
  assert.equal(d.apply(repair).changed, false);
  assert.throws(() => d.apply(repair, { baseRevision:0 }), /stale/u);
  checkHistory(d, before, after);
  for (const archiveMode of ['full','incremental']) {
    const written = d.serialize({ archiveMode }), archived = unzipSync(written);
    for (const [file, data] of Object.entries(original)) if (file !== part) assert.deepEqual(archived[file], data, file);
    assert.deepEqual(xmlIds(text(archived[part])), xmlIds(text(original[part])).map(([tag,id]) => [tag,remap.get(id)]));
    const path = join(output,archiveMode + '-' + name);
    writeFileSync(path, written);
    const cold = open(name,readFileSync(path));
    assert.deepEqual(query(cold), now);
    assert.equal(cold.apply(repair).changed, false);
    cold.close();
  }
  assert.deepEqual(read(name), bytes);
  d.close();
});

function changedSource(change) {
  const name = fixturesWithNegativeIds[0], archive = unzipSync(read(name));
  const source = text(archive[part]);
  const ids = xmlIds(source).slice(0,2).map(([,id]) => id);
  archive[part] = Buffer.from(change(source, ...ids));
  return open(name, zipSync(archive));
}

test('DR-10 | retain legal IDs and reject ambiguous or dangling bindings', () => {
  const d = changedSource((xml,x,y) => xml.replaceAll(x, '01').replaceAll(y, '4294967296'));
  d.apply(repair);
  assert.deepEqual(query(d).plotAxisIds, ['01', '2']);
  const cold = open('result.pptx', d.serialize());
  assert.deepEqual(query(cold), query(d));
  cold.close();
  d.close();
  for (const change of [(xml,x,y) => xml.replaceAll(x,y), (xml,x) => xml.replace(x,'5')]) {
    const broken = changedSource(change), before = broken.ast();
    assert.equal(query(broken).axisIds.repairable, false);
    assert.throws(() => broken.apply(repair), /missing or ambiguous/u);
    assert.equal(broken.ast(), before);
    broken.close();
  }
});

test('CH-08 | DrawingML ST_Style 1 through 48, untouched input outside that range', () => {
  const name = fixturesWithNegativeIds[0], source = read(name);
  const d = open(name,source), before = d.ast();
  const command = style => ({ kind:'presentation.setChartStyle', ...target, style });
  for (const invalid of [0,49,54,2.5,-1,NaN,'11']) {
    assert.throws(() => d.apply(command(invalid)), /1 to 48/u);
    assert.equal(d.ast(), before);
  }
  d.close();
  for (let value = 1; value <= 48; value++) {
    const d = open(name,source);
    const prev = d.ast(), old = query(d);
    const changed = d.apply(command(value)).changed;
    assert.equal(changed, old.appearance.style !== value);
    assert.equal(query(d).appearance.style, value);
    if (changed) checkHistory(d,prev,d.ast());
    const cold = open(name,d.serialize());
    assert.deepEqual(query(cold), query(d));
    assert.equal(query(cold).appearance.style, value);
    cold.close();
    d.close();
  }
  const outlier = changedSource(xml => xml.replace(/<c:style val="\d+"/u, '<c:style val="54"'));
  assert.equal(query(outlier).styleAccess.source,'out-of-range');
  outlier.apply(repair);
  const reopened = open(name,outlier.serialize());
  assert.equal(query(reopened).appearance.style,54);
  reopened.close();
  outlier.close();
});
