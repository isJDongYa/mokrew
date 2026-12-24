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
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { documentSamples } from '../document-check.mjs';
import { referenceCases } from '../pptx-handoff-references.mjs';
import { unzipSync } from 'fflate';
import { changedParts, runHandoff, sha256 } from '../pptx-external-agent-roundtrip.mjs';

const { sample, fixtures, output } = documentSamples('pptx', 'agent-linked-chart');
const oldTitle = 'Linked supply forecast';
const title = 'Linked supply forecast · P055 local';
const external = 'source-books/linked-chart-supply.xlsx';
const inspect = async (read, changed) => {
  const chart = async slideId => (await read({ scope: 'chart', slideId, shapeId: '2', seriesIndex: 0 })).chart;
  const embedded = await chart('256');
  const linked = await chart('257');
  assert.equal(embedded.source.kind, 'embedded');
  assert.equal(linked.source.kind, 'external');
  assert.equal(linked.source.target, external);
  assert.equal(embedded.title, 'Embedded supply forecast');
  assert.equal(linked.title, changed ? title : oldTitle);
  for (const [item, values] of [[embedded, [14, 22, 18]], [linked, [21, 13, 29]]]) {
    assert.deepEqual(item.series.points.items.map(point => point.value), values);
    assert.deepEqual(item.series.points.items.map(point => point.category), ['Harbor', 'Hills', 'Depot']);
    assert.deepEqual(item.series.points.items.map(point => point.index), [0, 1, 2]);
  }
  return { embedded: embedded.source, linked: linked.source, title: linked.title, points: linked.series.points.items };
};
function packageCheck(original, output, state) {
  const first = unzipSync(original), last = unzipSync(output);
  const links = Object.keys(first).filter(name => name.endsWith('.rels') && Buffer.from(first[name]).toString().includes(external));
  assert.equal(links.length, 1);
  const [rel] = links;
  const part = rel.replace('/_rels/', '/').slice(0, -5);
  assert.deepEqual(changedParts(original, output), [part]);
  const workbook = state.embedded.partPath;
  assert.equal(sha256(first[workbook]), sha256(last[workbook]));
  assert.deepEqual(last[rel], first[rel]);
  const xml = Buffer.from(last[part]).toString();
  assert.ok(xml.includes(title));
  const caches = bytes => Array.from(Buffer.from(bytes).toString().matchAll(/<c:(v|f)>(.*?)<\/c:\1>/gsu), m => m[2]);
  assert.deepEqual(caches(last[part]), caches(first[part]));
  assert.ok(caches(last[part]).includes('Sheet1!$B$2:$B$4'));
  return { changed: [part], rel, relationHash: sha256(last[rel]), workbook, workbookHash: sha256(last[workbook]), cache: caches(last[part]) };
}

const original = sample(referenceCases.P055);
const sources = [['source', join(fixtures, referenceCases.P055), sha256(original)]];
if (process.env.MOKREW_PPTX_LINKED_CHART_CONTROL) {
  const path = resolve(process.env.MOKREW_PPTX_LINKED_CHART_CONTROL);
  sources.push(['resaved', path, sha256(readFileSync(path))]);
}
for (const [name, input, digest] of sources) {
  let savedDigest;
  for (const saveAs of [false, true]) {
    const route = name + '-' + (saveAs ? 'copy' : 'save');
    test('P055 Agent edits only the cached linked chart title via ' + route, async () => {
      const path = join(output, route + '.pptx');
      await runHandoff(input, path, {
        command: () => ({ kind: 'presentation.setChartTitle', slideId: '257', shapeId: '2', text: title }),
        inspect, packageCheck, saveAs,
      });
      const record = JSON.parse(readFileSync(path + '.json'));
      assert.equal(record.input, digest);
      assert.equal(sha256(readFileSync(input)), digest);
      assert.equal(record.output, sha256(readFileSync(path)));
      savedDigest ??= record.output;
      assert.equal(record.output, savedDigest);
      assert.deepEqual(record.states.map(state => state.label), ['before', 'live', 'undo', 'redo', 'reopen']);
      assert.deepEqual(record.states.at(-1), { ...record.states[1], label: 'reopen', revision: 0 });
    });
  }
}
