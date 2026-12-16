// P055. Accept either the original test fixture or the External Save As result.
// The external workbook is absent. Only the native cached chart title may change.
import assert from 'node:assert/strict';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';
import { changedParts, runHandoff, sha256 } from './pptx-external-agent-roundtrip.mjs';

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
  const rel = Object.keys(first).find(name => name.endsWith('.rels') && Buffer.from(first[name]).toString().includes(external));
  assert.ok(rel);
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
await runHandoff(resolve(process.argv[2]), resolve(process.argv[3]), {
  command: () => ({ kind: 'presentation.setChartTitle', slideId: '257', shapeId: '2', text: title }),
  inspect, packageCheck, saveAs: process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1',
});
