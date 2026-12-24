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

export async function compareScopes(context) {
  await readScopes(context, [['source047', 'rotated', 3], ['source089', 'resaved089', 6]]);
  check(context.log);
}

export async function readScopes({ log, keys, open, close, read, view, readOnly, paginate }, pairs, wholeDeck = false) {
  const sizes = Object.fromEntries(pairs.flatMap(([a, b, pages]) => [[a, pages], [b, pages]]));
  const directions = pairs.flatMap(([a, b]) => [[a, b], [b, a]]);
  Object.assign(log, { docs: {}, directions: {} });
  const docs = {};
  for (const key of keys) {
    const { id, path } = await open(key);
    const { document, content } = await read({ id, pptx: { scope: 'slides', limit: 100 } });
    assert.deepEqual(view(document), readOnly);
    const { snapshot, pptx } = content;
    docs[key] = { path, id, snapshot };
    const info = log.docs[key] = { first: view(document), snapshot, pages: [] };
    const n = pptx.slides.total;
    assert.equal(n, sizes[key]);
    for (let page = 1; page <= n; page++) {
      const r = await read({ id, pptx: { scope: 'slide', snapshot, page, limit: 100 } });
      assert.deepEqual(view(r.document), readOnly);
      assert.equal(r.content.snapshot, snapshot);
      const { shapes, slide } = r.content.pptx;
      assert.equal(shapes.items.length, shapes.total);
      const items = shapes.items.map(s => ({ id: s.shapeId, group: s.groupPath, name: s.name, type: s.type, bounds: s.bounds }));
      info.pages.push({ slideId: slide.slideId, page, shapes: items });
    }
  }
  for (const [from, to] of directions) {
    const a = docs[from], b = docs[to], key = from + '->' + to;
    const audit = log.directions[key] = { pages: [], ids: [] };
    const query = async (opts = {}, top = {}) => {
      const r = await read({
        id: b.id, ...top, pptx: {
          scope: 'comparison', against: { id: a.id },
          snapshot: b.snapshot, baselineSnapshot: a.snapshot, limit: 100, ...opts
        }
      });
      assert.deepEqual(view(r.document), readOnly);
      assert.deepEqual(view(r.baseline), readOnly);
      assert.equal(r.content.snapshot, b.snapshot);
      const t = r.content.pptx;
      assert.equal(t.current.snapshot, b.snapshot);
      assert.equal(t.baseline.snapshot, a.snapshot);
      assert(t.differences.items.every(x => !x.restore));
      return t;
    };
    const all = audit.all = await query();
    assert.equal(all.differences.items.length, all.differences.total);
    if (wholeDeck) {
      audit.noStyle = await query({ ignoreStyles: true });
      audit.windows = await paginate(query, all, 5);
    }
    const objects = new Map();
    for (const doc of [log.docs[from], log.docs[to]]) for (const { slideId, shapes } of doc.pages) for (const s of shapes) {
      if (!objects.has(s.id)) objects.set(s.id, new Set());
      objects.get(s.id).add(slideId);
    }
    for (const { page, slideId } of log.docs[to].pages) {
      const selected = await query({ page });
      const pageQuery = await query({}, { page });
      const idQuery = await query({ slideId });
      const windows = await paginate(opts => query({ page, ...opts }), selected, 3);
      assert.equal(selected.slideId, slideId);
      assert.deepEqual(selected, pageQuery);
      assert.deepEqual(selected, idQuery);
      assert(selected.differences.items.every(x => x.slideId === slideId));
      audit.pages.push({ page, slideId, selected, pageQuery, idQuery, windows });
    }
    for (const [shapeId, owners] of [...objects, ['9999999', new Set()]]) {
      const result = { shapeId, owners: [...owners], explicit: [] };
      audit.ids.push(result);
      for (const slideId of owners) {
        const page = log.docs[to].pages.find(p => p.slideId === slideId)?.page;
        assert(page);
        const byPage = await query({ page, shapeId }), byId = await query({ slideId, shapeId });
        assert.deepEqual(byPage, byId);
        assert.equal(byId.slideId, slideId);
        assert(byId.differences.items.every(x => x.slideId === slideId && x.shapeId === shapeId));
        result.explicit.push({ slideId, page, byPage, byId });
      }
      try { result.bare = await query({ shapeId }); }
      catch (e) {
        const expected = owners.size ? '多个幻灯片使用同一对象 ID，请指定页码或幻灯片 ID。' : '两份演示文稿中都未找到此对象，请重新选择。';
        if (owners.size === 1 || e.message !== expected) throw new Error('Unexpected comparison error for ' + shapeId);
        result.error = e.message;
      }
      if (owners.size === 1) assert.deepEqual(result.bare, result.explicit[0].byId);
      else assert(result.error && result.bare === undefined);
    }
    console.log(key, all.counts, audit.pages.map(p => p.selected.differences.total),
      audit.ids.map(r => [r.shapeId, r.owners.length, r.error ? 'rejected' : r.bare.differences.total].join(':')).join(' '));
  }
  for (const [key, { id, path, snapshot }] of Object.entries(docs)) {
    const { document, content } = await read({ id, pptx: { scope: 'slides', snapshot } });
    const info = log.docs[key];
    info.last = view(document);
    assert.deepEqual(info.first, info.last);
    assert.equal(content.snapshot, snapshot);
    await close(key, { id, path });
    info.noFileChange = true;
  }
}

// Derive the set of owning slides from each document_read projection, never
// from a predicted match or from the comparison result being tested.
function check(log) {
  const summary = log.checks = {
    pageRequests: 0, windows: 0,
    explicitQueries: 0, bareUnique: 0, repeated: 0, missing: 0, rejected: 0
  };
  for (const [route, test] of Object.entries(log.directions)) {
    const aux = route.includes('089');
    const reverse = route.startsWith('resaved089');
    assert.deepEqual(test.all.counts, aux
      ? { presentation: 3, extension: 20, slide: 7, theme: 1, timing: 1, 'theme-impact': 1 }
      : { presentation: 2, extension: 35, inheritance: 3, transform: 1 });
    const full = test.all.differences.items;
    if (aux) {
      const impact = full.find(x => x.kind === 'theme-impact').after;
      assert.equal(impact.count, 3);
      assert.deepEqual(impact.samples.map(x => [x.page, x.shapeId]), [[1, '3'], [3, '3'], [5, '3']]);
    }
    for (const entry of test.pages) {
      const { page, slideId, selected: s } = entry;
      summary.pageRequests += 3;
      summary.windows += entry.windows.length;
      const rows = s.differences.items;
      if (!aux) {
        assert.deepEqual(rows, full.filter(x => x.slideId === slideId));
        assert.equal(rows.length, [10, 8, 9][page - 1]);
        continue;
      }
      const expected = [3, 1, 3, 3, 3, 1][page - 1];
      assert.equal(rows.length, expected);
      const globals = rows.filter(x => x.kind === 'presentation');
      assert.deepEqual(globals.map(v => v.field), []);
      assert(!rows.some(x => x.kind === 'extension'));
      const own = rows.filter(x => x.kind === 'timing' || x.kind === 'slide');
      assert.deepEqual(own, full.filter(x => x.slideId === slideId));
      assert.equal(own[0].field, 'name');
      if (page === 4) assert.deepEqual(own.map(x => x.field ?? x.kind), ['name', 'transition', 'timing']);
      if ([1, 3, 5].includes(page)) {
        const theme = rows.find(r => r.kind === 'theme'), impact = rows.find(r => r.kind === 'theme-impact');
        assert.equal(theme.field, 'colorMap');
        assert.equal(theme.slideId, slideId);
        assert.equal(impact.slideId, slideId);
        assert.equal(impact.after.count, 1);
        assert.equal(impact.after.truncated, false);
        assert.deepEqual(impact.after.samples.map(x => [x.slideId, x.shapeId, x.field]), [[slideId, '3', 'fill']]);
      }
    }
    for (const entry of test.ids) {
      const { owners, shapeId, bare, error, explicit } = entry;
      for (const { page, slideId, byId } of explicit) {
        summary.explicitQueries += 2;
        const rows = byId.differences.items;
        if (!aux) {
          assert.deepEqual(rows, full.filter(x => x.slideId === slideId && x.shapeId === shapeId));
        } else if (shapeId === '3' && [1, 3, 5].includes(page)) {
          assert.equal(rows.length, 1);
          const [v] = rows;
          assert.equal(v.kind, 'appearance');
          assert.equal(v.field, 'fill');
          assert.equal(v.inheritedFromTheme, 'ppt/theme/theme1.xml');
          const expected = ['#B23E35', '#1A63A7'];
          assert.deepEqual([v.before.color, v.after.color], reverse ? expected.reverse() : expected);
          assert.equal(v.before.scheme, 'accent1');
          assert.equal(v.after.scheme, 'accent1');
        } else assert.equal(rows.length, 0);
      }
      if (owners.length === 1) {
        summary.bareUnique++;
        assert.equal(shapeId, '9');
        assert.deepEqual(owners, ['256']);
        assert(!error);
        assert.equal(bare.slideId, '256');
        assert.equal(bare.differences.items[0].name, 'a16:creationId');
      } else {
        if (owners.length) summary.repeated++; else summary.missing++;
        summary.rejected++;
      }
    }
  }
  assert.equal(summary.pageRequests, 54);
  assert.equal(summary.explicitQueries, 156);
  assert.deepEqual([summary.bareUnique, summary.repeated, summary.missing, summary.rejected],
    [2, 20, 4, 24]);
}
