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
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { readScopes } from './comparison-scopes.mjs';

export const imagePins = {
  input: '19ad0dab3fe06ffd20ff1f77c58da259774f36ee7339d3cc806dbcd337406c8a',
  resaved: '04f87078cd86b14c1fcd43bbf3211ee7d9d34d68c19c6b0fa1a95e73b5ec871b',
};

const digest = /^[a-f0-9]{64}$/u;
const address = /(?:https?:|ftp:|mailto:|file:|[?&][^=" ]+=)/iu;

// Ordinary links are readable to the caller. Replace them before recording
// any response. The Agent must return a digest for the external vector itself.
function protect(content, log) {
  for (const item of content.pptx?.differences?.items ?? []) {
    if (item.kind !== 'link') continue;
    for (const side of ['before', 'after']) {
      const value = item[side];
      if (item.field === 'pictureSources.vectorLink') {
        if (value !== null && (Object.keys(value).join() !== 'sha256' || !digest.test(value.sha256)))
          throw new Error('External vector comparison must return only a digest');
      } else {
        if (item.slideId !== '256' || !['8', '11'].includes(item.shapeId) ||
            !['externalSource', 'pictureSources.link'].includes(item.field) || typeof value !== 'string')
          throw new Error('Unexpected regular link projection');
        item[side] = { redactedByVerifier: true, type: 'string', length: value.length, sha256: sha256(value) };
        log.ordinaryLinkFieldsProtected++;
      }
    }
  }
  if (address.test(JSON.stringify(content))) throw new Error('Unexpected URI in comparison data');
}

export async function compareImages(context) {
  const { log } = context;
  log.ordinaryLinkFieldsProtected = 0;
  const read = async request => {
    let result;
    try { result = await context.read(request); }
    catch (error) {
      if (address.test(error.message)) throw new Error('Unexpected URI in read error');
      throw error;
    }
    protect(result.content, log);
    return result;
  };
  await readScopes({ ...context, read }, [['input', 'resaved', 2]], true);
  assert(log.ordinaryLinkFieldsProtected > 0);

  const image = (key, id) => log.docs[key].pages[1].shapes.find(s => s.id === id);
  for (const id of ['8', '11']) {
    assert.equal(image('input', id).type, 'image');
    assert.deepEqual(image('input', id), image('resaved', id));
  }
  assert.notDeepEqual(image('input', '8').bounds, image('input', '11').bounds);

  log.checks = {};
  for (const [key, audit] of Object.entries(log.directions)) {
    log.checks[key] = checkDirection(audit, key === 'resaved->input');
  }
  const resources = key => log.directions[key].all.differences.items
    .filter(row => row.kind === 'link' || row.kind.startsWith('resource-'));
  const reverse = resources('resaved->input');
  for (const row of resources('input->resaved')) {
    const other = reverse.find(r => r.slideId === row.slideId && r.shapeId === row.shapeId && r.field === row.field);
    assert.equal(row.kind, other.kind);
    assert.deepEqual(row.before, other.after);
    assert.deepEqual(row.after, other.before);
  }
}

// Whole-deck matching infers page 2 from the frame. An explicit selection
// must report that the stable slide ID, rather than the frame, made the match.
function selected(row) {
  if (row.slideId !== '257' || row.slideBasis === undefined) return row;
  assert.equal(row.slideBasis, 'structure-and-position');
  return { ...row, slideBasis: 'selected-slide-id' };
}

function checkDirection(audit, reverse) {
  const rows = audit.all.differences.items;
  assert.deepEqual(audit.all.counts, {
    presentation: 2, extension: 39, inheritance: 2, 'resource-path': 5, 'resource-content': 3, link: 5,
  });
  assert.deepEqual(audit.noStyle.differences.items, rows.filter(x => x.kind !== 'inheritance'));
  assert(!rows.some(row => row.kind.endsWith('-ambiguous')));
  for (const page of audit.pages) {
    assert.deepEqual(page.selected.differences.items, rows.filter(x => x.slideId === page.slideId).map(selected));
  }
  for (const { shapeId, explicit } of audit.ids) for (const { slideId, byId } of explicit) {
    const expected = rows.filter(row => row.slideId === slideId && row.shapeId === shapeId).map(selected);
    assert.deepEqual(byId.differences.items, expected);
  }

  const pair = (before, after) => reverse ? [after, before] : [before, after];
  function one(page, id, field, kind) {
    const found = rows.filter(x => x.slideId === String(255 + page) && x.shapeId === id && x.field === field);
    assert.equal(found.length, 1, field);
    const [row] = found;
    assert.equal(row.kind, kind);
    assert.equal(row.previousShapeId, id);
    assert.deepEqual(row.groupPath, []);
    assert.equal(row.basis, 'named-picture-and-position');
    return row;
  }
  function resource(page, id, field, kind, before, after, roles) {
    const row = one(page, id, field, kind);
    assert.deepEqual([row.before, row.after], pair(before, after));
    if (roles) assert.deepEqual([row.beforeIsFallback, row.afterIsFallback], pair(...roles));
    else assert(!('beforeIsFallback' in row || 'afterIsFallback' in row));
  }
  const file = (name, sha256) => ({ resource: 'ppt/media/' + name, sha256 });
  const rename = (a, b, hash) => [file(a, hash), file(b, hash)];
  const fallback = '402a37bca4b267ad2e45e5bc9059e81bc7e23528276a61c91b0a30df65717256';
  const png6 = '8d21281f3153e54adfea8d12844242d5cf0aa11af76137fd90adbc9f505dd029';
  const vector = rename('route-original.svg', 'image2.svg', '6e6c796d8613dc23f317294e4ec76fd1bf020e42bbdd2319e155af307bc131f8');
  const oldFallback = file('route-fallback.png', fallback);
  resource(1, '5', 'resourceId', 'resource-path', oldFallback, file('image1.png', fallback), [true, true]);
  resource(1, '5', 'vector', 'resource-path', ...vector);
  resource(1, '8', 'resourceId', 'resource-path',
    ...rename('supplier-preview.png', 'image3.png', '1d900e42737cc4bba22f2a6911c1a5d8918e1a662832f54a104dbb9b21fe37eb'));
  resource(2, '5', 'resourceId', 'resource-path',
    ...rename('rendition.png', 'image4.png', '15bb071fdf2827d8f248f97901430d7e85c1f526d655ad69eafe37cbeecf2320'));
  resource(2, '5', 'original', 'resource-content',
    file('photo-source.png', '01f9217f9a45a44d74fb5712af0b5e73cf3bb1664b6dd484bf7e8bc6300c4a7f'), null);
  resource(2, '8', 'vector', 'resource-path', ...vector);
  resource(2, '8', 'resourceId', 'resource-content', oldFallback, file('image6.png', png6), [true, true]);
  resource(2, '11', 'resourceId', 'resource-content', oldFallback, null, [true, false]);

  for (const id of ['8', '11']) {
    const direct = one(1, id, 'externalSource', 'link');
    const ref = one(1, id, 'pictureSources.link', 'link');
    for (const side of ['before', 'after']) {
      assert.deepEqual(direct[side], ref[side]);
      assert.equal(direct[side].redactedByVerifier, true);
      assert.equal(direct[side].type, 'string');
      assert.match(direct[side].sha256, digest);
    }
  }
  const link = one(2, '11', 'pictureSources.vectorLink', 'link');
  const hash = '9d0daae7dd7be79bae981eecdabe76b9136047ebf92e8a850aa9fedf51c712f9';
  assert.deepEqual([link.before, link.after], pair({ sha256: hash }, null));
  const pages = audit.pages.map(p => p.selected.differences.total);
  assert.deepEqual(pages, [22, 20]);
  return { total: rows.length, pages, windows: audit.windows.length, pageWindows: audit.pages.map(p => p.windows.length) };
}
