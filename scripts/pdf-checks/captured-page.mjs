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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { archivedPage, body, capture, identifier, postType, title } from './support/captured-page.mjs';
import { compareFileEdit, comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { environmentBonds } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { readPdfDocumentBuffer } = await engine('pdfEngine');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const { pdfDict: d } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const Title = 'Reviewed North Loop web capture', renamed = 'North Loop capture proof';

function colors({ native, reference }) {
  for (const surface of [native, reference]) {
    const context = surface.getContext('2d');
    const pixel = (x, y) => Array.from(context.getImageData(x, y, 1, 1).data);
    assert.deepEqual(pixel(46, 230), [18, 74, 134, 255]);
    assert.deepEqual(pixel(140, 209), [240, 165, 43, 255]);
  }
}

async function verify(path, manifest, image, html, documentTitle, setTitle) {
  const bytes = readFileSync(path), tree = parse(bytes), { model } = tree;
  const preview = await readPdfDocumentBuffer(path, bytes, { environmentBonds });
  assert.equal(preview.version, '1.7');
  assert.ok(preview.pages[0].text.includes(title));
  assert.equal(preview.documentInfo.Title, documentTitle);
  const { aliases, url, imageUrl, postedBodySha256 } = manifest;
  const capture = preview.catalogResources.webCapture;
  assert.equal(capture.version, 1);
  assert.deepEqual(capture.commands, [{ url: aliases[0], levels: 1,
    ...(postedBodySha256 && { method: 'POST', contentType: postType, payloadStorage: 'stream' }) }]);
  assert.equal(capture.sets.length, 2);
  const page = capture.sets.find(item => item.subtype === 'SPS');
  assert.equal(page.title, setTitle);
  assert.deepEqual(page.sources[0].chains, [aliases]);
  assert.equal(page.sources[0].url, url);
  assert.equal(capture.sets.find(item => item.subtype === 'SIS').sources[0].url, imageUrl);
  const { Names, SpiderInfo } = model.catalog.entries;
  const { URLS, IDS } = model.resolve(Names).entries;
  const entries = tree => {
    const values = model.resolve(tree).entries.Names;
    return new Map(values.flatMap((key, i) => i % 2 ? [] : [[key, values[i + 1]]]));
  };
  const urls = entries(URLS), ids = entries(IDS);
  assert.equal(urls.size, 4);
  assert.equal(ids.size, 2);
  const ref = urls.get(url);
  assert.equal(model.resolve(ref).entries.S.value, 'SPS');
  for (const alias of aliases) assert.deepEqual(urls.get(alias), ref);
  const imageId = identifier(image), pageId = identifier(Buffer.concat([html, imageId]));
  assert.deepEqual(ids.get(imageId.toString('latin1')), urls.get(imageUrl));
  assert.deepEqual(ids.get(pageId.toString('latin1')), ref);
  const [command] = model.resolve(SpiderInfo).entries.C;
  const { P, CT, F } = model.resolve(command).entries;
  if (postedBodySha256) {
    assert.deepEqual([F, CT], [5, postType]);
    const payload = decode(model.objects, model.resolve(P));
    assert.deepEqual(payload, body);
    assert.equal(sha(payload), postedBodySha256);
  } else assert.deepEqual([F, P, CT], [1, undefined, undefined]);
  return { bytes, tree, capture, ref };
}

async function review(label, file, path, input, manifest, image, html) {
  const { before, after, output } = await compareFileEdit({ file, path, input, label, edit(doc) {
    checkedEdit(doc, { operation: 'setMetadata', values: { Title } });
  } });
  const original = await verify(path, manifest, image, html, title, title);
  const { capture, ref, tree, bytes } = await verify(output, manifest, image, html, Title, title);
  assert.deepEqual(capture, original.capture);
  const value = d({ ...tree.model.resolve(ref).entries, T: renamed });
  const changed = compile(mutate(tree, { objects: [{ ref, value }] }));
  assert.deepEqual(changed.subarray(0, bytes.length), bytes);
  const next = join(out, label + '-renamed.pdf');
  writeFileSync(next, changed);
  const updated = await verify(next, manifest, image, html, Title, renamed);
  const sets = capture.sets.map(item => item.subtype === 'SPS' ? { ...item, title: renamed } : item);
  assert.deepEqual(updated.capture, { ...capture, sets });
  const revised = await comparePage(next, updated.tree, label + '-renamed');
  for (const stage of [before, after, revised]) {
    colors(stage);
    assert.deepEqual(stage.rendered, before.rendered);
  }
  assert.deepEqual(readFileSync(path), input);
  save(label + '-capture', { file, capture, renamed: updated.capture, sha: sha(changed), rendered: revised.rendered });
  return before.rendered;
}

for (const [method, dir] of [['GET', 'arlington-authored-web-capture/'], ['POST', 'arlington-v002-web-post/']]) {
  test(method + ' web capture preserves redirect aliases, image and page sets through two edits', async () => {
    const manifest = JSON.parse(sample(dir + 'manifest.json'));
    const file = dir + manifest.filename;
    const input = sample(file), html = sample(dir + 'north-loop.html'), image = sample(dir + 'diagram.png');
    assert.equal(sha(input), manifest.sha256);
    assert.equal(sha(html), manifest.htmlSha256);
    assert.equal(sha(image), manifest.imageSha256);
    assert.equal(manifest.postedBodySha256, method === 'POST' ? sha(body) : undefined);
    const label = method.toLowerCase();
    const archived = await review(label, file, join(fixtures, file), input, manifest, image, html);
    const current = await capture(method === 'POST');
    assert.deepEqual(current.image, image);
    assert.deepEqual(current.html, html);
    const fresh = await archivedPage(current), name = label + '-generated';
    const path = join(out, name + '.pdf');
    writeFileSync(path, fresh);
    writeFileSync(join(out, name + '.html'), current.html);
    writeFileSync(join(out, name + '.png'), current.image);
    save(name + '-manifest', { ...current.manifest, filename: name + '.pdf', sha256: sha(fresh), requests: current.records });
    const rendered = await review(name, name + '.pdf', path, fresh, current.manifest, current.image, current.html);
    assert.deepEqual(rendered, archived);
  });
}
