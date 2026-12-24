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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { once } from 'node:events';
import { createServer } from 'node:http';
import { deflateSync } from 'node:zlib';
import { canvas } from './raster.mjs';
import { sha } from './runtime.mjs';

const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');

export const title = 'North Loop inspection portal';
export const body = Buffer.from(JSON.stringify({ gate: 12, view: 'inspection', language: 'en-GB' }));
export const postType = 'application/json';
const summary = 'Review gate 12 clearance before night dispatch.';
const date = 'D:20261203091000Z';
const pageType = 'text/html; charset=UTF-8';
const width = 64, height = 40;
const routes = ['/start', '/latest', '/north-loop.html', '/diagram.png'];

export async function capture(post) {
  const page = Buffer.from('<!doctype html><html lang="en"><meta charset="utf-8"><title>' + title
    + '</title><body><h1>' + title + '</h1><p>' + summary + '</p><img src="/diagram.png" alt="Gate 12"></body></html>');
  const surface = canvas.createCanvas(width, height), context = surface.getContext('2d');
  context.fillStyle = '#124a86';
  context.fillRect(0, 0, width, height);
  context.fillStyle = '#f0a52b';
  context.fillRect(22, 8, 26, 24);
  const png = surface.toBuffer('image/png');
  const records = [];
  const server = createServer(async (req, res) => {
    const i = routes.indexOf(req.url);
    if (i < 0) return res.writeHead(404).end();
    const chunks = [];
    for await (const chunk of req) chunks.push(chunk);
    const posted = post && i < 3;
    if (req.method !== (posted ? 'POST' : 'GET') || (posted && req.headers['content-type'] !== postType)
        || !Buffer.concat(chunks).equals(posted ? body : Buffer.alloc(0))) return res.writeHead(400).end();
    records.push({ url: req.url, method: req.method });
    if (i < 2) return res.writeHead(post ? 307 : 302, { Location: routes[i + 1] }).end();
    res.writeHead(200, { 'Content-Type': i === 2 ? pageType : 'image/png' }).end(i === 2 ? page : png);
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  try {
    const [start, latest, url, imageUrl] = routes.map(path => 'http://127.0.0.1:' + server.address().port + path);
    const signal = AbortSignal.timeout(8000);
    const response = await fetch(start, { signal, headers: { Accept: 'text/html', ...(post && { 'Content-Type': postType }) },
      ...(post && { method: 'POST', body }) });
    assert.equal(response.status, 200);
    assert.equal(response.redirected, true);
    assert.equal(response.url, url);
    const html = Buffer.from(await response.arrayBuffer());
    assert.deepEqual(html, page);
    const image = Buffer.from(await (await fetch(imageUrl, { signal })).arrayBuffer());
    assert.deepEqual(image, png);
    assert.deepEqual(records, routes.map((url, i) => ({ url, method: post && i < 3 ? 'POST' : 'GET' })));
    const manifest = { aliases: [start, latest], url, imageUrl, htmlSha256: sha(html), imageSha256: sha(image),
      ...(post && { postedBodySha256: sha(body) }) };
    return { html, image, records, manifest };
  } finally {
    const closed = once(server, 'close');
    server.close();
    server.closeAllConnections();
    await closed;
  }
}

// The SpiderContentSet identifier is the 16-byte digest prescribed by the archive format.
export const identifier = data => createHash('md5').update(data).digest();
const hex = data => ({ kind: 'hex-bytes', data });
const names = pairs => d({ Names: pairs.sort(([a], [b]) => Buffer.compare(a, b)).flatMap(([key, value]) => [hex(key), value]) });
const compressed = (data, entries = {}) => pdfStream(deflateSync(data), { ...entries, Filter: n('FlateDecode') });

export async function archivedPage({ manifest: { aliases, url, imageUrl, postedBodySha256 }, image, html }) {
  const surface = canvas.createCanvas(width, height), context = surface.getContext('2d');
  context.drawImage(await canvas.loadImage(image), 0, 0);
  const rgb = Buffer.from(context.getImageData(0, 0, width, height).data.filter((_, i) => i % 4 !== 3));
  const post = !!postedBodySha256, command = ref(post ? 8 : 7);
  const page = ref(command.objectNumber + 1), diagram = ref(page.objectNumber + 1);
  const URLS = ref(diagram.objectNumber + 1), IDS = ref(URLS.objectNumber + 1);
  const imageId = identifier(image), pageId = identifier(Buffer.concat([html, imageId]));
  const text = '1 g 0 0 460 320 re f .09 .20 .34 rg 0 238 460 82 re f 1 g BT /F 22 Tf 30 265 Td (' + title
    + ') Tj ET .09 .20 .34 rg BT /F 13 Tf 30 204 Td (' + summary + ') Tj ET q 256 0 0 160 30 25 cm /Diagram Do Q';
  const objects = [
    d({ Type: n('Catalog'), Pages: ref(2), Lang: 'en-GB', SpiderInfo: d({ V: 1, C: [command] }), Names: d({ URLS, IDS }) }),
    d({ Type: n('Pages'), Count: 1, Kids: [ref(3)] }),
    d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 460, 320], ID: hex(pageId),
      Resources: d({ Font: d({ F: ref(4) }), XObject: d({ Diagram: ref(5) }) }), Contents: ref(6) }),
    d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }),
    compressed(rgb, { Type: n('XObject'), Subtype: n('Image'), Width: width, Height: height,
      ColorSpace: n('DeviceRGB'), BitsPerComponent: 8, ID: hex(imageId) }),
    pdfStream(Buffer.from(text), {}), ...(post ? [compressed(body)] : []),
    d({ URL: aliases[0], L: 1, F: post ? 5 : 1, H: 'Accept: text/html\r\n', ...(post && { P: ref(7), CT: postType }),
      S: d({ G: d({ PageWidth: 460, PageHeight: 320 }), C: d({ 'Mokrew:PrintCapture:1.0:text/html': d({ UseImages: true }) }) }) }),
    d({ Type: n('SpiderContentSet'), S: n('SPS'), ID: hex(pageId), O: [ref(3)],
      SI: d({ AU: d({ U: url, C: [aliases] }), TS: date, E: 'D:20270103091000Z', S: 0, C: command }),
      CT: pageType, TS: date, T: title, TID: hex(identifier(title + '\n' + summary)) }),
    d({ Type: n('SpiderContentSet'), S: n('SIS'), ID: hex(imageId), O: [ref(5)], R: 72,
      SI: d({ AU: imageUrl, TS: date }), CT: 'image/png', TS: date }),
    names([...[...aliases, url].map(href => [Buffer.from(href), page]), [Buffer.from(imageUrl), diagram]]),
    names([[pageId, page], [imageId, diagram]]), d({ Title: title, CreationDate: date }),
  ];
  return createPdfFile(objects.map((value, i) => ({ ref: ref(i + 1), value })), ref(1), ref(objects.length), '1.7');
}
