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
import { openSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire, syncBuiltinESMExports } from 'node:module';
import { join } from 'node:path';
import test from 'node:test';
import { paintPage } from './support/raster.mjs';
import { engine, out, parse, read, sample, save, sha } from './support/runtime.mjs';

const { extractPdfActionRegistry } = await engine('document/pdfActionRegistry');
const require = createRequire(import.meta.url);
const cases = [
  'pdf-64-passive-action-trigger-atlas.pdf', 'comparison-64-historical-pdf12-actions.pdf',
  'pdf-04-annotations-and-attachment.pdf', 'pdf-13-actions-and-annotation-properties.pdf',
  'pdf-68-passive-media-and-print-annotations.pdf', 'pdf-50-canal-native-links-bookmarks-and-text.pdf',
];
const scopes = ['overview', 'annotations', 'attachments', 'fields', 'text', 'objects', 'search', 'diagnostics'];

function intercept(mock, events, watched) {
  function watch(label, target, names) {
    for (const key of names.split(' ')) {
      const descriptor = Object.getOwnPropertyDescriptor(target, key);
      if (!descriptor?.writable || typeof descriptor.value !== 'function') continue;
      const service = label + '.' + key;
      mock.method(target, key, () => {
        events.push(service);
        throw new Error('Unexpected host call while reading PDF ' + service);
      });
      watched.push(service);
    }
  }
  const io = 'open readFile createReadStream writeFile createWriteStream appendFile readdir rename unlink exists access stat lstat realpath readlink';
  watch('fs', require('node:fs'), io + ' ' + io.split(' ').map(key => key + 'Sync').join(' '));
  watch('fs/promises', require('node:fs/promises'), io);
  for (const mod of ['net', 'tls', 'http', 'https', 'http2', 'dns', 'dns/promises', 'dgram']) {
    watch(mod, require('node:' + mod), 'createConnection connect get request lookup resolve createSocket createServer');
  }
  watch('net.Socket', require('node:net').Socket.prototype, 'connect');
  watch('child_process', require('node:child_process'), 'spawn spawnSync fork exec execSync execFile execFileSync');
  watch('worker_threads', require('node:worker_threads'), 'Worker');
  watch('global', globalThis, 'fetch WebSocket');
  syncBuiltinESMExports();
}

test('Passive actions, attachments and links stay inert during AST reads and page rendering', async ({ mock }) => {
  const inputs = [...cases, ...process.argv.slice(2)];
  const sources = inputs.map((file, i) => i < cases.length ? sample(file) : readFileSync(file));
  const broken = sample('comparison-35-pages-inner-count-mismatch.pdf');
  const watched = [], events = [], frames = [], reports = [];
  let control;
  try {
    intercept(mock, events, watched);
    for (const service of ['fs.openSync', 'fs/promises.readFile', 'global.fetch', 'net.Socket.connect',
      'child_process.spawn', 'worker_threads.Worker']) assert.ok(watched.includes(service), service);
    assert.throws(() => openSync(), /Unexpected host call while reading PDF fs\.openSync/u);
    control = events.splice(0);
    assert.deepEqual(control, ['fs.openSync']);
    for (const [i, name] of inputs.entries()) {
      if (i === cases.length - 1) assert.throws(() => parse(broken), /Count at object 7 0/u);
      const ast = parse(sources[i], { documentId: 'passive-' + i });
      const registry = extractPdfActionRegistry(ast.model);
      const types = new Set();
      for (const { action } of registry.actions) {
        types.add(action.type);
        for (const link of action.linkedActions ?? []) if (link.action?.type) types.add(link.action.type);
      }
      if (!i) {
        assert.equal(types.size, 20);
        for (const key of ['Launch', 'URI', 'JavaScript', 'SubmitForm', 'GoToR']) assert.ok(types.has(key));
      }
      if (i === 1) assert.deepEqual([...types].sort(), ['NOP', 'SetState']);
      const counts = {};
      for (const scope of scopes) {
        const result = read(ast, scope === 'search' ? { scope, query: 'CANAL' } : { scope });
        counts[scope] = result.items?.length ?? result.pages?.length ?? 0;
      }
      if (i === 2) assert.ok(counts.attachments > 0);
      if (i === cases.length - 1) assert.ok(counts.text > 0);
      // Exercise the passive reader with no host bonds. The normal raster
      // helper otherwise grants file access for installed font resolution.
      const { canvas } = await paintPage(name, ast, 1, .4, null);
      const image = canvas.toBuffer('image/png');
      assert.ok(image.length > 150 && canvas.width > 45);
      frames.push(image);
      reports.push({ name, sha: sha(sources[i]), actions: [...types].sort(), counts,
        width: canvas.width, height: canvas.height, render: sha(image) });
      assert.deepEqual(events, []);
    }
  } finally {
    mock.restoreAll();
    syncBuiltinESMExports();
    save('passive', { watched, control, events, reports });
    frames.forEach((bytes, i) => writeFileSync(join(out, 'page-' + i + '.png'), bytes));
  }
  assert.deepEqual(events, []);
  assert.equal(reports.length, inputs.length);
});
