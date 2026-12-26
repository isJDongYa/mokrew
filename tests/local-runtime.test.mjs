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
import { randomUUID } from 'node:crypto';
import { once } from 'node:events';
import { copyFileSync, mkdirSync, mkdtempSync, readdirSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { installation } from '../dist/tree/node_modules/@mokrew/tree/dist/installation.js';
import { connectLocal, storagePaths } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';

async function localRuntime(t, respond) {
  const root = mkdtempSync(join(tmpdir(), 'mk-ipc-'));
  const paths = storagePaths(root);
  const socket = process.platform === 'win32' ? '\\\\.\\pipe\\mokrew-test-' + randomUUID() : join(root, 'mk.sock');
  const server = createServer(async (request, response) => {
    let body = '';
    for await (const chunk of request) body += chunk;
    const action = request.url === '/api/events' ? 'events' : JSON.parse(body).action;
    respond(request, response, action);
  });
  t.after(async () => {
    server.closeAllConnections();
    await new Promise(resolve => server.close(resolve));
    rmSync(root, { recursive: true, force: true });
  });
  server.listen(socket);
  await once(server, 'listening');
  mkdirSync(paths.run);
  mkdirSync(paths.credentials, { recursive: true });
  writeFileSync(paths.address, JSON.stringify({ pid: process.pid, socket }));
  writeFileSync(paths.connection, 'fixture-token');
  const client = await connectLocal(root);
  assert.ok(client);
  t.after(() => client.close());
  return client;
}

test('local status and subscription survive the server retiring the previous pipe just before a write', async t => {
  const sockets = [];
  const cursor = { tree: 'tree', boot: 'boot', sequence: 1 };
  const client = await localRuntime(t, (request, response, action) => {
    sockets.push(request.socket);
    if (action === 'events') response.end('data: ' + JSON.stringify(cursor) + '\n\n');
    else response.end(JSON.stringify({ result: action }));
  });
  assert.equal(await client.call('runtime.ssh.status'), 'runtime.ssh.status');
  // Retire the idle peer after the client has selected its connection, before
  // Node flushes the pending request. No timers or platform-specific sleeps.
  const status = client.call('runtime.status');
  sockets.at(-1).destroy();
  assert.equal(await status, 'runtime.status');
  const events = [];
  const subscription = client.subscribe(event => events.push(event), AbortSignal.timeout(4000));
  sockets.at(-1).destroy();
  await subscription;
  assert.deepEqual(events, [cursor]);
  assert.equal(new Set(sockets).size, 4);
});

test('a local write whose reply was lost fails once and is never replayed on reconnection', async t => {
  const actions = [];
  const client = await localRuntime(t, (request, response, action) => {
    actions.push(action);
    if (action === 'fixture.write') request.socket.destroy();
    else response.end(JSON.stringify({ result: action }));
  });
  await assert.rejects(client.call('fixture.write'));
  assert.equal(await client.call('runtime.status'), 'runtime.status');
  assert.deepEqual(actions, ['runtime.status', 'fixture.write', 'runtime.status']);
});

test('startup rejects even correctly hashed materials reached through an external directory link', t => {
  const root = mkdtempSync(join(tmpdir(), 'mk-root-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const source = resolve('dist/tree');
  for (const file of readdirSync(source, { withFileTypes: true })) {
    if (file.isFile()) copyFileSync(join(source, file.name), join(root, file.name));
    if (file.isDirectory()) symlinkSync(join(source, file.name), join(root, file.name),
      process.platform === 'win32' ? 'junction' : 'dir');
  }
  assert.throws(() => installation(root), /发行材料路径越界/);
});
