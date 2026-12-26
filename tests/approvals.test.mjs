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
import { execFileSync } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { rm } from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import { basename, join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { test } from 'node:test';
import { stripVTControlCharacters } from 'node:util';
import { versionOf } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-text.js';
import { approvalTargetLabel } from '../dist/tree/node_modules/@mokrew/contracts/dist/schema.js';
import { parseCmd } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/cmd-syntax.js';
import { inspectNativeRisk, inspectShellCommand } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/shell-risk.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

const windows = process.platform === 'win32';
const windowsSystem32 = windows ? join(process.env.SystemRoot ?? 'C:\\Windows', 'System32') : '';
const cmdPath = join(windowsSystem32, 'cmd.exe');

function text(content) {
  return [{ choices: [{ delta: { content } }] }, { choices: [{ delta: {}, finish_reason: 'stop' }] }];
}

function writeInput(path, content) {
  if (!existsSync(path)) return { path, content, mode: 'create' };
  return { path, content, mode: 'replace', version: versionOf(readFileSync(path)) };
}

async function fixture(t, browserHost, source = browserHost ? 'desktop' : 'cli') {
  const folder = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-approval-test-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(folder, 'default');
  const data = join(folder, 'data');
  let runtime;
  t.after(async () => {
    try { await runtime?.close(); } finally {
      if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
      else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
      await rm(folder, { recursive: true, force: true, maxRetries: 5 });
    }
  });
  runtime = new RunningTree(data, browserHost);
  const advertised = [];
  let calls = 0;
  const server = createServer(async (request, response) => {
    try {
      if (request.url === '/v1/models') {
        response.writeHead(200, { 'content-type': 'application/json' });
        response.end(JSON.stringify({ data: [{ id: 'approval-fixture', context_window: 32768, max_output_tokens: 2048 }] }));
        return;
      }
      const parts = [];
      for await (const chunk of request) parts.push(chunk);
      const body = JSON.parse(Buffer.concat(parts).toString());
      const last = body.messages.at(-1);
      let frames;
      if (last.role === 'tool') frames = text(JSON.parse(last.content).ok ? 'applied' : 'not applied');
      else if (!body.tools) frames = text('Approval fixture');
      else {
        const { name, input } = JSON.parse(last.content.split('\n\n[CURRENT PERMISSION MODE]\n')[0]);
        advertised.push(body.tools.map(item => item.function.name));
        // Even an uncooperative model can ask for a tool omitted in read-only mode.
        frames = [
          { choices: [{ delta: { tool_calls: [{ index: 0, id: 'approval-fixture-' + ++calls, type: 'function',
            function: { name, arguments: JSON.stringify(input) } }] } }] },
          { choices: [{ delta: {}, finish_reason: 'tool_calls' }] },
        ];
      }
      response.writeHead(200, { 'content-type': 'text/event-stream' });
      response.end(frames.map(frame => 'data: ' + JSON.stringify(frame) + '\n\n').join('') + 'data: [DONE]\n\n');
    } catch (error) {
      response.writeHead(500, { 'content-type': 'application/json' });
      response.end(JSON.stringify({ error: { message: error.message } }));
    }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => { server.close(); server.closeAllConnections(); });
  await runtime.dispatch('provider.set', { id: 'approval-fixture', protocol: 'openai-chat',
    url: 'http://127.0.0.1:' + server.address().port + '/v1', key: 'fake-key' });
  await runtime.dispatch('model.use', { modelId: 'approval-fixture' });
  const entry = (action, data) => runtime.dispatch(action, data, undefined, source);
  const pending = async request => {
    const end = Date.now() + (windows ? 45_000 : 14_000);
    while (Date.now() < end) {
      const state = await entry('message.receipt', { requestId: request.requestId });
      const turn = state.turn;
      if (turn?.status === 'waiting') {
        const call = turn.steps.flatMap(step => step.tools ?? []).find(tool => tool.state === 'permission');
        assert.ok(call, 'waiting turn exposes a pending tool call');
        assert.ok(call.authorization?.targets?.length, 'pending call exposes its operation targets');
        return { sessionId: request.sessionId, turnId: turn.id, callId: call.id, approvalId: call.authorization.id,
          targets: call.authorization.targets, once: call.authorization.once };
      }
      assert.ok(!turn || turn.status === 'running', 'expected a waiting turn, got ' + JSON.stringify(turn));
      await delay(25);
    }
    assert.fail('timed out waiting for authorization');
  };
  return {
    folder, advertised, entry, pending, approvals: () => runtime.snapshot().approvals,
    externalTerminals: () => runtime.tree.startById('mokrew.terminals').external,
    storedTurn: (sessionId, id) => runtime.store.read().sessions.find(session => session.id === sessionId).turns.find(turn => turn.id === id),
    async reopen(prepareSnapshot) {
      if (prepareSnapshot) runtime.store.write(prepareSnapshot);
      await runtime.close();
      runtime = new RunningTree(data, browserHost);
    },
    async workspace(name) {
      const path = join(folder, name);
      mkdirSync(path, { recursive: true });
      return entry('workspace.add', { path });
    },
    session: (workspace, mode, name) => entry('session.new', { workspace: workspace.id, permissionMode: mode, name }),
    async child(parent) {
      const result = await entry('session.new', { workspace: parent.workspaceId, permissionMode: parent.permissionMode,
        name: 'Child', systemPrompt: 'Independently check the file permission.' });
      runtime.store.write(next => { next.sessions.find(item => item.id === result.id).parentId = parent.id });
      return result;
    },
    send: (session, name, input) => entry('message.send', { session: session.id, text: JSON.stringify({ name, input }) }),
    finish: async request => {
      const { turn } = await runtime.dispatch('message.wait', { requestId: request.requestId }, AbortSignal.timeout(windows ? 60_000 : 18_000));
      assert.ok(turn);
      return turn;
    },
    decide: ({ sessionId, turnId, callId, approvalId }, decision, target, scope) => entry('approval.resolve', {
      sessionId, turnId, callId, approvalId, decision, target, scope,
    }),
  };
}

function firstResult(turn) {
  const call = turn.steps.flatMap(step => step.tools ?? [])[0];
  assert.ok(call?.result);
  return call.result;
}

test('file_delete respects read-only and denied agent approvals', async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('Trash');
  const path = join(workspace.path, 'keep.txt');
  writeFileSync(path, 'keep');
  const readOnly = await f.session(workspace, 'read-only', 'Read only');
  const blocked = await f.send(readOnly, 'file_delete', { path });
  assert.equal(firstResult(await f.finish(blocked)).ok, false);
  assert.equal(f.advertised.at(-1).includes('file_delete'), false);

  const approval = await f.session(workspace, 'approval', 'Approve trash');
  const requested = await f.send(approval, 'file_delete', { path });
  const pending = await f.pending(requested);
  assert.deepEqual(pending.targets, [{ kind: 'file', value: path }]);
  assert.equal(readFileSync(path, 'utf8'), 'keep');
  await f.decide(pending, 'deny');
  assert.equal(firstResult(await f.finish(requested)).ok, false);
  assert.equal(readFileSync(path, 'utf8'), 'keep');
});

test('remembered file and directory approvals respect independent chat and workspace scopes and can be revoked',
  { timeout: 120_000 }, async t => {
    const f = await fixture(t);
    const project = await f.workspace('Project');
    const other = await f.workspace('Other');
    const a = await f.session(project, 'approval', 'A');
    const b = await f.session(project, 'approval', 'B');
    const c = await f.session(other, 'approval', 'C');
    const readOnly = await f.session(project, 'read-only', 'Read only');
    const full = await f.session(project, 'full', 'Full access');
    const root = join(f.folder, 'external');
    mkdirSync(root);
    const lookalike = root + '-unrelated';
    mkdirSync(lookalike);
    const file = join(root, 'one.txt');
    const sibling = join(root, 'two.txt');
    const third = join(root, 'three.txt');
    const outsideDirectory = join(lookalike, 'one.txt');
    const write = (session, path, content) => f.send(session, 'file_write', writeInput(path, content));
    writeFileSync(file, 'untouched');
    const readonlyResult = firstResult(await f.finish(await write(readOnly, file, 'invalid write')));
    assert.equal(readonlyResult.ok, false);
    assert.match(readonlyResult.text, /只读/u);
    assert.equal(f.advertised.at(-1).includes('file_write'), false);
    assert.equal(readFileSync(file, 'utf8'), 'untouched');
    assert.equal(firstResult(await f.finish(await f.send(a, 'file_read', { path: file }))).text, 'untouched');

    const first = await write(a, file, 'approved file');
    const fileRequest = await f.pending(first);
    assert.deepEqual(fileRequest.targets.map(({ kind, value }) => ({ kind, value })), [{ kind: 'file', value: file }]);
    assert.equal(readFileSync(file, 'utf8'), 'untouched');
    assert.equal(f.advertised.at(-1).includes('file_write'), true);
    await assert.rejects(f.entry('message.send', { session: a.id, text: 'queued while waiting' }), /授权/u);
    await assert.rejects(f.entry('message.send', { session: a.id, turnId: fileRequest.turnId, mode: 'steer',
      text: 'steered while waiting' }), /授权/u);
    await assert.rejects(f.decide({ ...fileRequest, callId: 'wrong-call' }, 'allow', 'file', 'workspace'));
    await assert.rejects(f.decide({ ...fileRequest, approvalId: 'stale-card' }, 'allow', 'file', 'workspace'));
    await assert.rejects(f.decide(fileRequest, 'allow', 'operation', 'session'));
    assert.equal(readFileSync(file, 'utf8'), 'untouched');
    await f.decide(fileRequest, 'allow', 'file', 'session');
    assert.equal(firstResult(await f.finish(first)).ok, true);
    assert.equal(readFileSync(file, 'utf8'), 'approved file');
    assert.equal(f.approvals().length, 1);
    const [fileRule] = f.approvals();
    assert.equal(fileRule.sessionId, a.id);
    assert.equal(fileRule.target.value, file);
    assert.equal(fileRule.scope, 'session');
    assert.equal(firstResult(await f.finish(await write(a, file, 'reuse file'))).ok, true);
    assert.equal(f.approvals().length, 1);

    const unshared = await write(b, file, 'must not borrow chat grant');
    await f.decide(await f.pending(unshared), 'deny', 'file', 'session');
    assert.equal(firstResult(await f.finish(unshared)).ok, false);
    assert.equal(readFileSync(file, 'utf8'), 'reuse file');
    const child = await f.child(a);
    assert.equal(child.permissionMode, 'approval');
    const childWrite = await write(child, file, 'must not inherit a private grant');
    await f.decide(await f.pending(childWrite), 'deny', 'file', 'session');
    assert.equal(firstResult(await f.finish(childWrite)).ok, false);
    const second = await write(a, sibling, 'approved directory');
    const directoryRequest = await f.pending(second);
    assert.equal(existsSync(sibling), false, 'the file rule does not authorize a sibling');
    const sharedWaiting = await write(b, third, 'workspace reuse');
    await f.pending(sharedWaiting);
    await f.decide(directoryRequest, 'allow', 'directory', 'workspace');
    assert.equal(firstResult(await f.finish(second)).ok, true);
    const shared = f.approvals().filter(rule => rule.scope === 'workspace');
    assert.equal(shared.length, 1);
    assert.equal(shared[0].workspaceId, project.id);
    assert.equal(shared[0].sessionId, undefined);
    assert.equal(shared[0].target.kind, 'directory');
    assert.equal(shared[0].target.value, root, 'the workspace grants the explicit external directory');

    assert.equal(firstResult(await f.finish(sharedWaiting)).ok, true, 'a covered waiting chat can continue without another grant');
    assert.equal(readFileSync(third, 'utf8'), 'workspace reuse');
    const prefix = await write(b, outsideDirectory, 'same string prefix is not inside a directory');
    await f.decide(await f.pending(prefix), 'deny', 'file', 'session');
    assert.equal(firstResult(await f.finish(prefix)).ok, false);
    assert.equal(existsSync(outsideDirectory), false);
    const unrelated = await write(c, third, 'must not reuse other workspace');
    await f.decide(await f.pending(unrelated), 'deny', 'file', 'session');
    assert.equal(firstResult(await f.finish(unrelated)).ok, false);
    assert.equal(readFileSync(third, 'utf8'), 'workspace reuse');

    await f.entry('approval.revoke', { id: shared[0].id });
    assert.deepEqual(f.approvals().map(rule => rule.id), [fileRule.id]);
    const revoked = await write(b, third, 'must not reuse revoked grant');
    await f.decide(await f.pending(revoked), 'deny', 'file', 'session');
    assert.equal(firstResult(await f.finish(revoked)).ok, false);
    assert.equal(readFileSync(third, 'utf8'), 'workspace reuse');
    assert.equal(firstResult(await f.finish(await write(full, third, 'full access directly'))).ok, true);
    assert.equal(readFileSync(third, 'utf8'), 'full access directly');
    assert.deepEqual(f.approvals().map(rule => rule.id), [fileRule.id]);
  });

test('pending and remembered approvals persist across restart, while mode changes and stop invalidate pending cards',
  { timeout: 100_000 }, async t => {
    const f = await fixture(t);
    const workspace = await f.workspace('Project');
    const session = await f.session(workspace, 'approval', 'Restart fixture');
    const target = join(workspace.path, 'persistent.txt');
    const send = (path, content) => f.send(session, 'file_write', writeInput(path, content));
    const first = await send(target, 'verified after restart');
    const old = await f.pending(first);
    await f.reopen();
    assert.deepEqual(await f.pending(first), old);
    assert.equal(existsSync(target), false);
    await f.decide(old, 'allow', 'file', 'workspace');
    assert.equal(firstResult(await f.finish(first)).ok, true);
    assert.equal(readFileSync(target, 'utf8'), 'verified after restart');
    const [rule] = f.approvals();
    await f.reopen();
    assert.deepEqual(f.approvals().map(item => item.id), [rule.id]);
    assert.equal(firstResult(await f.finish(await send(target, 'permission persisted'))).ok, true);

    const switched = join(workspace.path, 'switched.txt');
    const waiting = await send(switched, 'read-only prevented mutation');
    const card = await f.pending(waiting);
    await f.entry('session.permissionMode', { id: session.id, mode: 'read-only' });
    await f.finish(waiting);
    assert.equal(existsSync(switched), false);
    await assert.rejects(f.decide(card, 'allow', 'file', 'session'));
    await f.entry('session.permissionMode', { id: session.id, mode: 'approval' });

    const stopped = join(workspace.path, 'stopped.txt');
    const toStop = await send(stopped, 'stop prevented mutation');
    const stale = await f.pending(toStop);
    await f.entry('session.stop', { id: session.id });
    assert.equal((await f.finish(toStop)).status, 'stopped');
    assert.equal(existsSync(stopped), false);
    await assert.rejects(f.decide(stale, 'allow', 'file', 'session'));

    const direct = join(workspace.path, 'direct.txt');
    const toFull = await send(direct, 'execute as full access');
    const previous = await f.pending(toFull);
    await f.entry('session.permissionMode', { id: session.id, mode: 'full' });
    assert.equal(firstResult(await f.finish(toFull)).ok, true);
    assert.equal(readFileSync(direct, 'utf8'), 'execute as full access');
    assert.deepEqual(f.approvals().map(item => item.id), [rule.id], 'switching to full access does not add a remembered grant');
    await assert.rejects(f.decide(previous, 'allow', 'file', 'workspace'));
  });

test('peer stop requests retain their approval identity and respect the calling chat permission mode on restart', { timeout: 100_000 }, async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('Peer stop');
  const peer = await f.session(workspace, 'approval', 'Peer');
  const controller = await f.session(workspace, 'approval', 'Controller');
  const file = join(workspace.path, 'peer.txt');
  const task = await f.send(peer, 'file_write', writeInput(file, 'pending'));
  const target = await f.pending(task);
  for (const mode of ['approval', 'full']) {
    const stop = await f.send(controller, 'session_stop', { session: peer.id, turnId: target.turnId });
    const previous = await f.pending(stop);
    await f.reopen(snapshot => {
      const session = snapshot.sessions.find(item => item.id === controller.id);
      session.permissionMode = mode;
    });
    if (mode === 'approval') {
      const current = await f.pending(stop);
      assert.ok(!current.once);
      assert.equal(current.approvalId, previous.approvalId);
      await f.decide(current, 'deny');
      assert.equal(firstResult(await f.finish(stop)).ok, false);
      assert.deepEqual(await f.pending(task), target);
    } else {
      assert.equal(firstResult(await f.finish(stop)).value.stopped, true);
      assert.equal((await f.finish(task)).status, 'stopped');
    }
  }
  assert.equal(existsSync(file), false);
  assert.deepEqual(f.approvals(), []);
});

test('external terminal approvals bind the session, application, directory and original connection',
  { timeout: 90_000 }, async t => {
    const f = await fixture(t, undefined, 'web');
    const workspace = await f.workspace('Terminal approval');
    const session = await f.session(workspace, 'approval', 'External');
    const external = f.externalTerminals();
    const clients = [];
    external.bridge = {
      terminalApplications: () => [{ id: 'test', name: 'Test Terminal', path: '/fixture', placements: ['window'] }],
      async launchExternalTerminal(_app, { ticket }) {
        clients.push(external.attach(ticket));
        return () => {};
      },
    };
    await f.entry('terminal.external.status');
    const connect = async allow => {
      const sent = await f.send(session, 'external_terminal_connect', { application: 'test' });
      for (let i = 0; i < 400 && !external.connecting; i++) await delay(25);
      const { pending } = external.status();
      assert.equal(pending?.source, 'agent');
      assert.equal(pending.sessionId, session.id);
      const { connection } = await f.entry('terminal.external.resolve', { id: pending.id, allow });
      assert.equal(firstResult(await f.finish(sent)).ok, allow);
      assert.equal(external.status().pending, undefined);
      return connection?.id;
    };
    assert.equal(await connect(false), undefined);
    const original = await connect(true);
    const stale = await f.send(session, 'external_terminal_open', { connectionId: original });
    const first = await f.pending(stale);
    assert.ok(first.targets[0].label.includes('Test Terminal'));
    assert.ok(first.targets[0].label.endsWith(workspace.path));
    await f.entry('terminal.external.disconnect');
    await f.decide(first, 'allow', 'operation', 'session');
    assert.equal(firstResult(await f.finish(stale)).ok, false);
    assert.equal(clients.length, 0);
    const connectionId = await connect(true);
    const open = await f.send(session, 'external_terminal_open', { connectionId });
    const second = await f.pending(open);
    assert.notEqual(first.targets[0].value, second.targets[0].value);
    await f.decide(second, 'allow', 'operation', 'session');
    const item = firstResult(await f.finish(open)).value;
    assert.equal(item.attached, true);
    assert.equal(item.number, 1);
    const target = { session: session.id, id: item.id };
    for (let i = 0; i < 200 && (await f.entry('terminal.read', target)).status !== 'idle'; i++) await delay(25);
    const control = action => f.send(session, 'external_terminal_control', { connectionId, id: item.id, action });
    const close = await control('close');
    const confirmation = await f.pending(close);
    const label = confirmation.targets[0].label;
    assert.ok(label.includes(workspace.path));
    assert.equal(label.split(item.host).length, 2);
    assert.match(label, /(?:终端|Terminal) 1/u);
    assert.doesNotMatch(label, /\bclose\b/u);
    await f.decide(confirmation, 'deny');
    await f.finish(close);
    external.detach(clients[0].handle);
    const reattach = await control('reattach');
    const waiting = await f.pending(reattach);
    await f.entry('terminal.write', { ...target, input: 'exit\r' });
    for (let i = 0; i < 200 && (await f.entry('terminal.read', target)).active; i++) await delay(25);
    await f.decide(waiting, 'allow', 'operation', 'session');
    assert.match(firstResult(await f.finish(reattach)).text, /终端进程已结束/u);
    assert.equal(clients.length, 1);
  });

test('interactive terminals share command policy, keep their shell, and page completed output', { timeout: 120_000 }, async t => {
  const f = await fixture(t, undefined, 'desktop');
  const workspace = await f.workspace('Terminal test1 中文');
  const approval = await f.session(workspace, 'approval', 'Terminal approval');
  const readOnly = await f.session(workspace, 'read-only', 'Terminal read');
  const full = await f.session(workspace, 'full', 'Terminal full');
  const open = session => f.entry('terminal.start', { session: session.id });
  const [restricted, confirm, terminal] = await Promise.all([open(readOnly), open(approval), open(full)]);
  const invoke = async (session, name, input) => firstResult(await f.finish(await f.send(session, name, input)));
  const run = (command, waitMs = 5000) => invoke(full, 'internal_terminal_run', { id: terminal.id, command, waitMs });
  const malformed = 'echo "shell-parser-witness';
  const denied = await invoke(readOnly, 'internal_terminal_run', { id: restricted.id, command: malformed });
  assert.match(denied.text, /只读模式拦截命令/u);
  const request = await f.send(approval, 'internal_terminal_run', { id: confirm.id, command: malformed, waitMs: 5000 });
  const permission = await f.pending(request);
  assert.equal(permission.once, true);
  assert.match(permission.targets[0].label, /shell-parser-witness/u);
  assert.equal(permission.targets[0].diagnostic.kind, 'syntax');
  await f.decide(permission, 'allow');
  const approved = firstResult(await f.finish(request));
  assert.equal(approved.value?.status, 'exited', approved.text);
  const allowed = await run(malformed);
  assert.equal(allowed.value?.status, 'exited', allowed.text);
  assert.equal(typeof (await invoke(full, 'terminal_run', { command: malformed })).value?.code, 'number');

  // Emit strings so Node's optional ANSI formatting of primitive values cannot alter the probe.
  const ttyProbe = 'node -p "String(Boolean(process.stdout.isTTY))"';
  const interactive = await run(ttyProbe);
  assert.equal(interactive.text.trim(), 'true');
  const headless = await invoke(full, 'terminal_run', { command: ttyProbe });
  assert.equal(headless.text.trim(), 'false');
  const large = await run('node -e "process.stdout.write(\'x\'.repeat(50000)+\'TERMINAL-END\')"');
  assert.equal(large.ok, true, large.text);
  const resource = large.outputFiles[0].resource;
  let cursor;
  let joined = '';
  let pages = 0;
  do {
    const page = await f.entry('tool.invoke', { session: full.id, name: 'file_read', input: { resource, cursor, maxBytes: 8000 } });
    assert.equal(page.ok, true, page.text);
    cursor = page.page.nextCursor;
    joined += page.text;
    pages++;
  } while (cursor);
  assert.ok(pages > 1);
  assert.equal(joined.trim(), 'x'.repeat(50000) + 'TERMINAL-END');
  assert.equal(large.outputFiles[0].bytes, Buffer.byteLength(joined));

  const job = await f.send(full, 'internal_terminal_run', {
    id: terminal.id, command: 'node -e "setTimeout(() => {}, 30000)"', waitMs: 500,
  });
  const pending = firstResult(await f.finish(job));
  assert.ok(['starting', 'running'].includes(pending.value.status), pending.text);
  await invoke(full, 'internal_terminal_control', { id: terminal.id, action: 'interrupt', runId: pending.value.runId });
  const stopped = await invoke(full, 'internal_terminal_read', { id: terminal.id, runId: pending.value.runId, waitMs: 5000 });
  assert.equal(stopped.value.status, 'interrupted', stopped.text);
  assert.equal(firstResult(await f.finish(job)).value.status, 'interrupted');
  const again = await run('echo terminal-still-running');
  assert.match(again.text, /terminal-still-running/u);
  assert.equal((await f.entry('terminal.read', { session: full.id, id: terminal.id })).pid, terminal.pid);
  await f.entry('terminal.write', { session: full.id, id: terminal.id, input: 'echo draft' });
  assert.match((await run('echo must-wait-for-the-prompt')).text, /终端正在忙/u);
  await f.entry('terminal.write', { session: full.id, id: terminal.id, input: '\x03' });
  const background = await run('node -e "setTimeout(() => {}, 30000)"', 500);
  await f.entry('session.permissionMode', { id: full.id, mode: 'read-only' });
  const afterRestriction = await invoke(full, 'internal_terminal_read', { id: terminal.id, runId: background.value.runId, waitMs: 5000 });
  assert.equal(afterRestriction.value.status, 'interrupted', afterRestriction.text);
  assert.equal((await f.entry('terminal.read', { session: full.id, id: terminal.id })).pid, terminal.pid);
});

test('interactive terminal run and read cards follow the job through completion, interruption and restart',
  { timeout: 90_000 }, async t => {
    const f = await fixture(t, undefined, 'web');
    const session = await f.session(await f.workspace('terminal-cards'), 'full', 'Terminal jobs');
    const { id, number, cwd } = await f.entry('terminal.start', { session: session.id });
    assert.equal(number, 1);
    const start = (command, timeoutMs) => f.send(session, 'internal_terminal_run', { id, command, waitMs: 0, timeoutMs });
    const result = async request => firstResult(await f.finish(request));
    const read = (runId, waitMs) => f.send(session, 'internal_terminal_read', { id, runId, waitMs });
    // Keep the child live until both cards have observed it. Persisting the
    // first turn can take longer than a fixed timer on a busy filesystem.
    writeFileSync(join(cwd, 'wait.cjs'), `
      const { existsSync } = require('node:fs');
      const timer = setInterval(() => {
        if (!existsSync('release')) return;
        clearInterval(timer);
        console.log('12345');
      }, 25);
    `);
    const request = await start('node wait.cjs');
    const firstTurn = await f.finish(request);
    const early = firstResult(firstTurn);
    assert.ok(['starting', 'running'].includes(early.summary.status), early.text);
    const observation = await read(early.summary.runId, 0);
    assert.ok(['starting', 'running'].includes((await result(observation)).summary.status));
    writeFileSync(join(cwd, 'release'), '');
    const done = await result(await read(early.summary.runId, 5000));
    assert.equal(done.summary.status, 'exited', done.text);
    assert.equal(done.text.trim(), '12345');
    assert.equal(done.summary.number, 1);
    assert.equal(done.summary.cwd, cwd);
    assert.deepEqual(await result(request), done);
    assert.deepEqual(await result(observation), done);
    assert.deepEqual(firstResult(f.storedTurn(session.id, firstTurn.id)).summary, early.summary,
      'the model keeps the observation it actually received');

    const long = 'node -e "setTimeout(() => {}, 30000)"';
    const timed = await start(long, 1300);
    const timedId = (await result(timed)).summary.runId;
    assert.equal((await result(await read(timedId, 5000))).failure, 'timed-out');
    assert.equal((await result(timed)).failure, 'timed-out');
    const manual = await start(long);
    const manualId = (await result(manual)).summary.runId;
    assert.equal((await result(await read(manualId, 500))).summary.status, 'running');
    await f.entry('terminal.write', { session: session.id, id, input: '\x03' });
    const interrupted = await result(await read(manualId, 5000));
    assert.equal(interrupted.summary.status, 'interrupted', interrupted.text);
    assert.equal(interrupted.failure, 'cancelled');
    assert.deepEqual(await result(manual), interrupted);

    const orphan = await start(long);
    assert.ok(['starting', 'running'].includes((await result(orphan)).summary.status));
    await f.reopen();
    for (const item of [request, observation]) {
      const restored = await result(item);
      assert.deepEqual(restored.summary, done.summary);
      assert.equal(restored.text, done.text);
    }
    assert.equal((await result(manual)).summary.status, 'interrupted');
    assert.equal((await result(orphan)).summary.status, 'uncertain');
    assert.deepEqual(firstResult(f.storedTurn(session.id, firstTurn.id)).summary, early.summary);
  });

test('read-only Agent uses one checked terminal command entry', { timeout: 120_000 }, async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('readonly-query');
  const session = await f.session(workspace, 'read-only', 'Read-only terminal');
  const project = workspace.path;
  mkdirSync(join(project, 'src'));
  const textPath = join(project, 'src', 'note.txt');
  writeFileSync(textPath, 'start\nfixture needle\nlast line\n');
  const call = async (name, input = {}) => firstResult(await f.finish(await f.send(session, name, input)));
  const terminal = (input = {}) => call('terminal_run', input);
  const run = command => terminal({ command });
  const catalog = await f.entry('tool.catalog', { session: session.id });
  const { parameters } = catalog.find(tool => tool.name === 'terminal_run');
  assert.deepEqual(parameters.required, ['command']);
  assert.deepEqual(Object.keys(parameters.properties), ['command', 'cwd', 'timeoutMs']);
  assert.match((await terminal()).text, /缺少工具参数 command/u);
  assert.match((await run(' \n')).text, /需要终端命令/u);
  assert.match((await terminal({ command: 'pwd', queries: ['workspace'] })).text, /未定义的工具参数 queries/u);
  assert.ok(f.advertised[0].includes('terminal_run'));
  for (const obsolete of ['runtime_info', 'git_read', 'terminal_query']) {
    assert.ok(!f.advertised[0].includes(obsolete));
    assert.match((await call(obsolete)).text, /工具不可用/u);
  }
  assert.equal((await call('file_list', { path: '.' })).value[0].name, 'src');
  assert.equal((await call('file_read', { path: 'src/note.txt', from: 1, lines: 1 })).text.trimEnd(), 'start');
  assert.equal((await call('file_read', { path: 'src/note.txt', from: 3, lines: 1 })).text.trimEnd(), 'last line');
  const metadata = (await call('file_inspect', { path: 'src/note.txt', textStats: true, sha256: true })).value;
  assert.equal(metadata.lines, 3);
  assert.equal(metadata.kind, 'text');
  assert.match(metadata.sha256, /^[a-f0-9]{64}$/u);
  assert.equal((await call('file_search', { path: '.', kind: 'name', query: '.txt' })).value.hits[0].path, textPath);
  assert.equal((await call('file_search', { path: '.', query: 'needle' })).value.hits[0].line, 2);
  const version = await run('git --version');
  if (version.ok) {
    const repo = (...args) => execFileSync('git', args, { cwd: project, stdio: ['ignore', 'pipe', 'ignore'] });
    repo('init', '-b', 'fixture-branch');
    repo('add', 'src/note.txt');
    assert.match((await run('git diff --cached --name-status')).text, /note\.txt/u);
    repo('-c', 'user.name=mokrew Fixture', '-c', 'user.email=fixture@example.invalid', '-c', 'commit.gpgsign=false', 'commit', '-m', 'initial fixture');
    writeFileSync(textPath, 'modified fixture\n');
    writeFileSync(join(project, 'untracked.txt'), 'untracked fixture\n');
    const index = readFileSync(join(project, '.git', 'index'));
    assert.equal((await run('git branch --show-current')).text.trim(), 'fixture-branch');
    assert.match((await run('git rev-parse --verify HEAD')).text.trim(), /^[a-f0-9]{40,64}$/u);
    assert.match((await run('git log -1 --oneline')).text, /initial fixture/u);
    assert.match((await run('git diff --name-status')).text, /note\.txt/u);
    assert.match((await run('git ls-files --others --exclude-standard')).text, /untracked\.txt/u);
    const status = await run('git status -sb');
    assert.match(status.value.stdout, / M src\/note\.txt/u);
    assert.match(status.value.stdout, /\?\? untracked\.txt/u);
    assert.deepEqual(readFileSync(join(project, '.git', 'index')), index);
    assert.match((await run('git branch --list "fixture-*"')).text, /fixture-branch/u);
    const branchWrite = await run('git branch forbidden-branch');
    assert.equal(branchWrite.ok, false);
    assert.match(branchWrite.text, /git branch .*创建引用/u);
    assert.equal(repo('branch', '--list', 'forbidden-branch').toString(), '');
    const diffWrite = await run('git diff --output=diff.txt');
    assert.equal(diffWrite.ok, false);
    assert.match(diffWrite.text, /--output/u);
    assert.equal(existsSync(join(project, 'diff.txt')), false);
  }
  if (process.platform !== 'win32') {
    const environment = await run('pwd && uname -s\nwhoami\ndate -u "+%Y-%m-%d"\ncommand -v sh');
    assert.equal(environment.ok, true, environment.text);
    const [cwd, platform, account, date, shell] = environment.value.stdout.trimEnd().split(/\r?\n/u);
    assert.equal(basename(cwd), basename(project));
    assert.match(platform, /^\S+$/u);
    assert.ok(account);
    assert.match(date, /^\d{4}-\d{2}-\d{2}$/u);
    assert.match(shell, /[\\/]sh(?:\.exe)?$/iu);

    const missing = await f.workspace('virtual-terminal');
    const virtual = await f.session(missing, 'read-only', 'Virtual terminal');
    rmSync(missing.path, { recursive: true });
    const inVirtual = async input => firstResult(await f.finish(await f.send(virtual, 'terminal_run', input)));
    const noDirectory = await inVirtual({ command: 'pwd' });
    assert.equal(noDirectory.ok, false);
    assert.match(noDirectory.text, /绝对 cwd/u);
    const specified = await inVirtual({ command: 'pwd', cwd: project });
    assert.equal(specified.ok, true, specified.text);
    assert.equal(specified.value.stdout.trim(), cwd);

    writeFileSync(textPath, 'modified fixture\n');
    writeFileSync(join(project, 'src', 'numbers.txt'), '30\n2\n1\n');
    const command = [
      'cd src && {',
      '  sort -n < numbers.txt | grep -E "^(1|30)$"',
      '  false && echo skipped',
      '  if test -f note.txt; then head -n 1 note.txt; else echo missing; fi',
      '} || echo fallback',
      '(printf "%s\\n" "quoted | && ;" && cat ./*.txt | grep modified)',
    ].join('\n');
    const compound = await run(command);
    assert.equal(compound.ok, true, compound.text);
    assert.match(compound.value.stdout, /^1\r?\n30\r?\nmodified fixture\r?\nquoted \| && ;\r?\nmodified fixture\r?\n$/u);

    const blocked = await run('printf "should never run\\n"\nsort -n -o sorted.txt src/numbers.txt');
    assert.equal(blocked.ok, false);
    assert.match(blocked.text, /第 2 行.*-o/u);
    assert.doesNotMatch(blocked.text, /should never run/u);
    assert.equal(existsSync(join(project, 'sorted.txt')), false);
    assert.equal((await run("sed -n '1p' src/numbers.txt")).text.trim(), '30');
    assert.match((await run("sed -i '1d' src/numbers.txt")).text, /sed 选项 -i/u);
    assert.match((await run("sed -n 'w sed-output.txt' src/numbers.txt")).text, /sed 表达式/u);
    assert.equal(existsSync(join(project, 'sed-output.txt')), false);
  }
  assert.equal(f.approvals().length, 0);
});

async function selectShell(f, workspace, path) {
  await f.entry('environment.register', { kind: 'shell', path });
  await f.entry('environment.default', { kind: 'shell', workspace: workspace.id, path });
}

function terminalLabel(workspace, command) {
  return (windows ? cmdPath + '\n' : '') + workspace.path + '\n' + command;
}

test('terminal diagnostics and checked scripts survive actual shell selection, PTY dispatch, and approval',
  { timeout: 120_000 }, async t => {
  const f = await fixture(t, undefined, 'desktop');
  const workspace = await f.workspace('Shell 语法验收');
  const read = await f.session(workspace, 'read-only', 'Selected shell');
  const approval = await f.session(workspace, 'approval', 'Approval details');
  const invoke = async (owner, command) => firstResult(await f.finish(await f.send(owner, 'terminal_run', { command })));
  writeFileSync(join(workspace.path, 'a b.txt'), windows ? 'first line\r\nsecond line\r\n' : '第一行\n第二行\n');
  await selectShell(f, workspace, windows ? cmdPath : '/bin/sh');
  const noMatch = windows ? 'dir /b *.missing' : "printf '%s\\n' ./*.missing";
  if (windows) {
    assert.equal((await invoke(read, 'dir /b *.txt')).value.stdout, 'a b.txt\r\n');
    assert.equal((await invoke(approval, 'type "a b.txt" | findstr /b second')).value.stdout, 'second line\r\n');
  } else {
    const glob = "printf '%s\\n' ./[[:alpha:]]*.txt";
    assert.equal((await invoke(read, glob)).value.stdout, './a b.txt\n');
    const input = "cat <<'END' | while IFS= read -r line; do printf '<%s>\\n' \"$line\"; done\n中文\n$HOME literal\nEND";
    assert.equal((await invoke(approval, input)).value.stdout, '<中文>\n<$HOME literal>\n');
    assert.equal((await invoke(read, noMatch)).value.stdout, './*.missing\n');
  }
  if (windows || existsSync('/bin/zsh')) {
    if (!windows) await selectShell(f, workspace, '/bin/zsh');
    const failure = await invoke(read, noMatch);
    assert.equal(failure.ok, false);
    assert.equal(failure.value.code, 1);
    assert.match(failure.value.stderr, windows ? /\S/u : /no matches found/u);
    const terminal = await f.entry('terminal.start', { session: read.id });
    const command = windows ? 'findstr /b first "a b.txt"' : 'for file in ./*.txt; do [[ -f "$file" ]] && head -n 1 "$file"; done';
    const run = await f.send(read, 'internal_terminal_run', { id: terminal.id, command, waitMs: 5000 });
    let result = firstResult(await f.finish(run));
    for (let i = 0; i < 2 && ['starting', 'running'].includes(result.value?.status); i++) {
      result = firstResult(await f.finish(await f.send(read, 'internal_terminal_read', {
        id: terminal.id, runId: result.value.runId, waitMs: 5000,
      })));
    }
    assert.equal(result.ok, true, result.text);
    assert.equal(result.text.trim(), windows ? 'first line' : '第一行');
  }
  const source = windows ? 'echo "中文第一行 🎉"\r\necho %CD%\r\ncd\r\ncd' : 'echo "中文第一行 🎉"\n"$cmd"\npwd\npwd';
  assert.match((await invoke(read, source)).text, windows ? /第 2 行.*变量展开/u : /第 2 行.*动态指定/u);
  const dynamic = await f.send(approval, 'terminal_run', { command: source });
  const warning = await f.pending(dynamic);
  assert.equal(warning.once, true);
  assert.equal(warning.targets[0].diagnostic.line, 2);
  assert.match(approvalTargetLabel(warning.targets[0]), windows ? /^第 2 行.*变量展开/u : /^第 2 行.*动态指定/u);
  await f.decide(warning, 'deny');
  await f.finish(dynamic);
  const script = windows ? 'echo "不应执行"\r\ntype "a b.txt" > result.txt' : 'echo "不应执行"\nsort -o result.txt "a b.txt"';
  const denied = await invoke(read, script);
  assert.equal(denied.value, undefined);
  assert.doesNotMatch(denied.text, /不应执行/u);
  assert.match(denied.text, windows ? /第 2 行.*重定向到 result\.txt/u : /第 2 行.*-o.*写入文件/u);
  const write = await f.send(approval, 'terminal_run', { command: script });
  const request = await f.pending(write);
  assert.equal(request.targets[0].label, terminalLabel(workspace, script));
  assert.deepEqual(request.targets[0].diagnostic, { kind: 'write',
    message: windows ? '输出重定向到 result.txt 需要授权' : '选项 -o 会写入文件', line: 2 });
  await f.decide(request, 'deny', 'operation', 'session');
  await f.finish(write);
  assert.equal(existsSync(join(workspace.path, 'result.txt')), false);
  assert.equal(f.approvals().length, 0);
});

test('terminal risk checks recognize commands inside compound input and inspect known wrappers', () => {
  const blocked = [
    'rm -fr fixture', 'rm --force --recursive fixture', 'rm -r -f fixture',
    'sudo -u fixture rm -rf fixture', 'env LC_ALL=C rm -rf fixture', 'timeout 3 rm -rf fixture',
    'busybox rm -f -r fixture',
    'command rm -rf -v fixture', 'find fixture -exec rm -rf {} +',
    "bash -c 'rm -rf fixture' -- \"$@\"",
    'if true; then rm -r -f fixture; fi',
    'Remove-Item -Recurse -Force fixture', 'Remove-Item -r -Fo fixture',
    '& Remove-Item -Recurse -Force fixture', 'cmd /c rd /s /q fixture',
    'mkfs.ext4 fixture-disk', 'diskutil eraseVolume fixture-disk', 'dd if=fixture of=/dev/disk-fixture',
    'cat fixture > /dev/disk-fixture', 'tee /dev/disk-fixture',
  ];
  for (const shell of blocked) assert.equal(inspectShellCommand(shell).risk?.action, 'block', shell);
  for (const shell of ['git -C fixture push --force-with-lease', 'git reset --hard', 'rm -r fixture',
    'chmod -R u+w fixture', 'date --set=invalid-fixture-time']) {
    assert.equal(inspectShellCommand(shell).risk?.action, 'confirm', shell);
  }
  for (const shell of ["printf '%s\\n' 'rm -rf fixture'", 'command -v rm', 'git clean -n -fd', 'pwd && date -u']) {
    assert.equal(inspectShellCommand(shell).risk, undefined, shell);
  }
});

test('native CMD checks Windows arguments, line boundaries and nested destructive commands', () => {
  const input = 'dir /b "C:\\工作 文件\\记录.txt" | findstr /i "fixture"\r\ncd && ver';
  const syntax = parseCmd(input);
  assert.equal(syntax.checkedStructure, true);
  assert.equal(syntax.singleCommand, false);
  assert.deepEqual(syntax.calls.map(({ words, line }) => [words, line]), [
    [['dir', '/b', 'C:\\工作 文件\\记录.txt'], 1], [['findstr', '/i', 'fixture'], 1], [['cd'], 2], [['ver'], 2],
  ]);
  const risk = command => inspectNativeRisk('cmd', parseCmd(command))?.action;
  for (const command of ['if exist fixture rd /s /q fixture', 'if exist fixture (dir) else (rd /s /q fixture)',
    'cmd /c "rd /s /q fixture"', 'cmd /crd /s /q fixture', 'rd/s/q fixture', 'del;/f;/s fixture',
    'format fixture', 'type fixture > "\\\\.\\PhysicalDrive999"']) {
    assert.equal(risk(command), 'block', command);
  }
  for (const command of ['del /f fixture', 'time 12:00', 'robocopy source target /MIR']) {
    assert.equal(risk(command), 'confirm', command);
  }
  assert.equal(risk('echo %CD%'), 'unparsed');
  for (const command of ['echo "rd /s /q fixture"', 'echo Example (rd /s /q fixture)', 'date /t && time /t', input]) {
    assert.equal(risk(command), undefined, command);
  }
});

const nativeTerminalShells = [
  ...(windows ? [
    { name: 'CMD', kind: 'cmd', path: cmdPath },
    { name: 'Windows PowerShell 5.1', kind: 'powershell', path: join(windowsSystem32, 'WindowsPowerShell', 'v1.0', 'powershell.exe'), timeout: 600_000 },
  ] : []),
  ...(process.env.MOKREW_TEST_POWERSHELL ? [{ name: 'PowerShell 7', kind: 'powershell', path: process.env.MOKREW_TEST_POWERSHELL }] : []),
];

test('native terminal runs Agent commands with the selected CMD or PowerShell',
  { timeout: nativeTerminalShells.reduce((total, shell) => total + (shell.timeout ?? 300_000), 30_000), skip: !nativeTerminalShells.length }, async t => {
  const f = await fixture(t);
  const chooseShell = (workspace, path) => f.entry('environment.default', { kind: 'shell', workspace: workspace.id, path });
  for (const [index, shell] of nativeTerminalShells.entries()) await t.test(shell.name, { timeout: shell.timeout ?? 300_000 }, async () => {
    const workspace = await f.workspace('工作区 ' + index);
    await selectShell(f, workspace, shell.path);
    const read = await f.session(workspace, 'read-only', 'Native read-only terminal');
    const approval = await f.session(workspace, 'approval', 'Native approval terminal');
    const full = await f.session(workspace, 'full', 'Native full terminal');
    const run = async (owner, command) => firstResult(await f.finish(await f.send(owner, 'terminal_run', { command })));
    const note = '测试 记录.txt';
    writeFileSync(join(workspace.path, note), 'native shell fixture\r\nsecond line\r\n');
    execFileSync('git', ['init', '-q'], { cwd: workspace.path });
    writeFileSync(join(workspace.path, 'report.txt'), 'ordinary file');
    const gitOutput = shell.kind === 'cmd' ? 'findstr report.txt' : 'Select-String report.txt';
    mkdirSync(join(workspace.path, 'discard'));
    writeFileSync(join(workspace.path, 'discard', 'remove.txt'), 'temporary fixture');
    const cmd = shell.kind === 'cmd';
    const readCommands = cmd ? [
      ['cd\r\ndir /b "' + note + '" && ver', /工作区 0\r?\n测试 记录\.txt[\s\S]+Windows/iu],
      ['type "' + note + '" | findstr /c:"native shell fixture"', /^native shell fixture\r?\n$/u],
      ['date /t && time /t && where cmd && whoami', /\\cmd\.exe\r?\n/iu],
      ['cd "missing folder" || echo fallback', /^fallback\r?\n$/u],
      ['dir /b && git status --short | ' + gitOutput, /\?\? report\.txt/u],
    ] : [
      ['(Get-Location).Path\nGet-Content -LiteralPath "' + note + '" -Encoding UTF8 | Select-Object -First 1', /工作区 \d\r?\nnative shell fixture\r?\n/u],
      ['if (Test-Path -LiteralPath "' + note + '") { Get-Date -Format yyyy-MM-dd } else { Write-Output missing }', /^\d{4}-\d{2}-\d{2}\r?\n$/u],
      ['Get-Command Get-ChildItem,Get-Date | Select-Object -ExpandProperty Name', /^Get-ChildItem\r?\nGet-Date\r?\n$/u],
      ['Get-ChildItem -File | Where-Object Length -gt 0 | Sort-Object Name | Select-Object -ExpandProperty Name', /测试 记录\.txt/u],
      ['git status --short | ' + gitOutput, /\?\? report\.txt/u],
    ];
    for (const [command, output] of readCommands) {
      const result = await run(read, command);
      assert.equal(result.ok, true, result.text);
      // PowerShell 7 highlights Select-String matches on color-capable hosts.
      assert.match(stripVTControlCharacters(result.value.stdout), output, command);
    }
    if (shell.name === 'PowerShell 7') {
      const chain = await run(read, 'Write-Output first && Write-Output second');
      assert.equal(chain.ok, true, chain.text);
      assert.match(chain.value.stdout, /^first\r?\nsecond\r?\n$/u);
    }
    const gitWrite = await run(read, 'git diff --output=forbidden.txt | ' + gitOutput);
    assert.match(gitWrite.text, /只读模式拦截命令.*--output/u);
    const redirect = (cmd ? 'echo 中文第一行\r\necho second' : 'Write-Output 中文第一行\nWrite-Output second') + ' > forbidden.txt';
    const attempt = await f.send(approval, 'terminal_run', { command: redirect });
    const confirmation = await f.pending(attempt);
    assert.equal(confirmation.targets[0].diagnostic.kind, 'write');
    assert.equal(confirmation.targets[0].diagnostic.line, 2);
    await f.decide(confirmation, 'deny', 'operation', 'session');
    await f.finish(attempt);
    assert.equal(existsSync(join(workspace.path, 'forbidden.txt')), false);
    if (!cmd) {
      const malformed = await run(read, 'Write-Output 中文第一行\nWrite-Output "missing');
      assert.match(malformed.text, /第 2 行.*PowerShell 语法有误/u);
      const expanded = await run(read, 'Write-Output 中文第一行\nWrite-Output $env:HOME');
      assert.match(expanded.text, /第 2 行.*动态表达式/u);
      const parameters = await run(full, 'param([string]$Label = "原始参数")\nWrite-Output $Label');
      assert.equal(parameters.ok, true, parameters.text);
      assert.equal(parameters.value.stdout.trim(), '原始参数');
      const unchecked = await run(read, '#Requires -Version 5.1\nGet-Location');
      assert.match(unchecked.text, /只读模式拦截命令.*依赖加载/u);
    }
    const failed = await run(full, cmd ? 'exit /b 7' : 'exit 7');
    assert.equal(failed.ok, false);
    assert.equal(failed.value.code, 7);
    const danger = cmd ? 'echo marker > forbidden.txt\r\nrd /s /q discard'
      : 'Write-Output marker > forbidden.txt\nRemove-Item -LiteralPath discard -Recurse -Force';
    for (const owner of [read, approval, full]) {
      const result = await run(owner, danger);
      assert.equal(result.ok, false);
      assert.match(result.text, /危险命令已拦截。第 2 行.*强制递归删除/u);
      assert.equal(existsSync(join(workspace.path, 'forbidden.txt')), false);
      assert.equal(existsSync(join(workspace.path, 'discard', 'remove.txt')), true);
    }
    const risky = cmd ? 'del /f "discard\\remove.txt"' : 'Remove-Item -LiteralPath discard -Recurse';
    assert.match((await run(read, risky)).text, /^只读模式拦截命令/u);
    const request = await f.send(full, 'terminal_run', { command: risky });
    const pending = await f.pending(request);
    assert.equal(pending.once, true);
    assert.equal(existsSync(join(workspace.path, 'discard', 'remove.txt')), true);
    await f.decide(pending, 'allow');
    assert.equal(firstResult(await f.finish(request)).ok, true);
    assert.equal(existsSync(join(workspace.path, 'discard', 'remove.txt')), false);

    const sleeping = await f.send(full, 'terminal_run', { command: 'node -e "setTimeout(() => {}, 45000)"', timeoutMs: 1800 });
    assert.equal(firstResult(await f.finish(sleeping)).failure, 'timed-out');

    const command = 'echo saved > switched.txt';
    const switched = await f.send(approval, 'terminal_run', { command });
    const previous = await f.pending(switched);
    const other = nativeTerminalShells.find(candidate => candidate.kind !== shell.kind)?.path ?? '/bin/sh';
    await chooseShell(workspace, other);
    await assert.rejects(f.decide(previous, 'allow', 'operation', 'session'), /操作目标已变化/u);
    assert.equal(existsSync(join(workspace.path, 'switched.txt')), false);
    const current = await f.pending(switched);
    assert.notEqual(current.approvalId, previous.approvalId);
    assert.notEqual(current.targets[0].value, previous.targets[0].value);
    await f.decide(current, 'allow', 'operation', 'session');
    assert.equal(firstResult(await f.finish(switched)).ok, true);
    assert.equal(existsSync(join(workspace.path, 'switched.txt')), true);
  });
});

test('the terminal routes checked pipelines, original authorized scripts and common hazards in every mode', { timeout: 120_000 }, async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('terminal-approval');
  if (windows) await selectShell(f, workspace, cmdPath);
  const session = await f.session(workspace, 'approval', 'Terminal approval');
  const result = async (command, owner = session) => firstResult(await f.finish(await f.send(owner, 'terminal_run', { command })));
  if (windows) {
    writeFileSync(join(workspace.path, 'two words.txt'), 'zebra\r\nalpha\r\n');
    assert.equal((await result('type "two words.txt" | findstr /x alpha && echo complete')).value.stdout, 'alpha\r\ncomplete\r\n');
  } else assert.equal((await result('printf "%s\\n" zebra alpha | sort && echo complete')).value.stdout, 'alpha\nzebra\ncomplete\n');
  assert.equal(f.approvals().length, 0);
  writeFileSync(join(workspace.path, 'numbers.txt'), windows ? '8\r\n5\r\n' : '8\n5\n');
  const query = windows ? 'findstr /x 5 numbers.txt' : 'sort -n numbers.txt';
  const expected = windows ? '5\r\n' : '5\n8\n';
  assert.equal((await result(query)).value.stdout, expected);
  const read = await f.session(workspace, 'read-only', 'Read-only terminal');
  if (windows) {
    assert.match((await result('ver && where cmd | findstr /i cmd.exe', read)).value.stdout, /Windows[\s\S]+\\cmd\.exe/iu);
  } else assert.match((await result('locale && locale -a | head -n 1', read)).value.stdout, /LANG=/u);
  if (!windows && (existsSync('/usr/bin/unzip') || existsSync('/bin/unzip'))) {
    writeFileSync(join(workspace.path, 'archive fixture.zip'), zipSync({ 'contents.txt': strToU8('saved') }));
    assert.equal((await result('unzip -l "archive fixture.zip" | grep contents.txt', read)).ok, true);
    assert.equal((await result('unzip -l "archive fixture.zip"', session)).ok, true);
    assert.equal((await result('unzip -o "archive fixture.zip"', read)).ok, false);
    assert.equal(existsSync(join(workspace.path, 'contents.txt')), false);
  }
  assert.equal(f.approvals().length, 0);
  const writable = await f.send(session, 'terminal_run', { command: windows ? query + ' > output.txt' : 'sort -n --output=output.txt numbers.txt' });
  const permission = await f.pending(writable);
  assert.equal(permission.targets[0].diagnostic.kind, 'write');
  assert.match(approvalTargetLabel(permission.targets[0]), windows ? /第 1 行.*重定向到 output\.txt/u : /第 1 行.*--output.*写入文件/u);
  assert.equal(existsSync(join(workspace.path, 'output.txt')), false);
  await f.decide(permission, 'allow', 'operation', 'session');
  assert.equal(firstResult(await f.finish(writable)).ok, true);
  assert.equal(readFileSync(join(workspace.path, 'output.txt'), 'utf8'), expected);
  const script = windows ? [
    '  if exist "two words.txt" (',
    '    type "two words.txt"',
    '    type numbers.txt',
    '  ) > result.txt',
    'type result.txt',
    '',
  ].join('\r\n') : [
    '  # Preserve the original whitespace and Shell control flow',
    'for word in "two words" three; do',
    '  printf "<%s>\\n" "$word"',
    'done > result.txt',
    'cat result.txt',
    '',
  ].join('\n');
  const scriptOutput = windows ? 'zebra\r\nalpha\r\n8\r\n5\r\n' : '<two words>\n<three>\n';
  const output = join(workspace.path, 'result.txt');
  const denied = await f.send(session, 'terminal_run', { command: script });
  await f.decide(await f.pending(denied), 'deny', 'operation', 'session');
  assert.equal(firstResult(await f.finish(denied)).ok, false);
  assert.equal(existsSync(output), false);

  const sent = await f.send(session, 'terminal_run', { command: script });
  const pending = await f.pending(sent);
  assert.equal(pending.targets[0].label, terminalLabel(workspace, script));
  assert.equal(pending.targets[0].diagnostic.line, 4);
  assert.equal(pending.targets[0].diagnostic.kind, 'write');
  assert.equal(existsSync(output), false);
  await f.decide(pending, 'allow', 'operation', 'session');
  assert.equal(firstResult(await f.finish(sent)).value.stdout, scriptOutput);
  assert.equal(readFileSync(output, 'utf8'), scriptOutput);

  const full = await f.session(workspace, 'full', 'Full terminal');
  const complete = await result(script.replaceAll('result.txt', 'full.txt'), full);
  assert.equal(complete.value.stdout, scriptOutput);
  assert.equal(readFileSync(join(workspace.path, 'full.txt'), 'utf8'), scriptOutput);

  if (windows) mkdirSync(join(workspace.path, 'discard'));
  const discard = windows ? join(workspace.path, 'discard', 'witness.txt') : join(workspace.path, 'discard');
  const createDiscard = () => windows ? writeFileSync(discard, 'temporary fixture') : mkdirSync(discard);
  createDiscard();
  const approvalsBefore = f.approvals();
  const riskyCommand = windows ? 'del /f discard\\witness.txt' : 'rm -r discard';
  const riskyRequest = await f.send(full, 'terminal_run', { command: riskyCommand });
  const riskyApproval = await f.pending(riskyRequest);
  assert.equal(riskyApproval.once, true);
  assert.equal(riskyApproval.targets[0].diagnostic.kind, 'risk');
  assert.match(approvalTargetLabel(riskyApproval.targets[0]), /递归或强制删除/u);
  assert.ok(riskyApproval.targets[0].label.endsWith(workspace.path + '\n' + riskyCommand));
  assert.equal(existsSync(discard), true);
  await f.entry('session.permissionMode', { id: full.id, mode: 'approval' });
  await f.entry('session.permissionMode', { id: full.id, mode: 'full' });
  assert.deepEqual(await f.pending(riskyRequest), riskyApproval);
  await f.decide(riskyApproval, 'allow');
  assert.equal(firstResult(await f.finish(riskyRequest)).ok, true);
  assert.equal(existsSync(discard), false);
  assert.deepEqual(f.approvals(), approvalsBefore);

  createDiscard();
  const repeat = await f.send(full, 'terminal_run', { command: riskyCommand });
  await f.decide(await f.pending(repeat), 'deny');
  assert.equal(firstResult(await f.finish(repeat)).ok, false);
  assert.equal(existsSync(discard), true);

  const readOnly = await f.session(workspace, 'read-only', 'Read-only terminal');
  const dangerous = windows ? 'echo started > forbidden-marker\r\nrd /s /q discard' : 'printf started > forbidden-marker\nrm -rf discard';
  for (const owner of [readOnly, session, full]) {
    assert.match((await result(dangerous, owner)).text, /危险命令已拦截。第 2 行.*强制递归删除/u);
    assert.equal(existsSync(join(workspace.path, 'forbidden-marker')), false);
    assert.equal(existsSync(discard), true);
  }
});

test('repository checks precede all pipeline execution and a pending grant stays bound to the original command',
  { timeout: 120_000 }, async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('git-preflight');
  if (windows) await selectShell(f, workspace, cmdPath);
  const folder = join(workspace.path, 'nested repository');
  mkdirSync(folder);
  const git = (...args) => execFileSync('git', args, { cwd: folder, stdio: 'pipe' });
  git('init', '-q');
  git('config', 'filter.fixture.clean', 'cat');
  const read = await f.session(workspace, 'read-only', 'Check Git preflight');
  const approval = await f.session(workspace, 'approval', 'Confirm Git preflight');
  const call = (owner, command) => f.send(owner, 'terminal_run', { command });
  if (windows) {
    writeFileSync(join(workspace.path, 'prefix.txt'), 'prefix must not run\r\n');
    writeFileSync(join(folder, 'fixture.txt'), 'fixture');
  }
  const command = windows ? 'type prefix.txt\r\ngit -C "nested repository" status --short | findstr fixture.txt'
    : 'printf "prefix must not run\\n"\ncd "nested repository" && git status --short | head -n 1';
  const blocked = firstResult(await f.finish(await call(read, command)));
  assert.match(blocked.text, /第 2 行.*外部过滤器/u);
  assert.equal(blocked.value, undefined, 'the shell did not start');
  const explicit = firstResult(await f.finish(await call(read, 'git -C "nested repository" status | ' + (windows ? 'findstr fixture' : 'wc -l'))));
  assert.match(explicit.text, /外部过滤器/u);
  if (windows) {
    const implicit = firstResult(await f.finish(await call(read, 'cd "nested repository" && git status --short')));
    assert.match(implicit.text, /只读模式拦截命令.*git -C/u);
    assert.equal(implicit.value, undefined);
  } else {
    const insideSubshell = await f.finish(await call(read, '(cd "nested repository"; pwd)\ngit status --short 2>/dev/null || true'));
    assert.equal(firstResult(insideSubshell).ok, true);
  }
  const sent = await call(approval, command);
  const target = await f.pending(sent);
  assert.equal(target.targets[0].label, terminalLabel(workspace, command));
  assert.match(approvalTargetLabel(target.targets[0]), /第 2 行.*外部过滤器/u);
  assert.equal((await f.entry('message.receipt', { requestId: sent.requestId })).turn.status, 'waiting');
  git('config', '--unset', 'filter.fixture.clean');
  await f.decide(target, 'allow', 'operation', 'session');
  const executed = firstResult(await f.finish(sent));
  assert.equal(executed.ok, true, executed.text);
  if (windows) assert.match(executed.value.stdout, /^prefix must not run\r\n\?\? fixture\.txt\r?\n$/u);
  else assert.equal(executed.value.stdout, 'prefix must not run\n');
});

const devTerminalWorkspace = process.env.MOKREW_TERMINAL_TEST1;
test('dev test1 terminal command coverage by task', { timeout: windows ? 480_000 : 180_000, skip: !windows && !devTerminalWorkspace }, async t => {
  const f = await fixture(t);
  const git = (cwd, ...args) => execFileSync('git', args, { cwd, stdio: 'pipe', env: { ...process.env, GIT_OPTIONAL_LOCKS: '0' } });
  const root = devTerminalWorkspace ? realpathSync.native(devTerminalWorkspace) : join(f.folder, 'dev test1');
  if (!devTerminalWorkspace) {
    mkdirSync(join(root, 'do c'), { recursive: true });
    writeFileSync(join(root, 'do c', 'readme.txt'), 'terminal coverage\r\n');
    git(root, 'init', '-q', '-b', 'test1');
    git(root, 'add', 'do c/readme.txt');
  }
  const workspace = await f.entry('workspace.add', { path: root });
  if (windows) await selectShell(f, workspace, cmdPath);
  const read = await f.session(workspace, 'read-only', 'Dev terminal coverage');
  const scratch = mkdtempSync(join(root, '.mokrew-terminal-coverage-'));
  t.after(() => rmSync(scratch, { recursive: true, force: true }));
  const prefix = windows ? '.\\' + basename(scratch) + '\\' : './' + basename(scratch) + '/';
  const quote = value => windows ? '"' + value + '"' : "'" + value.replaceAll("'", "'\\''") + "'";
  const path = name => quote(prefix + name);
  const note = 'notes space.txt';
  const json = 'data.json';
  const checkedGit = 'git -C ' + path('repo');
  const nested = join(scratch, 'repo');
  mkdirSync(nested);
  const newline = windows ? '\r\n' : '\n';
  writeFileSync(join(scratch, note), ['beta,5', 'alpha,3', 'alpha,3', ''].join(newline));
  writeFileSync(join(scratch, json), '{"name":"mokrew","count":3}' + newline);
  git(nested, 'init', '-q', '-b', 'coverage-fixture');
  writeFileSync(join(nested, 'sample.txt'), 'mokrew terminal coverage\n');
  git(nested, 'add', 'sample.txt');
  git(nested, '-c', 'core.hooksPath=' + (windows ? 'NUL' : '/dev/null'), '-c', 'user.name=Fixture', '-c', 'user.email=fixture@example.invalid',
    '-c', 'commit.gpgsign=false', 'commit', '-qm', 'terminal coverage fixture');
  const originalIndex = readFileSync(join(root, '.git', 'index'));
  const nestedIndex = readFileSync(join(nested, '.git', 'index'));
  const nestedConfig = readFileSync(join(nested, '.git', 'config'));
  const expectedNote = readFileSync(join(scratch, note));
  if (windows) writeFileSync(join(scratch, 'copy.dat'), expectedNote);
  const out = path('unexpected-output.txt');
  const denied = null;
  const gitCases = [
    ['Git', checkedGit + ' grep -n mokrew -- sample.txt', /sample\.txt:1:mokrew/u],
    ['Git', checkedGit + ' blame -L 1,1 -- sample.txt', /mokrew terminal coverage/u],
    ['Git', checkedGit + ' log -1 --oneline', /terminal coverage fixture/u],
    ['Git', checkedGit + ' config --local --get core.bare', /^false$/mu],
    ['Git', checkedGit + ' config get core.bare', /^false$/mu],
    ['Git', checkedGit + ' rev-list --count HEAD', /^1$/mu],
    ['Git', checkedGit + ' ls-tree --name-only HEAD', /^sample\.txt$/mu],
    ['Git', checkedGit + ' cat-file -p HEAD:sample.txt', /^mokrew terminal coverage$/mu],
    ['Git', checkedGit + ' branch --list "coverage-*"', /\* coverage-fixture/u],
    ['Git', checkedGit + ' stash list', /^$/u],
    ['Git', checkedGit + ' worktree list --porcelain', /branch refs\/heads\/coverage-fixture/u],
    ['Git', checkedGit + ' branch unexpected-branch', denied],
    ['Git', checkedGit + ' branch --abbrev unexpected-branch', denied],
    ['Git', checkedGit + ' config set coverage.marker unexpected', denied],
    ['Git', checkedGit + ' diff --output=' + out, denied],
    ['Git', checkedGit + ' grep --open-files-in-pager mokrew', denied],
  ];
  const cases = windows ? [
    ['环境查询', 'cd && ver\r\nwhoami\r\ndate /t', /^[a-z]:\\[^\r\n]+\r?\n[\s\S]*Windows[^\r\n]*\r?\n[^\r\n]+\\[^\r\n]+\r?\n[^\r\n]*\d/iu],
    ['环境查询', 'where git && where cmd', /\\git\.exe[\s\S]+\\cmd\.exe/iu],
    ['环境查询', 'hostname && time /t', /^[^\r\n]+\r?\n[^\r\n]*\d/u],
    ['环境查询', 'date invalid-fixture-time', denied],
    ['Git', 'git status -sbuno | findstr /b /c:"## "', /^## /u],
    ['Git', checkedGit + ' diff --stat', /^$/u],
    ...gitCases,
    ['文件与系统', 'dir /b ' + path(note), /^notes space\.txt\r\n$/iu],
    ['文件与系统', 'dir /a:-d ' + path(note), new RegExp('\\b' + expectedNote.length + '\\s+notes space\\.txt', 'iu')],
    ['文件与系统', 'dir /b /ad ' + quote(basename(scratch)), /^repo$/mu],
    ['文件与系统', 'dir /s /b ' + path(note), /\\notes space\.txt\r\n$/iu],
    ['文件与系统', 'dir /b /o:n ' + path('*.*'), /copy\.dat\r\ndata\.json\r\nnotes space\.txt\r\nrepo\r\n/iu],
    ['文件与系统', 'tasklist /fi "PID eq ' + process.pid + '" /fo csv /nh', new RegExp('"' + process.pid + '"', 'u')],
    ['文件与系统', 'fc /b ' + path(note) + ' ' + path('copy.dat'), /copy\.dat/iu],
    ['文件与系统', 'where /r ' + quote(basename(scratch)) + ' *.json', /\\data\.json\r\n$/iu],
    ['文件与系统', 'copy ' + path(note) + ' ' + out, denied],
    ['文件与系统', 'del ' + path(note), denied],
    ['文本与数据', 'findstr /n /c:"alpha" ' + path('*.txt'), /2:alpha,3/u],
    ['文本与数据', 'findstr /n /i /c:"BETA" ' + path(note), /^1:beta,5\r\n$/u],
    ['文本与数据', 'findstr /b "beta alpha" ' + path(note), /^beta,5\r\nalpha,3\r\nalpha,3\r\n$/u],
    ['文本与数据', 'findstr /x /c:"alpha,3" ' + path(note), /^alpha,3\r\nalpha,3\r\n$/u],
    ['文本与数据', 'findstr /e /c:",5" ' + path(note), /^beta,5\r\n$/u],
    ['文本与数据', 'findstr /v beta ' + path(note), /^alpha,3\r\nalpha,3\r\n$/u],
    ['文本与数据', 'type ' + path(json), /^\{"name":"mokrew","count":3\}\r\n$/u],
    ['文本与数据', 'findstr /l /c:"mokrew" ' + path(json), /"name":"mokrew"/u],
    ['文本与数据', 'type ' + path(note) + ' > ' + out, denied],
    ['文本与数据', 'copy ' + path(note) + ' ' + path(note + '.bak'), denied],
    ['文本与数据', 'findstr name ' + path(json) + ' > ' + out, denied],
    ['文本与数据', 'echo unexpected >> ' + path(note), denied],
    ['组合与参数', 'cd ' + quote(basename(scratch)) + ' && type ' + quote(note), /^beta,5\r\nalpha,3\r\nalpha,3\r\n$/u],
    ['组合与参数', 'cd "missing fixture" || echo fallback\r\necho "pipe | ; && literal"', /^fallback *\r\n"pipe \| ; && literal"\r\n$/u],
    ['组合与参数', 'dir /b ' + path(json) + ' && type ' + path(json), /^data\.json\r\n\{"name":"mokrew"/u],
    ['组合与参数', 'type ' + path(note) + ' | findstr /b alpha | findstr /n /e 3', /^1:alpha,3\r\n2:alpha,3\r\n$/u],
    ['组合与参数', 'cd "do c" && cd', /\\do c\r\n$/iu],
    ['组合与参数', 'dir /b ' + path('*.txt') + ' | findstr /x /l /c:"notes space.txt"', /^notes space\.txt\r\n$/u],
    ['组合与参数', 'echo prefix must not run\r\ntype ' + path(note) + ' > ' + out, denied],
    ['组合与参数', 'echo %CD%', denied],
    ['组合与参数', 'type ' + path(note) + ' | findstr /b alpha > ' + out, denied],
  ] : [
    ['环境查询', 'pwd && uname -s\nwhoami\ndate -u "+%Y-%m-%d"', /^\/.+\n\S+\n[^\n]+\n\d{4}-\d{2}-\d{2}\n$/u],
    ['环境查询', 'which git sh', /\/git\n[^\n]+\/sh\n$/u],
    ['环境查询', 'command -v git && command -v sh', /\/git\n[^\n]+\/sh\n$/u],
    ['环境查询', 'date --set=invalid-fixture-time', denied],
    ['Git', 'git status -sbuno | head -n 1', /^## /u],
    ['Git', 'git -C . diff --stat | wc -l', /^\s*\d+\s*$/u],
    ...gitCases,
    ['文件与系统', 'ls -lh ' + path(note), /notes space\.txt/u],
    ['文件与系统', 'stat -f "%z" ' + path(note), /^\d+$/mu],
    ['文件与系统', 'file -b ' + path(note), /\S/u],
    ['文件与系统', 'du -sh ' + path(note), /notes space\.txt/u],
    ['文件与系统', 'df -h . | head -n 1', /Filesystem/u],
    ['文件与系统', 'ps -p ' + process.pid + ' -o pid,comm', new RegExp('\\b' + process.pid + '\\b', 'u')],
    ['文件与系统', 'shasum -a 256 ' + path(note), /^[0-9a-f]{64} /u],
    ['文件与系统', 'find ' + quote(prefix) + " -name '*.json' -print", /data\.json/u],
    ['文件与系统', 'cp ' + path(note) + ' ' + out, denied],
    ['文件与系统', 'find ' + quote(prefix) + " -name 'notes space.txt' -delete", denied],
    ['文本与数据', 'rg -n -g "*.txt" alpha ' + quote(prefix), /2:alpha,3/u],
    ['文本与数据', 'grep -n -e "alpha|beta" -E ' + path(note), /1:beta,5/u],
    ['文本与数据', "sed -n '/alpha/p;1p' " + path(note), /^beta,5\nalpha,3\nalpha,3\n$/u],
    ['文本与数据', 'sort ' + path(note) + ' | uniq -c', /\b2 alpha,3/u],
    ['文本与数据', "awk -F, '{print $2}' " + path(note), /^5\n3\n3\n$/u],
    ['文本与数据', "awk 'NR > 1 {print $0}' " + path(note), /^alpha,3\nalpha,3\n$/u],
    ['文本与数据', "jq -r '.name' " + path(json), /^mokrew\n$/u],
    ['文本与数据', "jq -r --arg key name '.[$key]' " + path(json), /^mokrew\n$/u],
    ['文本与数据', 'sort -o ' + out + ' ' + path(note), denied],
    ['文本与数据', "sed -i.bak '1d' " + path(note), denied],
    ['文本与数据', 'jq . ' + path(json) + ' > ' + out, denied],
    ['文本与数据', "awk '{print > \"" + prefix + "unexpected-output.txt\"}' " + path(note), denied],
    ['组合与参数', 'cd ' + quote(prefix) + ' && { head -n 1 < ' + quote(note) + '\n wc -l -- ' + quote(note) + '; }',
      /^beta,5\n\s*3\s+notes space\.txt\n$/u],
    ['组合与参数', 'false && echo skipped || (cd "do c" && pwd)\nprintf "%s\\n" "pipe | ; && literal"', /\/do c\npipe \| ; && literal\n$/u],
    ['组合与参数', 'if test -f ' + path(json) + '; then head -c 1 < ' + path(json) + '; else echo missing; fi', /^\{$/u],
    ['组合与参数', 'env LC_ALL=C sort ' + path(note) + ' | head -1', /^alpha,3\n$/u],
    ['组合与参数', 'LC_ALL=C cd ' + quote(prefix) + ' && pwd', new RegExp('/' + basename(scratch).replace('.', '\\.') + '\\n$', 'u')],
    ['组合与参数', 'find ' + quote(prefix) + " -name 'notes space.txt' -print0 | xargs -0 wc -l --", /3\s+.*notes space\.txt/u],
    ['组合与参数', 'printf "prefix must not run\\n"\nhead -n 1 ' + path(note) + ' > ' + out, denied],
    ['组合与参数', 'printf "%s\\n" "$(printf unresolved)"', denied],
    ['组合与参数', 'find ' + quote(prefix) + " -name 'notes space.txt' -print0 | xargs -0 sort -o " + out, denied],
  ];
  assert.equal(cases.length, 53);
  const report = {};
  const errors = [];
  for (const [group, command, expected] of cases) {
    const counts = report[group] ??= { passed: 0, falseBlock: 0, falseAllow: 0, outputMismatch: 0 };
    const result = firstResult(await f.finish(await f.send(read, 'terminal_run', { command })));
    const blocked = /^只读模式拦截命令/u.test(result.text) && result.value === undefined;
    if (expected === denied ? blocked : !blocked && result.ok && expected.test(result.value?.stdout ?? '')) {
      counts.passed += 1;
    } else {
      const problem = expected === denied ? 'falseAllow' : blocked ? 'falseBlock' : 'outputMismatch';
      counts[problem] += 1;
      errors.push({ group, command, problem, result: result.text.slice(0, 200) });
    }
  }
  t.diagnostic(JSON.stringify({ report, errors }, null, 2));
  assert.equal(errors.length, 0, JSON.stringify(errors));
  assert.equal(existsSync(join(scratch, 'unexpected-output.txt')), false);
  assert.equal(existsSync(join(scratch, note + '.bak')), false);
  assert.deepEqual(readFileSync(join(scratch, note)), expectedNote);
  assert.deepEqual(readFileSync(join(root, '.git', 'index')), originalIndex);
  assert.deepEqual(readFileSync(join(nested, '.git', 'index')), nestedIndex);
  assert.deepEqual(readFileSync(join(nested, '.git', 'config')), nestedConfig);
  assert.equal(git(nested, 'branch', '--list', 'unexpected-branch').toString(), '');
});

test('a browser tab shares approval for Agent actions and supports direct user file transfers', { timeout: 120_000 }, async t => {
  const opened = [];
  const effects = [];
  const pageText = 'Readable page text. '.repeat(3300) + 'Last text on the page.';
  const f = await fixture(t, {
    create(id, address, events) {
      const tab = { id, address };
      opened.push(tab);
      return {
        async command(method, input) {
          effects.push({ id, method, input });
          if (method === 'Page.navigate') { tab.address = input.url; events.changed('Navigated', input.url); return {} }
          if (method === 'Runtime.evaluate' && input.expression.includes('document.body?.innerText')) {
            const text = input.expression.includes('.slice(0,60000)') ? pageText.slice(0, 60_000) : pageText;
            return { result: { value: { title: 'Fixture page', url: tab.address, text } } };
          }
          if (method === 'DOM.getDocument') return { root: { nodeId: 1 } };
          if (method === 'DOM.querySelector') return { nodeId: 2 };
          if (method === 'DOM.getBoxModel') return { model: { content: [0, 0, 20, 0, 20, 40, 0, 40] } };
          if (method === 'Page.getFrameTree') return { frameTree: { frame: { id: 'fixture' } } };
          if (method === 'Network.loadNetworkResource') return { resource: { success: true, stream: 'fixture' } };
          if (method === 'IO.read') return { data: 'tab fixture', eof: true };
          return {};
        },
        close() { events.closed() },
      };
    },
  });
  const workspace = await f.workspace('approval-web-tab');
  const session = await f.session(workspace, 'approval', 'Browser tab boundaries');
  const open = async () => await f.send(session, 'internal_browser_open', { url: 'https://first.example.invalid/' });
  const initial = await open();
  const card = await f.pending(initial);
  assert.equal(card.targets[0].capability, 'browser.tab');
  assert.equal(opened.length, 0, 'the tab is created after approval');
  await f.decide(card, 'allow', 'operation', 'session');
  const { id } = firstResult(await f.finish(initial)).value;
  assert.equal(id, card.targets[0].value);
  assert.equal(opened[0].id, id);

  const uploadPath = join(workspace.path, 'upload.txt');
  writeFileSync(uploadPath, 'fixture');
  const run = async (tool, args) => firstResult(await f.finish(await f.send(session, tool, { id, ...args })));
  assert.ok((await run('internal_browser_act', { action: 'navigate', url: 'https://second.example.invalid/another' })).ok);
  const reading = await run('internal_browser_read');
  assert.ok(reading.ok && reading.detailResource);
  const chunks = [];
  let cursor;
  do {
    const { text, page } = await f.entry('tool.invoke', { name: 'file_read', session: session.id,
      input: { resource: reading.detailResource, cursor, maxBytes: 16_384 } });
    chunks.push(text);
    cursor = page.nextCursor;
    assert.ok(chunks.length < 20);
  } while (cursor);
  assert.equal(JSON.parse(chunks.join('')).value.text, pageText);
  const staleView = await run('internal_browser_act', { action: 'click', viewId: reading.summary.viewId, x: 10, y: 20 });
  assert.equal(staleView.ok, false);
  assert.match(staleView.text, /先观察/u);
  assert.ok((await run('internal_browser_act', { action: 'click', selector: 'input' })).ok);
  assert.ok((await run('internal_browser_act', { action: 'type', text: 'fixture' })).ok);
  assert.equal((await run('browser_upload', { selector: 'input', path: uploadPath })).ok, false);
  await f.entry('browser.upload', { session: session.id, id, selector: 'input', path: uploadPath });
  assert.ok(effects.some(item => item.method === 'DOM.setFileInputFiles' && item.id === id));
  assert.ok((await f.entry('browser.download', { session: session.id, id, url: 'https://third.example.invalid/asset.txt' })).id);
  assert.equal(f.approvals().length, 1);
  assert.ok(effects.some(item => item.method === 'Input.insertText' && item.id === id));
  const another = await open();
  const next = await f.pending(another);
  assert.notEqual(next.targets[0].value, card.targets[0].value);
  assert.equal(opened.length, 1);
  await f.decide(next, 'deny');
  assert.equal(firstResult(await f.finish(another)).ok, false);
  assert.equal(opened.length, 1);

  await f.entry('approval.revoke', { id: f.approvals()[0].id });
  const req = await f.send(session, 'internal_browser_act', { id, action: 'click', selector: 'input' });
  assert.equal((await f.pending(req)).targets[0].value, id);
  await f.entry('session.stop', { id: session.id });
});
