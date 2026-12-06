import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

function text(content) {
  return [{ choices: [{ delta: { content } }] }, { choices: [{ delta: {}, finish_reason: 'stop' }] }];
}

async function fixture(t, browserHost) {
  const folder = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-approval-test-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(folder, 'default');
  const data = join(folder, 'data');
  let runtime;
  t.after(async () => {
    try { await runtime?.close(); } finally {
      rmSync(folder, { recursive: true, force: true });
      if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
      else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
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
        const { name, input } = JSON.parse(last.content);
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
  const entry = (action, data) => runtime.dispatch(action, data);
  const pending = async request => {
    const end = Date.now() + 14000;
    while (Date.now() < end) {
      const state = await entry('message.receipt', { requestId: request.requestId });
      const turn = state.turn;
      if (turn?.status === 'waiting') {
        const call = turn.steps.flatMap(step => step.tools ?? []).find(tool => tool.state === 'permission');
        assert.ok(call, 'waiting turn exposes a pending tool call');
        assert.ok(call.authorization?.targets?.length, 'pending call exposes its operation targets');
        return { sessionId: request.sessionId, turnId: turn.id, callId: call.id, approvalId: call.authorization.id,
          targets: call.authorization.targets };
      }
      assert.ok(!turn || turn.status === 'running', 'expected a waiting turn, got ' + JSON.stringify(turn));
      await delay(25);
    }
    assert.fail('timed out waiting for authorization');
  };
  return {
    folder, advertised, entry, pending, approvals: () => runtime.snapshot().approvals,
    async reopen() { await runtime.close(); runtime = new RunningTree(data, browserHost); },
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
      const { turn } = await runtime.dispatch('message.wait', { requestId: request.requestId }, AbortSignal.timeout(18000));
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
    const write = (session, path, content) => f.send(session, 'file_write', { path, content });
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
    const send = (path, content) => f.send(session, 'file_write', { path, content });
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

test('read-only Agent gets structured terminal queries without granting Shell execution', { timeout: 120_000 }, async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('readonly-query');
  const session = await f.session(workspace, 'read-only', 'Read-only terminal');
  const project = workspace.path;
  mkdirSync(join(project, 'src'));
  const textPath = join(project, 'src', 'note.txt');
  writeFileSync(textPath, 'start\nfixture needle\nlast line\n');
  const run = async (query, args = {}) => firstResult(await f.finish(await f.send(session, 'terminal_query', { query, ...args })));
  assert.equal((await run('pwd')).value, project);
  assert.ok(f.advertised[0].includes('terminal_query'));
  assert.ok(!f.advertised[0].includes('terminal_run'));
  assert.equal((await run('ls')).value.items[0].name, 'src');
  assert.equal((await run('head', { path: 'src/note.txt', limit: 1 })).text, 'start');
  assert.equal((await run('tail', { path: 'src/note.txt', limit: 1 })).text, 'last line');
  assert.equal((await run('wc', { path: 'src/note.txt' })).value.lines, 3);
  assert.equal((await run('stat', { path: 'src/note.txt' })).value.kind, 'file');
  assert.match((await run('sha256', { path: 'src/note.txt' })).text, /^[a-f0-9]{64}$/u);
  assert.equal((await run('find', { pattern: '.txt' })).value.hits[0].path, textPath);
  assert.equal((await run('grep', { pattern: 'needle' })).value.hits[0].line, 2);
  assert.equal((await run('runtime')).value.platform, process.platform);
  assert.equal((await run('pwd', { command: 'arbitrary' })).ok, false);
  assert.equal((await run('pwd; ls')).ok, false);
  assert.equal((await run('which', { program: './custom' })).ok, false);
  assert.equal(f.approvals().length, 0);
  const rejected = firstResult(await f.finish(await f.send(session, 'terminal_run', { command: 'git status' })));
  assert.equal(rejected.ok, false);

  const version = await run('git-version');
  if (version.ok) {
    const repo = (...args) => execFileSync('git', args, { cwd: project, stdio: ['ignore', 'pipe', 'ignore'] });
    repo('init', '-b', 'fixture-branch');
    repo('add', 'src/note.txt');
    assert.match((await run('git-staged')).text, /note\.txt/u);
    repo('-c', 'user.name=mokrew Fixture', '-c', 'user.email=fixture@example.invalid', '-c', 'commit.gpgsign=false', 'commit', '-m', 'initial fixture');
    writeFileSync(textPath, 'modified fixture\n');
    writeFileSync(join(project, 'untracked.txt'), 'untracked fixture\n');
    const index = readFileSync(join(project, '.git', 'index'));
    assert.equal((await run('git-branch')).text, 'fixture-branch');
    assert.match((await run('git-head')).text, /^[a-f0-9]{40,64}$/u);
    assert.match((await run('git-log')).text, /initial fixture/u);
    assert.match((await run('git-unstaged')).text, /note\.txt/u);
    assert.match((await run('git-untracked')).text, /untracked\.txt/u);
    const status = await run('git-status');
    assert.ok(status.value.unstaged.some(item => item.endsWith('note.txt')));
    assert.deepEqual(status.value.untracked, ['untracked.txt']);
    assert.deepEqual(readFileSync(join(project, '.git', 'index')), index);
  }
});

test('a browser tab shares approval with its navigation, clicks, typing, and transfers', { timeout: 120_000 }, async t => {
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
  const open = async () => await f.send(session, 'browser_open', { url: 'https://first.example.invalid/' });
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
  assert.ok((await run('browser_navigate', { url: 'https://second.example.invalid/another' })).ok);
  const reading = await run('browser_read');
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
  assert.ok((await run('browser_click', { x: 10, y: 20 })).ok);
  assert.ok((await run('browser_type', { text: 'fixture' })).ok);
  assert.ok((await run('browser_upload', { selector: 'input', path: uploadPath })).ok);
  assert.ok((await run('browser_download', { url: 'https://third.example.invalid/asset.txt' })).ok);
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
  const req = await f.send(session, 'browser_click', { id, x: 10, y: 20 });
  assert.equal((await f.pending(req)).targets[0].value, id);
  await f.entry('session.stop', { id: session.id });
});
