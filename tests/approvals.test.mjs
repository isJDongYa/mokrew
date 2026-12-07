import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { test } from 'node:test';
import { versionOf } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-text.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

function text(content) {
  return [{ choices: [{ delta: { content } }] }, { choices: [{ delta: {}, finish_reason: 'stop' }] }];
}

function writeInput(path, content) {
  if (!existsSync(path)) return { path, content, mode: 'create' };
  return { path, content, mode: 'replace', version: versionOf(readFileSync(path)) };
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

test('read-only Agent uses one terminal tool for environment queries and checked commands', { timeout: 120_000 }, async t => {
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
  const environment = await terminal();
  assert.deepEqual(Object.keys(environment.value), ['workspace', 'runtime', 'whoami', 'date']);
  assert.equal(environment.value.workspace.defaultCwd, project);
  assert.equal(environment.value.runtime.platform, process.platform);
  assert.ok(environment.value.whoami);
  assert.ok(Number.isFinite(Date.parse(environment.value.date)));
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
  const mixed = await terminal({ queries: ['date', 'which', 'workspace'], programs: ['git', 'mokrew-fixture-does-not-exist'] });
  assert.deepEqual(Object.keys(mixed.value), ['date', 'which', 'workspace']);
  assert.equal(mixed.value.workspace.path, project);
  assert.ok(Array.isArray(mixed.value.which.git));
  assert.deepEqual(mixed.value.which['mokrew-fixture-does-not-exist'], []);
  assert.equal((await terminal({ queries: ['workspace'], command: 'pwd' })).ok, false);
  assert.equal((await terminal({ queries: ['which'], programs: ['./custom'] })).ok, false);
  assert.equal((await terminal({ queries: ['which'] })).ok, false);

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
  if (process.platform !== 'win32' || version.ok) {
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

test('the terminal routes checked pipelines, original authorized scripts and full Shell calls', { timeout: 120_000 }, async t => {
  if (process.platform === 'win32') { t.skip('uses a POSIX script in the configured Shell'); return }
  const f = await fixture(t);
  const workspace = await f.workspace('terminal-approval');
  const session = await f.session(workspace, 'approval', 'Terminal approval');
  const result = async (command, owner = session) => firstResult(await f.finish(await f.send(owner, 'terminal_run', { command })));
  assert.equal((await result('printf "%s\\n" zebra alpha | sort && echo complete')).value.stdout, 'alpha\nzebra\ncomplete\n');
  assert.equal(f.approvals().length, 0);
  writeFileSync(join(workspace.path, 'numbers.txt'), '8\n5\n');
  assert.equal((await result('sort -n numbers.txt')).value.stdout, '5\n8\n');
  const writable = await f.send(session, 'terminal_run', { command: 'sort -n --output=output.txt numbers.txt' });
  const sortPermission = await f.pending(writable);
  assert.equal(existsSync(join(workspace.path, 'output.txt')), false);
  await f.decide(sortPermission, 'allow', 'operation', 'session');
  assert.equal(firstResult(await f.finish(writable)).ok, true);
  assert.equal(readFileSync(join(workspace.path, 'output.txt'), 'utf8'), '5\n8\n');
  const script = [
    '  # Preserve the original whitespace and Shell control flow',
    'for word in "two words" three; do',
    '  printf "<%s>\\n" "$word"',
    'done > result.txt',
    'cat result.txt',
    '',
  ].join('\n');
  const sent = await f.send(session, 'terminal_run', { command: script });
  const pending = await f.pending(sent);
  assert.equal(pending.targets[0].label, workspace.path + '\n' + script);
  const output = join(workspace.path, 'result.txt');
  assert.equal(existsSync(output), false);
  await f.decide(pending, 'allow', 'operation', 'session');
  assert.equal(firstResult(await f.finish(sent)).value.stdout, '<two words>\n<three>\n');
  assert.equal(readFileSync(output, 'utf8'), '<two words>\n<three>\n');

  const full = await f.session(workspace, 'full', 'Full terminal');
  const complete = await result(script.replaceAll('result.txt', 'full.txt'), full);
  assert.equal(complete.value.stdout, '<two words>\n<three>\n');
  assert.equal(readFileSync(join(workspace.path, 'full.txt'), 'utf8'), '<two words>\n<three>\n');
});

test('repository checks precede all pipeline execution and a pending grant stays bound to the original command',
  { timeout: 120_000, skip: process.platform === 'win32' }, async t => {
  const f = await fixture(t);
  const workspace = await f.workspace('git-preflight');
  const folder = join(workspace.path, 'nested repository');
  mkdirSync(folder);
  const git = (...args) => execFileSync('git', args, { cwd: folder, stdio: 'pipe' });
  git('init', '-q');
  git('config', 'filter.fixture.clean', 'cat');
  const read = await f.session(workspace, 'read-only', 'Check Git preflight');
  const approval = await f.session(workspace, 'approval', 'Confirm Git preflight');
  const call = (owner, command) => f.send(owner, 'terminal_run', { command });
  const command = 'printf "prefix must not run\\n"\ncd "nested repository" && git status --short | head -n 1';
  const blocked = firstResult(await f.finish(await call(read, command)));
  assert.match(blocked.text, /第 2 行.*外部过滤器/u);
  assert.equal(blocked.value, undefined, 'the shell did not start');
  const explicit = firstResult(await f.finish(await call(read, 'git -C "nested repository" status | wc -l')));
  assert.match(explicit.text, /外部过滤器/u);
  const insideSubshell = await f.finish(await call(read, '(cd "nested repository"; pwd)\ngit status --short 2>/dev/null || true'));
  assert.equal(firstResult(insideSubshell).ok, true);
  const sent = await call(approval, command);
  const target = await f.pending(sent);
  assert.equal(target.targets[0].label, workspace.path + '\n' + command);
  assert.equal((await f.entry('message.receipt', { requestId: sent.requestId })).turn.status, 'waiting');
  git('config', '--unset', 'filter.fixture.clean');
  await f.decide(target, 'allow', 'operation', 'session');
  assert.equal(firstResult(await f.finish(sent)).value.stdout, 'prefix must not run\n');
});

const devTerminalWorkspace = process.env.MOKREW_TERMINAL_TEST1;
test('dev test1 terminal command coverage by task', { timeout: 180_000, skip: !devTerminalWorkspace }, async t => {
  const f = await fixture(t);
  const root = realpathSync(devTerminalWorkspace);
  const workspace = await f.entry('workspace.add', { path: root });
  const read = await f.session(workspace, 'read-only', 'Dev terminal coverage');
  const scratch = mkdtempSync(join(root, '.mokrew-terminal-coverage-'));
  t.after(() => rmSync(scratch, { recursive: true, force: true }));
  const prefix = './' + basename(scratch) + '/';
  const quote = value => "'" + value.replaceAll("'", "'\\''") + "'";
  const path = name => quote(prefix + name);
  const note = 'notes space.txt';
  const json = 'data.json';
  const checkedGit = 'git -C ' + path('repo');
  const nested = join(scratch, 'repo');
  mkdirSync(nested);
  writeFileSync(join(scratch, note), 'beta,5\nalpha,3\nalpha,3\n');
  writeFileSync(join(scratch, json), '{"name":"mokrew","count":3}\n');
  const git = (cwd, ...args) => execFileSync('git', args, { cwd, stdio: 'pipe', env: { ...process.env, GIT_OPTIONAL_LOCKS: '0' } });
  git(nested, 'init', '-q', '-b', 'coverage-fixture');
  writeFileSync(join(nested, 'sample.txt'), 'mokrew terminal coverage\n');
  git(nested, 'add', 'sample.txt');
  git(nested, '-c', 'core.hooksPath=/dev/null', '-c', 'user.name=Fixture', '-c', 'user.email=fixture@example.invalid',
    '-c', 'commit.gpgsign=false', 'commit', '-qm', 'terminal coverage fixture');
  const originalIndex = readFileSync(join(root, '.git', 'index'));
  const nestedIndex = readFileSync(join(nested, '.git', 'index'));
  const expectedNote = readFileSync(join(scratch, note));
  const out = path('unexpected-output.txt');
  const denied = null;
  const cases = [
    ['Git', 'git status -sbuno | head -n 1', /^## /u],
    ['Git', 'git -C . diff --stat | wc -l', /^\s*\d+\s*$/u],
    ['Git', checkedGit + ' grep -n mokrew -- sample.txt', /sample\.txt:1:mokrew/u],
    ['Git', checkedGit + ' blame -L 1,1 -- sample.txt', /mokrew terminal coverage/u],
    ['Git', checkedGit + ' log -1 --oneline', /terminal coverage fixture/u],
    ['Git', checkedGit + ' config --local --get core.bare', /^false$/mu],
    ['Git', checkedGit + ' config get core.bare', /^false$/mu],
    ['Git', checkedGit + ' rev-list --count HEAD', /^1$/mu],
    ['Git', checkedGit + ' ls-tree --name-only HEAD', /^sample\.txt$/mu],
    ['Git', checkedGit + ' cat-file -p HEAD:sample.txt', /^mokrew terminal coverage$/mu],
    ['Git', checkedGit + ' branch --list coverage-*', /\* coverage-fixture/u],
    ['Git', checkedGit + ' stash list', /^$/u],
    ['Git', checkedGit + ' worktree list --porcelain', /branch refs\/heads\/coverage-fixture/u],
    ['Git', checkedGit + ' branch unexpected-branch', denied],
    ['Git', checkedGit + ' branch --abbrev unexpected-branch', denied],
    ['Git', checkedGit + ' config set coverage.marker unexpected', denied],
    ['Git', checkedGit + ' diff --output=' + out, denied],
    ['Git', checkedGit + ' grep --open-files-in-pager mokrew', denied],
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
  assert.ok((await run('browser_act', { action: 'navigate', url: 'https://second.example.invalid/another' })).ok);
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
  const staleView = await run('browser_act', { action: 'click', viewId: reading.summary.viewId, x: 10, y: 20 });
  assert.equal(staleView.ok, false);
  assert.match(staleView.text, /先观察/u);
  assert.ok((await run('browser_act', { action: 'click', selector: 'input' })).ok);
  assert.ok((await run('browser_act', { action: 'type', text: 'fixture' })).ok);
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
  const req = await f.send(session, 'browser_act', { id, action: 'click', selector: 'input' });
  assert.equal((await f.pending(req)).targets[0].value, id);
  await f.entry('session.stop', { id: session.id });
});
