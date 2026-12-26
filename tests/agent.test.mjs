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
import { createHash, randomUUID } from 'node:crypto';
import { execFile, spawn } from 'node:child_process';
import { EventEmitter, once } from 'node:events';
import { chmodSync, copyFileSync, existsSync, lstatSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, renameSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { homedir, release as kernelRelease, tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { promisify } from 'node:util';
import { spawn as spawnTerminal } from 'node-pty';
import { terminalStartupTimeout, tuiScreen } from '../scripts/tui-screen.mjs';
import { toolResultMime } from '../dist/tree/node_modules/@mokrew/contracts/dist/schema.js';
import { pendingMessages, queueCommand } from '../dist/tree/node_modules/@mokrew/contracts/dist/pending.js';
import { pendingQuestions } from '../dist/tree/node_modules/@mokrew/contracts/dist/questions.js';
import { QuestionForms } from '../dist/tree/node_modules/@mokrew/workbench/dist/question-ui.js';
import { readProgress, waitForReply } from '../dist/tree/node_modules/@mokrew/growth.cli/dist/conversation.js';
import { commands } from '../dist/tree/node_modules/@mokrew/growth.cli/dist/commands.js';
import { findCommand, help, usage } from '../dist/tree/node_modules/@mokrew/growth.cli/dist/command-line.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { connectLocal, Host, storagePaths } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';

const run = promisify(execFile);
const windows = process.platform === 'win32';
// The first turn probes installed programs before the fake provider receives
// anything. On Windows this includes starting PowerShell and Node helpers.
const turnTimeout = windows ? 30_000 : 8_000;
const wait = () => AbortSignal.timeout(turnTimeout);
const defaultWorkspace = mkdtempSync(join(tmpdir(), 'mokrew-agent-workspace-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = defaultWorkspace;
test.after(() => rmSync(defaultWorkspace, { recursive: true, force: true }));

async function runtimeLockPort() {
  const reservation = createServer();
  reservation.listen(0, '127.0.0.1');
  await once(reservation, 'listening');
  const lockPort = String(reservation.address().port);
  await new Promise(resolve => reservation.close(resolve));
  return lockPort;
}

// A single scenario can launch over 60 independent CLI processes. Allow for
// cumulative cold starts on hosted runners while bounding each command below.
const cliSequence = { timeout: 4 * 60_000 };

function makeCli(env) {
  const launcher = 'dist/tree/cli.js';
  const options = { env, timeout: windows ? terminalStartupTimeout : 18_000 };
  const command = (...args) => run(process.execPath, [launcher, ...args, '--json'], options).then(({ stdout }) => JSON.parse(stdout));
  const start = (...args) => {
    const child = spawn(process.execPath, [launcher, ...args], { ...options, stdio: 'pipe' });
    const stdout = [];
    const stderr = [];
    child.stdout.on('data', chunk => stdout.push(chunk));
    child.stderr.on('data', chunk => stderr.push(chunk));
    const done = once(child, 'close').then(([code, signal]) => {
      assert.equal(code, 0, Buffer.concat(stderr).toString() || 'CLI closed with ' + (signal ?? code));
      return Buffer.concat(stdout).toString();
    });
    return { child, done };
  };
  const fromStdin = async (text, ...args) => {
    const { child, done } = start(...args, '--json');
    child.stdin.end(text);
    return JSON.parse(await done);
  };
  return { command, start, fromStdin };
}

function startTerminal(env, ...args) {
  const child = spawnTerminal(process.execPath, ['dist/tree/cli.js', ...args], { env, name: 'xterm-256color', cols: 110, rows: 24 });
  const changes = new EventEmitter();
  let output = '';
  let exited = false;
  let ready = false;
  child.onData(chunk => { output += chunk; changes.emit('change') });
  const done = new Promise(resolve => child.onExit(result => { exited = true; changes.emit('change'); resolve(result) }));
  return {
    child, done, output: () => output,
    close() { if (!exited) child.kill() },
    async visible(text) {
      // ConPTY can emit control codes before the first interactive prompt.
      const signal = AbortSignal.timeout(ready ? 10_000 : terminalStartupTimeout);
      while (!output.includes(text)) {
        assert.equal(exited, false, output);
        await once(changes, 'change', { signal });
      }
      ready = true;
    },
  };
}

function runtimeFixture(t) {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-test-'));
  const runtime = new RunningTree(join(folder, 'data'));
  t.after(async () => { await runtime.close(); rmSync(folder, { recursive: true, force: true }); });
  return { runtime, folder };
}

async function fakeProvider(t, handler, title = () => text('')) {
  const server = createServer(async (request, response) => {
    try {
      assert.equal(request.method, 'POST');
      const chunks = [];
      for await (const chunk of request) chunks.push(chunk);
      const body = JSON.parse(Buffer.concat(chunks).toString());
      const summarize = body.messages?.[0]?.content?.startsWith('根据第一条消息生成会话标题。');
      const reply = await (summarize ? title : handler)(body, request);
      if (typeof reply === 'function') { reply(response); return }
      response.setHeader('content-type', 'text/event-stream');
      response.end(reply.map(frame => 'data: ' + JSON.stringify(frame) + '\n\n').join('') + 'data: [DONE]\n\n');
    } catch (error) {
      response.statusCode = 500;
      response.end(JSON.stringify({ error: { message: error.message } }));
    }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => { server.close(); server.closeAllConnections(); });
  return 'http://127.0.0.1:' + server.address().port + '/v1';
}

function text(value) {
  return [{ choices: [{ delta: { content: value } }] }, { choices: [{ delta: {}, finish_reason: 'stop' }] }];
}
const usageFrame = (input, output) => ({ choices: [], usage: { prompt_tokens: input, completion_tokens: output } });
const permissionBlock = mode => `\n\n[CURRENT PERMISSION MODE]\n${mode}\n[/CURRENT PERMISSION MODE]`;
const userText = content => content.replace(/\n\n\[CURRENT PERMISSION MODE\]\n(?:read-only|approval|full)\n\[\/CURRENT PERMISSION MODE\]$/u, '');
const workspaceBlock = ({ id, name, path }) => [
  '[WORKSPACE]', 'id: ' + id, 'name: ' + name, 'virtual: ' + !path,
  'path: ' + (path ?? 'null'), 'defaultCwd: ' + (path ?? 'null'), '[/WORKSPACE]',
].join('\n');
function called(name, input, id = 'fixture-call') {
  return [
    { choices: [{ delta: { tool_calls: [{ index: 0, id, type: 'function', function: { name, arguments: JSON.stringify(input) } }] } }] },
    { choices: [{ delta: {}, finish_reason: 'tool_calls' }] },
  ];
}
async function choose(runtime, url) {
  await runtime.dispatch('provider.set', { id: 'local', protocol: 'openai-chat', url, key: 'fake-key', modelId: 'fixture' });
  await runtime.dispatch('model.use', { modelId: 'fixture' });
}

async function untilGoalState(runtime, id, ready) {
  const signal = wait();
  for (;;) {
    const session = await runtime.dispatch('session.show', { id });
    if (ready(session)) return session;
    await delay(25, undefined, { signal });
  }
}

test('ask_user keeps custom answers and per-item skips local across new questions and batch switches', () => {
  const options = [{ label: 'One' }, { label: 'Two' }];
  const tools = [{ question: { id: 'a', questions: [{ type: 'single', options }, { type: 'multiple', options }] } }];
  const session = { id: 'example', turns: [{ id: 'turn', status: 'running', steps: [{ kind: 'assistant', tools }] }] };
  const forms = new QuestionForms();
  forms.sync(session);
  const first = forms.current;
  first.choose();
  first.setText('Custom answer');
  first.index++;
  first.choose('One');
  first.choose();
  assert.equal(first.complete, false);
  first.setText('Other');
  first.skipItem();
  tools.push({ question: { id: 'b', questions: [{ type: 'text', options: [] }] } });
  forms.sync(session);
  assert.equal(forms.current, first);
  forms.move(1);
  forms.current.setText('Second batch');
  forms.move(-1);
  assert.deepEqual(forms.current.args().answers, [{ selected: [], text: 'Custom answer' }, null]);
  first.skipItem();
  assert.deepEqual(first.args().answers[1], { selected: ['One'], text: 'Other' });
  first.choose();
  assert.deepEqual(first.args().answers[1], { selected: ['One'], text: '' });
  tools[0].question.answers = [null, null];
  forms.sync(session);
  assert.equal(forms.current.answer.text, 'Second batch');
});

test('ask_user advances without waiting, retains local answers across batches and submits once during generation', async t => {
  const { runtime } = runtimeFixture(t);
  const { id } = await runtime.dispatch('session.new', { name: 'Questions', permissionMode: 'full' });
  const requests = [];
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const options = [{ label: 'One', recommended: true }, { label: 'Two' }];
  const questions = [{ question: 'Pick one', type: 'single', options }, { question: 'Pick several', type: 'multiple', options },
    { question: 'Comments?', type: 'text' }];
  await choose(runtime, await fakeProvider(t, async body => {
    requests.push(body);
    if (requests.length === 1) return called('ask_user', { questions }, 'first');
    if (requests.length === 2) return called('ask_user', { questions: [questions[2]] }, 'second');
    if (requests.length === 3) { await release.promise; return text('Kept working') }
    return text('Updated');
  }));
  const { requestId } = await runtime.dispatch('message.send', { session: id, text: 'Work independently' });
  const live = await untilGoalState(runtime, id, () => requests.length === 3);
  assert.equal(live.turns[0].status, 'running');
  assert.ok(requests[0].tools.some(tool => tool.function.name === 'ask_user'));
  assert.equal(JSON.parse(requests[1].messages.at(-1).content).ok, true);
  const forms = new QuestionForms();
  forms.sync(live);
  assert.equal(forms.items.length, 2);
  const first = forms.current;
  assert.equal(first.complete, false);
  assert.deepEqual(first.answer.selected, []);
  first.choose('Two');
  first.index++;
  first.choose('One');
  first.choose('Two');
  assert.throws(() => first.args(), /回答或跳过/u);
  const send = args => runtime.dispatch('question.answer', args);
  const base = first.args(true);
  await assert.rejects(send({ ...base, answers: [null] }), /回答或跳过/u);
  await assert.rejects(send({ ...base, answers: [{ selected: ['Invalid'] }, null, null] }), /无效/u);
  await assert.rejects(send({ ...base, answers: [null, { selected: ['Two', 'Two'] }, null] }), /无效/u);
  await assert.rejects(send({ ...base, turnId: 'stale' }), /失效/u);
  forms.move(1);
  const skipped = forms.current.args(true);
  assert.equal((await send(skipped)).skipped, true);
  await assert.rejects(send(skipped), /失效/u);
  const partial = await runtime.dispatch('session.show', { id });
  assert.deepEqual(partial.turns[0].supplements, []);
  forms.sync(partial);
  assert.equal(forms.current, first);
  assert.equal(first.index, 1);
  assert.deepEqual(first.answer.selected, ['One', 'Two']);
  first.index++;
  first.skipItem();
  const args = first.args();
  const results = await Promise.allSettled([send(args), send(args)]);
  assert.equal(results.filter(r => r.status === 'fulfilled').length, 1);
  assert.equal(results.find(r => r.status === 'fulfilled').value.receipt.state, 'supplement');
  release.resolve();
  const { turn } = await runtime.dispatch('message.wait', { requestId }, wait());
  assert.equal(turn.status, 'complete');
  assert.equal(turn.steps.filter(step => step.kind === 'supplement').length, 1);
  assert.equal(requests.length, 4);
  const last = requests.at(-1).messages.at(-1);
  assert.equal(last.role, 'user');
  const payload = JSON.parse(last.content.match(/\[USER ANSWERS\]\n(.+)\n\[\/USER ANSWERS\]/u)[1]);
  assert.deepEqual(payload, { requestId: args.requestId, answers: questions.map(({ question }, i) => ({ question, answer: args.answers[i] })) });
  const complete = await runtime.dispatch('session.show', { id });
  assert.equal(complete.turns.length, 1);
  assert.deepEqual(pendingQuestions(complete), []);
});

test('ask_user survives restart, skips silently and accepts a late answer in a separate turn', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const { id } = await runtime.dispatch('session.new', { name: 'Late answer', permissionMode: 'read-only' });
  let calls = 0;
  await choose(runtime, await fakeProvider(t, () => {
    calls++;
    if (calls === 1) return called('ask_user', { questions: [{ type: 'single', question: 'Invalid', options: [] }] }, 'invalid');
    if (calls === 2 || calls === 3) return called('ask_user', { questions: [{ type: 'text', question: 'Name ' + calls }] }, 'ask-' + calls);
    return text('Finished');
  }));
  const { requestId } = await runtime.dispatch('message.send', { session: id, text: 'Start' });
  const { turn } = await runtime.dispatch('message.wait', { requestId }, wait());
  assert.equal(turn.status, 'complete');
  assert.equal(calls, 4);
  const [one, two] = pendingQuestions(await runtime.dispatch('session.show', { id }));
  assert.equal(one.questions[0].question, 'Name 2');
  await runtime.dispatch('question.answer', { ...two, answers: [null] });
  await runtime.close();
  const reopened = new RunningTree(join(folder, 'data'));
  try {
    const session = await reopened.dispatch('session.show', { id });
    assert.deepEqual(pendingQuestions(session), [one]);
    assert.equal(session.turns.length, 1);
    assert.equal(session.queue.length, 0);
    const { receipt } = await reopened.dispatch('question.answer', { ...one, answers: [{ text: 'New name' }] });
    assert.equal(receipt.state, 'queued');
    const next = await reopened.dispatch('message.wait', { requestId: receipt.requestId }, wait());
    assert.equal(next.turn.status, 'complete');
    assert.equal(next.turn.input.questionId, one.requestId);
    assert.equal(calls, 5);
    assert.deepEqual(pendingQuestions(await reopened.dispatch('session.show', { id })), []);
  } finally { await reopened.close() }
});

test('ask_user cannot grant permission or bypass a pending approval', async t => {
  const { runtime } = runtimeFixture(t);
  const { id } = await runtime.dispatch('session.new', { name: 'Review', permissionMode: 'approval' });
  let calls = 0;
  await choose(runtime, await fakeProvider(t, () => {
    calls++;
    if (calls === 1) return called('ask_user', { questions: [{ type: 'text', question: 'File name?' }] }, 'question');
    if (calls === 2) return called('file_write', { path: 'permission-required.txt', mode: 'create', content: 'data' }, 'write');
    return text('Done');
  }));
  const { requestId } = await runtime.dispatch('message.send', { session: id, text: 'Prepare a file' });
  const session = await untilGoalState(runtime, id, s => s.turns[0]?.status === 'waiting');
  const [batch] = pendingQuestions(session);
  const tool = session.turns[0].steps.at(-1).tools[0];
  assert.equal(tool.name, 'file_write');
  await assert.rejects(runtime.dispatch('question.answer', { ...batch, answers: [{ text: 'Allow' }] }), /授权请求/u);
  assert.equal(runtime.sessions.status(requestId).turn.status, 'waiting');
  await runtime.dispatch('approval.resolve', { sessionId: id, turnId: batch.turnId, callId: tool.id,
    approvalId: tool.authorization.id, decision: 'deny' });
  const { turn } = await runtime.dispatch('message.wait', { requestId }, wait());
  assert.equal(turn.status, 'complete');
  assert.equal(turn.steps[1].tools[0].result.ok, false);
  assert.equal((await runtime.dispatch('question.answer', { ...batch, answers: [null] })).skipped, true);
  assert.equal(calls, 3);
});

test('a goal verifies each main turn in a hidden read-only session and continues through the normal user role', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { name: 'test1', path: folder });
  const checkStarted = Promise.withResolvers();
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const mainInputs = [];
  let checkCount = 0;
  const url = await fakeProvider(t, async body => {
    const user = body.messages.filter(message => message.role === 'user');
    const tools = body.messages.filter(message => message.role === 'tool');
    if (body.messages[0].content.startsWith('你负责核验主会话')) {
      assert.equal(user.length, 1, 'the checker has a single opening message on each turn');
      assert.ok(user[0].content.includes('Write goal-proof.txt with READY'));
      const catalogue = body.tools.map(tool => tool.function.name);
      assert.ok(catalogue.includes('goal_check_result'));
      assert.ok(!catalogue.includes('file_write') && !catalogue.includes('session_send'));
      if (!tools.length) {
        checkCount++;
        if (checkCount === 1) { checkStarted.resolve(); await release.promise }
        return called('goal_read_parent_turns', {});
      }
      if (tools.length === 1) {
        if (checkCount === 1) {
          assert.match(tools[0].content, /Initial progress/u);
          return called('goal_check_result', { outcome: 'continue', evidence: [], gaps: ['Create goal-proof.txt and verify READY.'] }, 'gap');
        }
        return called('file_read', { path: 'goal-proof.txt' }, 'read-proof');
      }
      assert.match(tools.at(-1).content, /READY/u);
      return called('goal_check_result', { outcome: 'complete', evidence: ['goal-proof.txt contains READY.'], gaps: [] }, 'done');
    }
    if (tools.length) return text('Proof file saved.');
    const input = userText(user.at(-1).content);
    mainInputs.push(input);
    return mainInputs.length === 1 ? text('Initial progress.')
      : called('file_write', { path: 'goal-proof.txt', mode: 'create', content: 'READY' }, 'write-proof');
  });
  await choose(runtime, url);
  const session = await runtime.dispatch('session.new', { name: 'Goal fixture', workspace: workspace.id, permissionMode: 'full' });
  await runtime.dispatch('message.send', { session: session.id, directive: 'goal', text: 'Write goal-proof.txt with READY' });
  await Promise.race([checkStarted.promise, delay(turnTimeout, undefined, { ref: false }).then(() => assert.fail('The checker did not start'))]);
  const verifying = await runtime.dispatch('session.show', { id: session.id });
  assert.equal(verifying.activeTurnId, undefined);
  assert.equal(verifying.goal.checkingTurnId, verifying.turns[0].id);
  assert.equal(verifying.turns[0].goalCheck.status, 'running');
  const tree = await runtime.dispatch('session.tree');
  assert.deepEqual(tree.map(item => [item.id, item.status]), [[session.id, 'running']]);
  assert.deepEqual(runtime.snapshot().sessions.map(item => item.id), [session.id]);
  await assert.rejects(runtime.dispatch('session.show', { id: verifying.goal.checkSessionId }));
  release.resolve();
  const complete = await untilGoalState(runtime, session.id, state => state.goal?.status === 'complete');
  assert.equal(complete.turns.length, 2);
  assert.deepEqual(complete.turns.map(turn => turn.goalCheck.result.outcome), ['continue', 'complete']);
  assert.equal(complete.turns[1].input.source.kind, 'goal');
  assert.match(mainInputs[1], /Write goal-proof\.txt with READY[\s\S]*Create goal-proof\.txt and verify READY/u);
  assert.equal(readFileSync(join(folder, 'goal-proof.txt'), 'utf8'), 'READY');
  assert.equal(runtime.store.read().sessions.find(item => item.goalChecker).turns.length, 2);
});

async function runGoalChecks(t, objective, verdicts) {
  const { runtime } = runtimeFixture(t);
  const inputs = [], checks = [];
  const url = await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (!body.tools.some(tool => tool.function.name === 'goal_check_result')) {
      inputs.push(userText(last.content));
      return text('Progress ' + inputs.length);
    }
    if (last.role !== 'tool') {
      checks.push(userText(last.content));
      return called('goal_read_parent_turns', {});
    }
    const verdict = verdicts[checks.length - 1];
    return verdict ? called('goal_check_result', verdict, 'verdict') : text('Unexpected retry');
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Goal checks' });
  await runtime.dispatch('goal.set', { session: id, text: objective });
  const state = await untilGoalState(runtime, id, session => session.goal && session.goal.status !== 'active');
  return { runtime, id, inputs, checks, state };
}

const missingOriginal = { item: '核对原始记录', reason: '档案已销毁且没有备份', evidence: '销毁凭证与档案编号一致，备份目录为空' };

test('one goal is reserved atomically at acceptance, including while queued and paused', async t => {
  const { runtime } = runtimeFixture(t);
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const inputs = [];
  await choose(runtime, await fakeProvider(t, async body => {
    if (body.tools.some(tool => tool.function.name === 'goal_check_result')) {
      return called('goal_check_result', { outcome: 'complete', evidence: ['Verified'] });
    }
    inputs.push(userText(body.messages.at(-1).content));
    if (inputs.length === 1) await release.promise;
    return text('OK');
  }));
  const { id } = await runtime.dispatch('session.new', { name: 'Atomic goal' });
  await runtime.dispatch('message.send', { session: id, text: 'Ordinary task' });
  await untilGoalState(runtime, id, session => Boolean(session.activeTurnId));
  await runtime.dispatch('message.send', { session: id, text: 'Ahead of goal' });
  const results = await Promise.allSettled([
    runtime.dispatch('goal.set', { session: id, text: 'First' }),
    runtime.dispatch('message.send', { session: id, text: 'Second', directive: 'goal' }),
  ]);
  assert.equal(results.filter(result => result.status === 'fulfilled').length, 1);
  assert.match(results.find(result => result.status === 'rejected').reason.message, /已有目标/u);
  const { requestId } = results.find(result => result.status === 'fulfilled').value;
  const goal = await runtime.dispatch('goal.show', { id });
  assert.equal(goal.pendingRequestId, requestId);
  const retry = await runtime.dispatch('goal.set', { session: id, requestId, text: goal.objective });
  assert.equal(retry.state, 'queued');
  await runtime.dispatch('goal.pause', { id });
  await assert.rejects(runtime.dispatch('goal.set', { session: id, text: 'Third' }), /已有目标/u);
  const edited = await runtime.dispatch('goal.edit', { id, goalId: goal.id, revision: 0, text: 'Revised' });
  assert.equal(edited.goal.status, 'paused');
  assert.equal(edited.goal.id, goal.id);
  assert.equal(edited.queue.at(-1).text, 'Revised');
  await runtime.dispatch('message.send', { session: id, text: 'During pause' });
  release.resolve();
  const paused = await untilGoalState(runtime, id, session => session.turns.length === 3 && !session.activeTurnId);
  assert.equal(paused.goal.status, 'paused');
  assert.ok(paused.turns.every(turn => !turn.goalId));
  assert.deepEqual(paused.queue.map(input => input.requestId), [requestId]);
  await runtime.dispatch('goal.resume', { id });
  const done = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.equal(done.goal.pendingRequestId, undefined);
  assert.equal(done.turns.at(-1).goalId, goal.id);
  assert.deepEqual(inputs, ['Ordinary task', 'Ahead of goal', 'During pause', 'Revised']);
  await assert.rejects(runtime.dispatch('goal.set', { session: id, text: 'Fourth' }), /已有目标/u);
  await assert.rejects(runtime.dispatch('message.send', { session: id, mode: 'replace', text: 'Replace' }), /目标消息/u);
  await runtime.dispatch('message.send', { session: id, text: 'Ordinary follow-up' });
  const ordinary = await untilGoalState(runtime, id, session => session.turns.length === 5 && !session.activeTurnId);
  assert.equal(ordinary.turns.at(-1).goalId, undefined);
  await runtime.dispatch('goal.clear', { id, goalId: goal.id });
  await runtime.dispatch('goal.set', { session: id, text: 'Next' });
  const next = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.notEqual(next.goal.id, goal.id);
  assert.equal(next.turns[3].goalCheck.result.outcome, 'complete');
});

test('clearing a queued goal cancels its receipt and leaves unrelated turns intact', async t => {
  const { runtime } = runtimeFixture(t);
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  await choose(runtime, await fakeProvider(t, async () => { await release.promise; return text('Done') }));
  const { id } = await runtime.dispatch('session.new', { name: 'Clear queued goal' });
  await runtime.dispatch('message.send', { session: id, text: 'Running' });
  await untilGoalState(runtime, id, session => Boolean(session.activeTurnId));
  const { requestId } = await runtime.dispatch('goal.set', { session: id, text: 'Never run' });
  await runtime.dispatch('message.send', { session: id, text: 'Queued' });
  const cleared = await runtime.dispatch('goal.clear', { id });
  assert.equal(cleared.goal, undefined);
  assert.deepEqual(cleared.queue.map(input => input.text), ['Queued']);
  assert.equal((await runtime.dispatch('message.receipt', { requestId })).receipt.state, 'cancelled');
  release.resolve();
  const done = await untilGoalState(runtime, id, session => !session.activeTurnId && !session.queue.length);
  assert.deepEqual(done.turns.map(turn => [turn.input.text, turn.status]), [['Running', 'complete'], ['Queued', 'complete']]);
  assert.equal(done.goal, undefined);
});

test('resuming a goal from another window while pause is stopping the turn restarts work once', async t => {
  const { runtime } = runtimeFixture(t);
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  let requests = 0;
  await choose(runtime, await fakeProvider(t, async body => {
    if (body.tools.some(tool => tool.function.name === 'goal_check_result')) {
      return called('goal_check_result', { outcome: 'complete', evidence: ['Done'] });
    }
    if (++requests === 1) await release.promise;
    return text('Done');
  }));
  const { id } = await runtime.dispatch('session.new', { name: 'Pause and resume' });
  await runtime.dispatch('goal.set', { session: id, text: 'Finish work' });
  const { goal } = await untilGoalState(runtime, id, session => session.activeTurnId && requests === 1);
  await Promise.all([
    runtime.dispatch('goal.pause', { id, goalId: goal.id }),
    runtime.dispatch('goal.resume', { id, goalId: goal.id }),
  ]);
  release.resolve();
  const done = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.equal(done.goal.id, goal.id);
  assert.equal(requests, 2);
  assert.deepEqual(done.turns.map(turn => turn.status), ['stopped', 'complete']);
});

test('goal recovery retains a paused reservation and starts it only after resume', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const opened = [];
  await choose(runtime, await fakeProvider(t, body => {
    if (body.tools.some(tool => tool.function.name === 'goal_check_result')) {
      return called('goal_check_result', { outcome: 'complete', evidence: ['Verified'] });
    }
    opened.push(userText(body.messages.at(-1).content));
    return text('Done');
  }));
  const paused = await runtime.dispatch('session.new', { name: 'Reserved goal' });
  const pendingRequestId = randomUUID();
  runtime.store.write(next => {
    const session = next.sessions.find(item => item.id === paused.id);
    session.queue.push({ requestId: pendingRequestId, text: 'Paused', prompt: 'Paused', at: new Date().toISOString(),
      directive: 'goal', references: [], source: { kind: 'user' } });
    next.receipts.push({ sessionId: paused.id, requestId: pendingRequestId, goalId: 'paused', state: 'queued' });
    session.goal = {
      id: 'paused', status: 'paused', objective: 'Paused', revision: 2, pendingRequestId,
    };
  });
  await runtime.close();
  const reopened = new RunningTree(join(folder, 'data'));
  try {
    assert.equal((await reopened.dispatch('message.receipt', { requestId: pendingRequestId })).receipt.state, 'queued');
    assert.deepEqual(opened, []);
    const waiting = await reopened.dispatch('goal.show', { id: paused.id });
    assert.equal(waiting.status, 'paused');
    assert.equal(waiting.revision, 2);
    await assert.rejects(reopened.dispatch('goal.set', { session: paused.id, text: 'Unexpected' }), /已有目标/u);
    await reopened.dispatch('goal.resume', { id: paused.id });
    await untilGoalState(reopened, paused.id, session => session.goal?.status === 'complete');
    assert.deepEqual(opened, ['Paused']);
  } finally { await reopened.close() }
});

test('editing a running goal supplies the latest objective on the next model call without rewriting history', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { name: 'test1', path: folder });
  writeFileSync(join(folder, 'fixture.txt'), 'Data');
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const inputs = [];
  const checks = [];
  await choose(runtime, await fakeProvider(t, async body => {
    const user = body.messages.findLast(message => message.role === 'user');
    if (body.tools.some(tool => tool.function.name === 'goal_check_result')) {
      checks.push(user.content);
      return called('goal_check_result', { outcome: 'complete', evidence: ['Verified'] });
    }
    inputs.push(userText(user.content));
    if (inputs.length === 1) {
      await release.promise;
      return called('file_read', { path: 'fixture.txt' });
    }
    return text('Done');
  }));
  const { id } = await runtime.dispatch('session.new', { name: 'Running goal', workspace: workspace.id });
  await runtime.dispatch('goal.set', { session: id, text: '保留甲和乙' });
  const { goal } = await untilGoalState(runtime, id, session => session.activeTurnId && inputs.length === 1);
  await runtime.dispatch('goal.edit', { id, goalId: goal.id, revision: 0, text: '保留甲' });
  release.resolve();
  const done = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.equal(done.turns.length, 1);
  assert.equal(done.turns[0].input.text, '保留甲和乙');
  assert.equal(done.turns[0].goalRevisionAtStart, 0);
  assert.equal(done.turns[0].goalCheck.goalRevision, 1);
  assert.equal(inputs[0], '保留甲和乙');
  assert.match(inputs[1], /目标已更新[\s\S]*保留甲$/u);
  assert.match(checks[0], /保留甲/u);
  assert.doesNotMatch(checks[0], /和乙/u);
});

test('editing a goal during verification invalidates the stale verdict and protects against concurrent edits', async t => {
  const { runtime } = runtimeFixture(t);
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const checks = [];
  await choose(runtime, await fakeProvider(t, async body => {
    if (!body.tools.some(tool => tool.function.name === 'goal_check_result')) return text('OK');
    checks.push(body.messages.at(-1).content);
    if (checks.length === 1) {
      await release.promise;
      return called('goal_check_result', { outcome: 'continue', gaps: ['Stale work'] });
    }
    return called('goal_check_result', { outcome: 'complete', evidence: ['Updated evidence'] });
  }));
  const { id } = await runtime.dispatch('session.new', { name: 'Edit goal' });
  await runtime.dispatch('goal.set', { session: id, text: 'Old requirement' });
  const { goal } = await untilGoalState(runtime, id, session => session.goal?.checkingTurnId && checks.length === 1);
  const edit = { id, goalId: goal.id, revision: 0, text: 'Updated requirement' };
  await runtime.dispatch('goal.edit', edit);
  release.resolve();
  await assert.rejects(runtime.dispatch('goal.edit', { ...edit, text: 'Conflicting edit' }), /目标已变化/u);
  const done = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.equal(done.goal.id, goal.id);
  assert.equal(done.goal.revision, 1);
  assert.equal(done.goal.objective, edit.text);
  assert.equal(done.turns.length, 1);
  assert.equal(done.turns[0].input.text, 'Old requirement');
  assert.equal(done.turns[0].goalCheck.goalRevision, 1);
  assert.deepEqual(done.turns[0].goalCheck.result.evidence, ['Updated evidence']);
  assert.equal(checks.length, 2);
  assert.match(checks[1], /Updated requirement/u);
  assert.doesNotMatch(checks[1], /Old requirement/u);
});

test('editing a finished goal resets skipped work and isolates evidence from earlier revisions', async t => {
  const { runtime, id, state, checks, inputs } = await runGoalChecks(t, '整理报告并核对原始记录', [
    { outcome: 'partial', evidence: ['报告已保存'], skipped: [missingOriginal] },
    { outcome: 'blocked', skipped: [missingOriginal] },
    { outcome: 'complete', evidence: ['备份已恢复'] },
  ]);
  assert.equal(state.goal.status, 'partial');
  await assert.rejects(runtime.dispatch('message.send', { session: id, directive: 'goal', text: '新目标' }), /已有目标/u);
  await runtime.dispatch('goal.edit', { id, goalId: state.goal.id, revision: 0, text: '只核对原始记录' });
  const blocked = await untilGoalState(runtime, id, session => session.goal?.status === 'blocked');
  assert.equal(blocked.goal.id, state.goal.id);
  assert.equal(blocked.turns[0].goalCheck.result.outcome, 'partial');
  assert.deepEqual(blocked.turns[1].goalCheck.result.evidence, []);
  assert.doesNotMatch(checks[1], /已跳过/u);
  assert.match(inputs[1], /只核对原始记录/u);
  await runtime.dispatch('message.send', { session: id, text: '已找到备份' });
  const done = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.equal(done.goal.skipped, undefined);
  assert.equal(done.turns[2].goalId, state.goal.id);
  assert.match(inputs[2], /只核对原始记录/u);
});

test('a preference question cannot block a goal or demand user confirmation', async t => {
  const { state, inputs } = await runGoalChecks(t, '整理报告', [
    { outcome: 'blocked', gaps: ['是否需要用户确认配色？'] },
    { outcome: 'complete', evidence: ['报告已保存'] },
  ]);
  assert.deepEqual(state.turns.map(turn => turn.goalCheck.result.outcome), ['continue', 'complete']);
  assert.equal(state.goal.status, 'complete');
  assert.doesNotMatch(inputs[1], /确认配色/u);
  assert.match(inputs[1], /可逆/u);
  assert.equal(state.goal.skipped, undefined);
});

test('a goal continues all feasible work and carries skipped items through to partial completion', async t => {
  const { state, inputs, checks } = await runGoalChecks(t, '核对原始记录，汇总现有数据并生成报告', [
    { outcome: 'blocked', skipped: [missingOriginal], gaps: ['汇总现有数据'] },
    { outcome: 'continue', evidence: ['已完成汇总'], gaps: ['核对原始记录。', '生成报告'] },
    { outcome: 'complete', evidence: ['汇总表和报告已保存'] },
  ]);
  assert.deepEqual(state.turns.map(turn => turn.goalCheck.result.outcome), ['continue', 'continue', 'partial']);
  assert.deepEqual(state.turns[1].goalCheck.result.gaps, ['生成报告']);
  assert.equal(inputs.length, 3);
  assert.match(inputs[1], /尚需补齐\n- 汇总现有数据/u);
  assert.match(inputs[2], /尚需补齐\n- 生成报告/u);
  for (const message of [...inputs.slice(1), ...checks.slice(1)]) {
    assert.match(message, /已跳过的事项[^\n]*\n- 核对原始记录 · 档案已销毁且没有备份/u);
  }
  assert.equal(state.goal.status, 'partial');
  assert.equal(state.goal.reason, undefined);
  assert.deepEqual(state.goal.skipped, [missingOriginal]);
  assert.deepEqual(state.turns.at(-1).goalCheck.result.skipped, [missingOriginal]);
  assert.equal(state.queue.length, 0);
});

test('a goal retains earlier deliveries if the last remaining item proves impossible', async t => {
  const { state, inputs } = await runGoalChecks(t, '整理报告并核对原始记录', [
    { outcome: 'continue', evidence: ['报告已保存'], gaps: ['核对原始记录'] },
    { outcome: 'blocked', skipped: [missingOriginal] },
  ]);
  assert.equal(inputs.length, 2);
  assert.equal(state.goal.status, 'partial');
  assert.deepEqual(state.turns.at(-1).goalCheck.result, {
    outcome: 'partial', evidence: ['报告已保存'], gaps: [], skipped: [missingOriginal],
  });
});

test('a goal can finish partially in one turn, but only after inspecting the work and substantiating skips', async t => {
  const { runtime } = runtimeFixture(t);
  const verdict = { outcome: 'partial', evidence: ['报告已保存'], skipped: [missingOriginal] };
  let attempts = 0;
  const url = await fakeProvider(t, body => {
    if (!body.tools.some(tool => tool.function.name === 'goal_check_result')) return text('报告已保存，原件已销毁。');
    switch (++attempts) {
      case 1: return called('goal_check_result', verdict, 'premature');
      case 2: return called('goal_read_parent_turns', {});
      case 3: return called('goal_check_result', { ...verdict, skipped: [{ ...missingOriginal, evidence: '' }] }, 'unverified');
      case 4: return called('goal_check_result', verdict, 'verified');
      default: return text('Unexpected retry');
    }
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Partial delivery' });
  await runtime.dispatch('goal.set', { session: id, text: '整理报告并核对原始记录' });
  const state = await untilGoalState(runtime, id, session => session.goal?.status === 'partial');
  assert.equal(state.turns.length, 1);
  const check = state.turns[0].goalCheck;
  assert.deepEqual(check.steps.flatMap(step => step.tools.map(call => call.result.ok)), [false, true, false, true]);
  assert.deepEqual(check.result, { ...verdict, gaps: [] });
  assert.equal(state.queue.length, 0);
});

test('an entirely unreachable goal stops until an explicit retry and keeps the prior check', async t => {
  const { state, runtime, id, inputs } = await runGoalChecks(t, '核对原始记录', [
    { outcome: 'blocked', skipped: [missingOriginal] },
    { outcome: 'complete', evidence: ['用后来补交的原件核对完成'] },
  ]);
  assert.equal(inputs.length, 1);
  assert.equal(state.goal.status, 'blocked');
  assert.match(state.goal.reason, /档案已销毁/u);
  assert.equal(state.queue.length, 0);
  await runtime.dispatch('goal.clear', { id, goalId: 'stale' });
  assert.equal((await runtime.dispatch('goal.show', { id })).id, state.goal.id);
  await runtime.dispatch('goal.resume', { id, goalId: state.goal.id });
  const done = await untilGoalState(runtime, id, session => session.goal?.status === 'complete');
  assert.deepEqual(done.turns.map(turn => turn.goalCheck.result.outcome), ['blocked', 'complete']);
  assert.deepEqual(done.turns[0].goalCheck.result.skipped, [missingOriginal]);
  assert.doesNotMatch(inputs[1], /已跳过的事项/u);
  assert.equal(done.goal.skipped, undefined);
  assert.equal(done.goal.reason, undefined);
});

test('resuming a goal after a model failure retries the original turn', async t => {
  const { runtime } = runtimeFixture(t);
  let attempts = 0;
  const url = await fakeProvider(t, body => {
    if (body.tools.some(item => item.function.name === 'goal_check_result')) {
      return called('goal_check_result', { outcome: 'complete', evidence: ['Verified.'] });
    }
    if (++attempts === 1) return response => {
      response.writeHead(400, { 'content-type': 'application/json' });
      response.end(JSON.stringify({ error: { message: 'Fixture model failure' } }));
    };
    return text('Ready.');
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Resume original turn' });
  await runtime.dispatch('goal.set', { session: id, text: 'Verify the result' });
  const paused = await untilGoalState(runtime, id, state => state.goal?.status === 'paused');
  await runtime.dispatch('goal.resume', { id, goalId: paused.goal.id });
  const done = await untilGoalState(runtime, id, state => state.goal?.status === 'complete');
  assert.deepEqual(done.turns.map(turn => turn.id), [paused.turns[0].id]);
  assert.equal(attempts, 2);
});

test('a failed checker can be retried on the same parent turn without a blocked verdict', async t => {
  const { runtime } = runtimeFixture(t);
  let checks = 0;
  const url = await fakeProvider(t, body => {
    if (!body.tools.some(item => item.function.name === 'goal_check_result')) return text('Ready.');
    if (++checks === 1) return text('No verdict');
    return called('goal_check_result', { outcome: 'complete', evidence: ['Verified.'] });
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Retry checker' });
  await runtime.dispatch('goal.set', { session: id, text: 'Verify the result' });
  const failed = await untilGoalState(runtime, id, state => state.goal?.status === 'paused');
  assert.equal(failed.turns[0].goalCheck.status, 'failed');
  assert.equal(failed.turns[0].goalCheck.result, undefined);
  await runtime.dispatch('goal.resume', { id });
  const done = await untilGoalState(runtime, id, state => state.goal?.status === 'complete');
  assert.equal(done.turns.length, 1);
  assert.equal(checks, 2);
});

test('a user message preempts an active goal check and stopping pauses checks before resume', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { name: 'test1', path: folder });
  const reached = [Promise.withResolvers(), Promise.withResolvers()];
  const release = [Promise.withResolvers(), Promise.withResolvers()];
  t.after(() => release.forEach(item => item.resolve()));
  let checkCount = 0;
  const url = await fakeProvider(t, async body => {
    if (!body.messages[0].content.startsWith('你负责核验主会话')) return text('Current result');
    const index = checkCount++;
    if (index < 2) {
      reached[index].resolve();
      await release[index].promise;
      return called('goal_check_result', { outcome: 'continue', evidence: [], gaps: ['Stale gap.'] });
    }
    return called('goal_check_result', { outcome: 'complete', evidence: ['The revised result is ready.'], gaps: [] });
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Goal priority fixture', workspace: workspace.id });
  await runtime.dispatch('goal.set', { session: id, text: 'Verify the current result' });
  await untilGoalState(runtime, id, session => Boolean(session.goal?.checkingTurnId));
  await reached[0].promise;
  await runtime.dispatch('message.send', { session: id, text: 'Use my revised result first.' });
  release[0].resolve();
  await untilGoalState(runtime, id, session => session.turns[1]?.goalCheck?.status === 'running');
  await reached[1].promise;
  await runtime.dispatch('session.stop', { id });
  release[1].resolve();
  const paused = await untilGoalState(runtime, id, state => state.goal?.status === 'paused' && !state.goal.checkingTurnId);
  assert.deepEqual(paused.turns.map(turn => [turn.input.source.kind, turn.goalCheck.status]), [['user', 'stopped'], ['user', 'stopped']]);
  assert.equal(paused.turns[1].input.text, 'Use my revised result first.');
  await runtime.dispatch('goal.resume', { id });
  const done = await untilGoalState(runtime, id, state => state.goal?.status === 'complete');
  assert.equal(done.turns.length, 2);
  assert.equal(done.turns[1].goalCheck.result.outcome, 'complete');
  await runtime.dispatch('goal.clear', { id });
  assert.equal(await runtime.dispatch('goal.show', { id }), null);
});

test('retrying a failed Goal turn resumes verification of the saved workbook and preserves the editor draft', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const project = join(folder, 'test1');
  mkdirSync(project);
  const workspace = await runtime.dispatch('workspace.add', { name: 'test1', path: project });
  const path = join(workspace.path, 'Goal proof.xlsx');
  const invoke = async (name, input) => {
    const result = await runtime.dispatch('tool.invoke', { name, input, workspace: workspace.id });
    assert.equal(result.ok, true, result.text);
    return result.value;
  };
  await invoke('document_create', { path });
  const opened = await runtime.dispatch('document.open', { path, workspace: workspace.id, editor: true });
  const editor = await runtime.dispatch('document.mode', { id: opened.id, edit: true });
  const document = await runtime.dispatch('document.preview', { id: editor.id, view: 'xlsx-agent-ast', selector: { scope: 'overview' } });
  const sheetId = document.content.xlsx.items[0].id;
  const command = (revision, formula) => runtime.dispatch('document.command', {
    id: editor.id, revision, command: { kind: 'sheet.setCell', sheet: sheetId, cell: 'A1', value: 139, formula: { kind: 'normal', text: formula } },
  });
  await command(editor.revision, '100+39');
  const saved = await runtime.dispatch('document.save', { id: editor.id });
  const savedBytes = readFileSync(path);
  await command(saved.revision, '999');
  let main = 0;
  let checks = 0;
  const url = await fakeProvider(t, body => {
    if (!body.messages[0].content.startsWith('你负责核验主会话')) {
      if (++main === 1) return response => {
        response.writeHead(400, { 'content-type': 'application/json' });
        response.end(JSON.stringify({ error: { message: 'Fixture request failed once' } }));
      };
      return [...text('Workbook saved.'), usageFrame(25, 5)];
    }
    const available = body.tools.map(item => item.function.name);
    assert.ok(available.includes('document_read'));
    assert.ok(!available.some(name => ['document_open', 'document_save', 'document_edit'].includes(name)));
    if (body.messages.at(-1).role !== 'tool') {
      checks += 1;
      return [...called('document_read', { path: 'Goal proof.xlsx', xlsx: { scope: 'cell', sheetId, cell: 'A1' } }, 'verify-saved'),
        usageFrame(15, 5)];
    }
    const result = JSON.parse(body.messages.at(-1).content);
    assert.equal(result.ok, true, result.text);
    assert.match(result.text, /"text":"100\+39"/u);
    assert.doesNotMatch(result.text, /"text":"999"/u);
    return [...called('goal_check_result', { outcome: 'complete', evidence: ['A1 contains the saved formula.'],
      notes: ['The editor has a separate unsaved draft.'] }, 'finish-goal'), usageFrame(24, 6)];
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Verify saved workbook', workspace: workspace.id });
  const input = await runtime.dispatch('message.send', { session: id, directive: 'goal', text: 'Verify the saved workbook formula.' });
  const failed = await runtime.dispatch('message.wait', { requestId: input.requestId });
  assert.equal(failed.turn.status, 'failed');
  const paused = await runtime.dispatch('session.show', { id });
  assert.equal(paused.goal.status, 'paused');
  assert.equal(paused.goal.blockedTurnId, failed.turn.id);
  const retry = await runtime.dispatch('message.retry', { session: id, turnId: failed.turn.id, requestId: randomUUID() });
  assert.equal((await runtime.dispatch('message.wait', { requestId: retry.requestId })).turn.id, failed.turn.id);
  const complete = await untilGoalState(runtime, id, item => item.goal?.status === 'complete');
  assert.equal(complete.turns.length, 1);
  assert.equal(complete.goal.blockedTurnId, undefined);
  assert.equal(checks, 1);
  const turn = complete.turns[0];
  assert.deepEqual(turn.usage, { input: 25, output: 5, total: 30 });
  assert.deepEqual(turn.usageAttempts.map(item => item.usage?.total), [undefined, 30]);
  assert.deepEqual(turn.goalCheck.usage, { input: 39, output: 11, total: 50 });
  assert.deepEqual(turn.goalCheck.usageAttempts.map(item => item.kind), ['goal-check', 'goal-check']);
  assert.deepEqual(turn.goalCheck.result.notes, ['The editor has a separate unsaved draft.']);
  assert.deepEqual(turn.goalCheck.result.gaps, []);
  assert.deepEqual(readFileSync(path), savedBytes);
  assert.equal(runtime.store.read().documents.length, 1);
  assert.equal((await runtime.dispatch('document.status', { id: editor.id })).dirty, true);
});

test('external file, skill and prompt changes reach clients without a store write', async t => {
  const { runtime, folder } = runtimeFixture(t);
  await runtime.prepare();
  const project = join(folder, 'test1');
  const nested = join(project, 'docs');
  mkdirSync(nested, { recursive: true });
  const path = join(nested, '稿件.md');
  writeFileSync(path, 'first');
  const skill = join(runtime.store.paths.skills, 'outside-skill');
  const prompt = join(runtime.store.paths.templates, 'Writing', 'Outside prompt');
  mkdirSync(skill);
  mkdirSync(prompt, { recursive: true });
  writeFileSync(join(prompt, 'prompt.yaml'), 'id: outside-prompt\nname: Outside prompt\n');
  const client = randomUUID();
  const paths = [{ kind: 'directory', path: nested }, { kind: 'tree', path: project }, { kind: 'file', path },
    { kind: 'directory', path: runtime.directory }];
  const watch = paths.slice(0, -1).map(entry => entry.kind + ':' + entry.path);
  const lease = await runtime.dispatch('runtime.observeFiles', { client, paths }, undefined, 'web');
  assert.deepEqual(Object.keys(lease.paths).sort(), watch.sort());
  assert.deepEqual((await runtime.dispatch('runtime.snapshot', { fileObserver: randomUUID() })).fileRevisions.paths, {});
  const before = runtime.snapshot();
  const cursors = [];
  const stop = runtime.subscribe('web', cursor => cursors.push(cursor));
  t.after(stop);
  const replacement = join(nested, 'replacement.tmp');
  writeFileSync(replacement, 'second');
  renameSync(replacement, path);
  writeFileSync(join(skill, 'SKILL.md'), '---\nname: Outside skill\ndescription: Added by another program.\n---\nInstructions.');
  writeFileSync(join(prompt, 'PROMPT.en.md'), 'Updated externally.');
  const deadline = wait();
  for (;;) {
    const snapshot = await runtime.dispatch('runtime.snapshot', { fileObserver: client }, deadline, 'web');
    const change = snapshot.fileRevisions;
    if (change.skills > before.fileRevisions.skills && change.templates > before.fileRevisions.templates
      && watch.every(key => change.paths[key] > lease.paths[key])) {
      assert.equal(snapshot.revision, before.revision);
      assert.ok(cursors.some(cursor => cursor.sequence > before.cursor.sequence));
      assert.equal(snapshot.templates.find(item => item.id === 'outside-prompt').variants[0].language, 'en');
      break;
    }
    await delay(25, undefined, { signal: deadline });
  }
  assert.ok((await runtime.dispatch('skill.list', { scope: 'global' })).some(item => item.name === 'Outside skill'));
  await runtime.dispatch('runtime.observeFiles', { client, paths: [] }, undefined, 'web');
  assert.deepEqual((await runtime.dispatch('runtime.snapshot', { fileObserver: client })).fileRevisions.paths, {});
});

test('live generation failures stay out of history and a retry reuses the committed tool checkpoint', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { name: 'test1', path: folder });
  const failure = 'The endpoint rejected this diagnostic fixture';
  const requests = [];
  const url = await fakeProvider(t, body => {
    requests.push(body);
    if (requests.length === 1) return called('file_write', { path: 'diagnostic-effect.txt', mode: 'create', content: 'one write' });
    if (requests.length === 2) return response => {
      response.writeHead(400, { 'content-type': 'application/json' });
      response.end(JSON.stringify({ error: { message: failure + ' Bearer fake-key' } }));
    };
    return text('Resumed from the saved tool result.');
  });
  await choose(runtime, url);
  const session = await runtime.dispatch('session.new', { name: 'Checkpoint', workspace: workspace.id, permissionMode: 'full' });
  const sent = await runtime.dispatch('message.send', { session: session.id, text: 'Write the fixture and report back.', submissionId: 'original-draft' });
  const failed = await runtime.dispatch('message.wait', { requestId: sent.requestId });
  assert.equal(failed.receipt.state, 'failed');
  assert.equal(failed.diagnostic.code, 'model-configuration');
  assert.equal(failed.turn.failureCode, 'model-configuration');
  assert.match(failed.diagnostic.message, new RegExp(failure));
  assert.doesNotMatch(failed.diagnostic.message, /fake-key/u);
  assert.equal(failed.turn.steps[0].tools[0].result.ok, true);
  assert.equal(readFileSync(join(folder, 'diagnostic-effect.txt'), 'utf8'), 'one write');
  assert.doesNotMatch(JSON.stringify(failed.turn), new RegExp(failure));
  assert.doesNotMatch(JSON.stringify(runtime.store.read()), new RegExp(failure));
  const snapshot = runtime.snapshot();
  assert.equal(snapshot.diagnostics.notices.at(-1).scope.sessionId, session.id);
  assert.doesNotMatch(JSON.stringify(snapshot.sessions), new RegExp(failure));
  const peer = await runtime.dispatch('session.new', { name: 'Observer', workspace: workspace.id });
  for (const name of ['session_read_turns', 'session_wait']) {
    const report = await runtime.dispatch('tool.invoke', { name, session: peer.id, input: { session: session.id, turnId: failed.turn.id } });
    assert.equal(report.ok, true);
    assert.doesNotMatch(JSON.stringify(report), new RegExp(failure));
  }
  const args = { session: session.id, turnId: failed.turn.id, requestId: 'retry-checkpoint' };
  const resumed = await runtime.dispatch('message.retry', args);
  const repeated = await runtime.dispatch('message.retry', args);
  assert.equal(repeated.turnId, resumed.turnId);
  const complete = await runtime.dispatch('message.wait', { requestId: resumed.requestId });
  assert.equal(complete.receipt.state, 'complete');
  assert.equal(complete.turn.id, failed.turn.id);
  assert.equal(complete.turn.failureCode, undefined);
  assert.equal(complete.turn.steps.at(-1).text, 'Resumed from the saved tool result.');
  assert.equal(requests.length, 3);
  assert.deepEqual(requests[2].messages, requests[1].messages);
  assert.doesNotMatch(JSON.stringify(requests[2]), new RegExp(failure));
  const saved = await runtime.dispatch('session.show', { id: session.id });
  assert.equal(saved.turns.length, 1);
  assert.equal(saved.turns[0].steps.flatMap(step => step.tools ?? []).length, 1);
  assert.equal((await runtime.dispatch('message.receipt', { requestId: sent.requestId })).receipt.state, 'failed');
  assert.deepEqual(runtime.snapshot().diagnostics.notices, []);

  const target = { kind: 'message', session: session.id };
  const body = 'The draft edited after a lost confirmation.';
  const edited = await runtime.dispatch('draft.edit', { ...target, body });
  runtime.store.write(next => { next.drafts.find(item => item.target === session.id).pendingRequestId = sent.requestId });
  const reconciled = await runtime.dispatch('draft.submit', {
    ...target, version: edited.version, requestId: sent.requestId, model: { providerId: 'removed', modelId: 'removed' },
  });
  assert.equal(reconciled.submissionId, 'original-draft');
  const kept = await runtime.dispatch('draft.show', target);
  assert.equal(kept.body, body);
  assert.equal(kept.pendingRequestId, undefined);
  assert.equal((await runtime.dispatch('session.show', { id: session.id })).turns.length, 1);
});

test('a transient provider failure retries once before output and a partial reply requires explicit recovery', async t => {
  const { runtime } = runtimeFixture(t);
  const attempts = new Map();
  const url = await fakeProvider(t, body => {
    const input = userText(body.messages.at(-1).content);
    const count = (attempts.get(input) ?? 0) + 1;
    attempts.set(input, count);
    if (input === 'partial stream') return response => {
      response.writeHead(200, { 'content-type': 'text/event-stream' });
      response.end('data: ' + JSON.stringify({ choices: [{ delta: { content: 'Unfinished fragment' } }] }) + '\n\n');
    };
    if (count === 1 || input === 'repeated outage') return response => {
      response.writeHead(503, { 'content-type': 'application/json', 'retry-after': '0' });
      response.end(JSON.stringify({ error: { message: 'Service warming up' } }));
    };
    return text('Ready after retry.');
  });
  await choose(runtime, url);
  const session = await runtime.dispatch('session.new', { name: 'Transient requests' });
  const send = async text => {
    const receipt = await runtime.dispatch('message.send', { session: session.id, text });
    return runtime.dispatch('message.wait', { requestId: receipt.requestId });
  };
  assert.equal((await send('no response yet')).turn.steps.at(-1).text, 'Ready after retry.');
  assert.equal(attempts.get('no response yet'), 2);
  const failed = await send('repeated outage');
  assert.equal(failed.receipt.state, 'failed');
  assert.match(failed.diagnostic.message, /Service warming up/u);
  assert.equal(attempts.get('repeated outage'), 2);
  const partial = await send('partial stream');
  assert.equal(partial.receipt.state, 'failed');
  assert.equal(partial.diagnostic.code, 'model-network');
  assert.equal(partial.turn.failureCode, 'model-network');
  assert.equal(partial.turn.interruptedText, undefined);
  assert.equal(attempts.get('partial stream'), 1);
  assert.deepEqual(partial.turn.steps, []);
});

test('reasoning time freezes with the first answer chunk and survives a stopped stream', async t => {
  const { runtime } = runtimeFixture(t);
  const answer = Promise.withResolvers();
  const url = await fakeProvider(t, () => response => {
    const write = delta => response.write('data: ' + JSON.stringify({ choices: [{ delta }] }) + '\n\n');
    response.writeHead(200, { 'content-type': 'text/event-stream' });
    write({ reasoning_content: 'First ' });
    write({ reasoning_content: 'check the document.' });
    answer.promise.then(() => write({ content: 'Partial answer' }));
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Reasoning duration' });
  const sent = await runtime.dispatch('message.send', { session: id, text: 'Review' });
  const signal = wait();
  const progress = async () => (await runtime.dispatch('message.progress', { id: sent.requestId })).output;
  while ((await progress())?.reasoning !== 'First check the document.') await delay(20, undefined, { signal });
  assert.equal((await progress()).reasoningDurationMs, undefined);
  answer.resolve();
  while (!(await progress())?.text) await delay(20, undefined, { signal });
  const { reasoningDurationMs } = await progress();
  assert.ok(Number.isFinite(reasoningDurationMs) && reasoningDurationMs >= 0);
  await runtime.dispatch('session.stop', { id, turnId: sent.turnId });
  const { turn } = await runtime.dispatch('message.wait', { requestId: sent.requestId });
  assert.equal(turn.steps[0].reasoning, 'First check the document.');
  assert.equal(turn.steps[0].reasoningDurationMs, reasoningDurationMs);
  assert.equal(turn.interruptedText, 'Partial answer');
});

test('stopping a stream retains the visible partial reply outside the next model request', async t => {
  const { runtime } = runtimeFixture(t);
  const requests = [];
  const fragment = 'Stopped before commit';
  const url = await fakeProvider(t, body => {
    requests.push(body);
    if (requests.length > 1) return text('Fresh reply');
    return response => {
      response.writeHead(200, { 'content-type': 'text/event-stream' });
      response.write('data: ' + JSON.stringify(text(fragment)[0]) + '\n\n');
    };
  });
  await choose(runtime, url);
  const { id } = await runtime.dispatch('session.new', { name: 'Stop stream' });
  const sent = await runtime.dispatch('message.send', { session: id, text: 'Start the first reply' });
  const signal = wait();
  while ((await runtime.dispatch('message.progress', { id: sent.requestId })).output?.text !== fragment) {
    await delay(25, undefined, { signal });
  }
  await runtime.dispatch('session.stop', { id, turnId: sent.turnId });
  const { turn } = await runtime.dispatch('message.wait', { requestId: sent.requestId });
  assert.equal(turn.status, 'stopped');
  assert.equal(turn.interruptedText, fragment);
  assert.deepEqual(turn.steps, []);
  const next = await runtime.dispatch('message.send', { session: id, text: 'New request' });
  await runtime.dispatch('message.wait', { requestId: next.requestId });
  assert.equal(requests.length, 2);
  assert.doesNotMatch(JSON.stringify(requests[1]), new RegExp(fragment));
});

test('a truncated DeepSeek step grows its budget and keeps the committed tool result in the same turn', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { name: 'test1', path: folder });
  const requests = [];
  const url = await fakeProvider(t, body => {
    requests.push(body);
    if (requests.length === 1) return [...called('file_write', { path: 'budget.txt', mode: 'create', content: 'one write' }), usageFrame(40, 10)];
    if (requests.length === 2) return [
      { choices: [{ delta: { content: 'Partial', tool_calls: [{ index: 0, id: 'partial', function: {
        name: 'file_write', arguments: '{"path":"must-not-exist.txt"',
      } }] }, finish_reason: 'length' }] },
      { choices: [], usage: { prompt_tokens: 26_000, completion_tokens: 65_536 } },
    ];
    return [...text('Completed after budget recovery.'), usageFrame(60, 10), usageFrame(60, 10)];
  });
  await runtime.dispatch('provider.set', { id: 'ds', presetId: 'deepseek', url });
  await runtime.dispatch('model.use', { provider: 'ds', modelId: 'deepseek-flash' });
  const session = await runtime.dispatch('session.new', { name: 'Output budget', workspace: workspace.id, permissionMode: 'full' });
  const sent = await runtime.dispatch('message.send', { session: session.id, text: 'Write the fixture and report the result.' });
  const finished = await runtime.dispatch('message.wait', { requestId: sent.requestId });
  assert.equal(finished.receipt.state, 'complete', finished.diagnostic?.message);
  assert.equal(finished.turn.id, finished.receipt.turnId);
  assert.equal((await runtime.dispatch('session.show', { id: session.id })).turns.length, 1);
  assert.equal(finished.turn.steps[0].tools.length, 1);
  assert.equal(finished.turn.steps[0].tools[0].result.ok, true);
  assert.equal(finished.turn.steps[1].text, 'Completed after budget recovery.');
  assert.deepEqual(finished.turn.usage, { input: 26_100, output: 65_556, total: 91_656 });
  assert.deepEqual(finished.turn.usageAttempts.map(item => item.usage.total), [50, 91_536, 70]);
  assert.deepEqual(requests.map(body => body.max_completion_tokens), [65_536, 65_536, 131_072]);
  assert.deepEqual(requests[2].messages, requests[1].messages);
  assert.equal(readFileSync(join(folder, 'budget.txt'), 'utf8'), 'one write');
  assert.equal(existsSync(join(folder, 'must-not-exist.txt')), false);
  assert.deepEqual(runtime.snapshot().diagnostics.notices, []);
});

test('restart preserves collaboration evidence and genuine tool failures without replaying transient notices', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const url = await fakeProvider(t, () => text('Original conversation evidence.'));
  await choose(runtime, url);
  const session = await runtime.dispatch('session.new', { name: 'Conversation evidence' });
  const sent = await runtime.dispatch('message.send', { session: session.id, text: 'Read the saved evidence' });
  const completed = await runtime.dispatch('message.wait', { requestId: sent.requestId });
  const value = { turns: [{ id: completed.turn.id, steps: [{ text: 'Read original evidence.' }] }] };
  const full = { ok: true, value: { ...value, long: 'x'.repeat(80_000) } };
  const asset = runtime.resources.create('collaboration.json', Buffer.from(JSON.stringify({ ...full, text: JSON.stringify(full.value) })),
    { sessionId: session.id, workspaceId: session.workspaceId }, toolResultMime);
  runtime.store.write(next => {
    const saved = next.sessions.find(item => item.id === session.id);
    const turn = saved.turns[0];
    turn.steps[0].tools = [
      { id: 'inline', name: 'session_read_turns', input: {}, state: 'done', result: { ok: true, value, text: JSON.stringify(value) } },
      { id: 'external', name: 'subtask_read_turns', input: {}, state: 'done',
        result: { ok: true, text: JSON.stringify(value), detailResource: asset.id, resources: [asset.id] } },
      { id: 'tool-failure', name: 'session_wait', input: {}, state: 'done', result: { ok: false, text: 'Genuine tool failure.' } },
    ];
  });
  await runtime.close();
  const reopened = new RunningTree(join(folder, 'data'));
  try {
    const saved = await reopened.dispatch('session.show', { id: session.id });
    assert.deepEqual(saved.turns[0].supplements, []);
    assert.deepEqual(saved.turns[0].cancelledSupplements, []);
    const [inline, external, failure] = saved.turns[0].steps[0].tools;
    assert.equal(inline.result.value.turns[0].steps[0].text, 'Read original evidence.');
    assert.equal(external.result.detailResource, asset.id);
    const resource = JSON.parse(reopened.resources.bytes(asset.id).toString());
    assert.equal(resource.value.long.length, 80_000);
    assert.deepEqual(resource.value.turns, value.turns);
    assert.equal(failure.result.text, 'Genuine tool failure.');
    assert.deepEqual(reopened.snapshot().diagnostics.notices, []);
  } finally { await reopened.close() }
});

test('provider settings use a local catalog, test drafts without saving, and allow explicitly keyless requests', async t => {
  const { runtime } = runtimeFixture(t);
  const requests = [];
  const url = await fakeProvider(t, (body, request) => {
    requests.push({ path: request.url, model: body.model, auth: request.headers.authorization });
    if (request.headers.authorization === 'Bearer rejected-fixture') throw new Error('rejected-fixture was refused');
    return text('OK');
  });

  const catalog = await runtime.dispatch('provider.catalog');
  assert.deepEqual(new Set(catalog.protocols.map(item => item.id)),
    new Set(['openai-chat', 'openai-responses', 'anthropic-messages', 'gemini-generate']));
  assert.ok(catalog.presets.some(item => item.group === 'domestic' && item.id === 'tencent'));
  assert.ok(catalog.presets.some(item => item.group === 'international' && item.id === 'openrouter'));

  const builtin = await runtime.dispatch('provider.set', { presetId: 'deepseek', url });
  assert.equal(builtin.name, 'DeepSeek');
  assert.equal(builtin.protocol, 'openai-chat');
  assert.equal(builtin.presetId, 'deepseek');
  assert.deepEqual(builtin.models, catalog.presets.find(item => item.id === 'deepseek').models);
  assert.deepEqual(builtin.models[0].thinking.levels, ['none', 'low', 'high', 'max']);
  assert.equal(requests.length, 0);
  await runtime.dispatch('model.use', { provider: builtin.id, modelId: 'deepseek-flash' });
  const initialDefault = runtime.snapshot().defaultModel;
  await runtime.dispatch('provider.check', { id: builtin.id });
  assert.deepEqual(requests.at(-1), { path: '/v1/chat/completions', model: 'deepseek-flash', auth: undefined });

  const draft = { name: '团队模型', protocol: 'openai-chat', url: url + '/chat/completions', modelId: 'fixture', key: '' };
  assert.deepEqual(await runtime.dispatch('provider.check', draft), { modelId: 'fixture' });
  assert.deepEqual(requests.at(-1), { path: '/v1/chat/completions', model: 'fixture', auth: undefined });
  assert.equal((await runtime.dispatch('provider.list')).length, 1);
  await assert.rejects(runtime.dispatch('provider.check', { ...draft, key: 'rejected-fixture' }), /was refused/);
  assert.equal((await runtime.dispatch('provider.list')).length, 1);
  const requestCount = requests.length;
  const custom = await runtime.dispatch('provider.set', { ...draft, key: 'active-fixture' });
  assert.equal(custom.hasKey, true);
  assert.equal('secret' in custom, false);
  assert.equal(requests.length, requestCount);
  assert.deepEqual(custom.manualModels.map(model => model.id), ['fixture']);
  await runtime.dispatch('model.add', { provider: custom.id, modelId: 'another-model' });
  assert.deepEqual(runtime.snapshot().defaultModel, initialDefault);

  await assert.rejects(runtime.dispatch('provider.check', { id: custom.id, key: 'rejected-fixture' }),
    error => error.message.includes('was refused') && !error.message.includes('rejected-fixture'));
  await runtime.dispatch('provider.check', { id: custom.id });
  assert.equal(requests.at(-1).auth, 'Bearer active-fixture');
  await runtime.dispatch('provider.check', { id: custom.id, key: '' });
  assert.equal(requests.at(-1).auth, undefined);
  assert.equal((await runtime.dispatch('provider.show', { id: custom.id })).hasKey, true);
  assert.deepEqual(await runtime.dispatch('provider.test', { id: custom.id }), { modelId: 'fixture' });
  await runtime.dispatch('provider.set', { id: custom.id, key: '  ' });
  const cleared = await runtime.dispatch('provider.show', { id: custom.id });
  assert.equal(cleared.hasKey, false);
  assert.deepEqual(cleared.models, []);
  assert.deepEqual(cleared.manualModels.map(model => model.id).sort(), ['another-model', 'fixture']);
  await runtime.dispatch('provider.check', { id: custom.id, modelId: 'another-model' });
  assert.deepEqual(requests.at(-1), { path: '/v1/chat/completions', model: 'another-model', auth: undefined });
  assert.deepEqual(runtime.snapshot().defaultModel, initialDefault);

  const session = await runtime.dispatch('session.new', { name: 'Provider scope fixture' });
  await runtime.dispatch('model.use', { session: session.id, provider: builtin.id, modelId: 'deepseek-v4-pro' });
  const beforeSwitch = await runtime.dispatch('message.send', { session: session.id, text: 'First provider' });
  await runtime.dispatch('message.wait', { requestId: beforeSwitch.requestId });
  await runtime.dispatch('provider.use', { id: custom.id });
  assert.equal(runtime.snapshot().activeProviderId, custom.id);
  await runtime.dispatch('model.use', { modelId: 'fixture', currentProvider: true });
  assert.equal(runtime.snapshot().defaultModel.modelId, 'fixture');
  await assert.rejects(runtime.dispatch('model.use', {
    session: session.id, provider: builtin.id, modelId: 'deepseek-v4-pro', currentProvider: true,
  }), /当前提供商/u);
  const afterSwitch = await runtime.dispatch('message.send', { session: session.id, text: 'Second provider' });
  await runtime.dispatch('message.wait', { requestId: afterSwitch.requestId });
  const turns = (await runtime.dispatch('session.show', { id: session.id })).turns;
  assert.deepEqual(turns.map(turn => [turn.model.providerId, turn.model.modelId]),
    [[builtin.id, 'deepseek-v4-pro'], [custom.id, 'fixture']]);

  const openai = catalog.presets.find(item => item.id === 'openai');
  const switched = await runtime.dispatch('provider.set', { id: builtin.id, presetId: openai.id });
  assert.equal(switched.url, openai.url);
  assert.equal(switched.protocol, openai.protocol);
  assert.deepEqual(switched.models, openai.models);
});

test('the saved context setting caps a large model and follows a smaller model in the same session', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const url = await fakeProvider(t, () => text('Budget verified'));
  await runtime.dispatch('provider.set', { id: 'budget-fixture', protocol: 'openai-chat', url, customModels: [
    { id: 'large-window', contextWindow: 1_048_576, outputLimit: 32_000 },
    { id: 'small-window', contextWindow: 128_000, outputLimit: 32_000 },
  ] });
  await runtime.dispatch('model.use', { provider: 'budget-fixture', modelId: 'large-window' });
  const { id } = await runtime.dispatch('session.new', { name: 'Context window setting' });
  const get = (tree = runtime) => tree.dispatch('settings.get', { key: 'contextWindowLimit' });
  const set = value => runtime.dispatch('settings.set', { values: { contextWindowLimit: value } });
  async function checkBudget(inputBudget, modelId) {
    const message = await runtime.dispatch('message.send', { session: id, text: 'Check the current input budget.' });
    const { turn } = await runtime.dispatch('message.wait', { requestId: message.requestId });
    assert.equal(turn.status, 'complete');
    assert.equal(turn.model.modelId, modelId);
    assert.equal(turn.inputBudget, inputBudget);
  }
  assert.equal(await get(), '512K');
  await assert.rejects(set('128K'), /上下文窗口上限无效/u);
  await checkBudget(464_640, 'large-window');
  for (const [choice, budget] of [['768K', 720_000], ['model-default', 1_000_576], ['1M', 952_000], ['256K', 216_320]]) {
    await set(choice);
    assert.equal(await get(), choice);
    await checkBudget(budget, 'large-window');
  }
  await runtime.dispatch('model.use', { session: id, modelId: 'small-window' });
  await checkBudget(92_160, 'small-window');
  await runtime.close();
  const reopened = new RunningTree(join(folder, 'data'));
  try { assert.equal(await get(reopened), '256K') }
  finally { await reopened.close() }
});

test('custom providers persist multiple model definitions and use each model’s configured thinking levels', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const requests = [];
  const url = await fakeProvider(t, body => {
    requests.push(body);
    return text('OK');
  });
  const modelConfigs = [
    { id: 'team/review', levels: [' careful ', 'Deep-Review', 'careful', ''], contextWindow: 128_000, inputLimit: 120_000, outputLimit: 32_000 },
    { id: 'team/speed', levels: ['fast-lane', 'extended'], inputLimit: 64_000, outputLimit: 2000 },
    { id: 'team/default' },
  ];
  const provider = await runtime.dispatch('provider.set', {
    id: 'team', protocol: 'openai-chat', url, customModels: modelConfigs,
  });
  assert.deepEqual(provider.manualModels.map(model => [model.id, model.thinking.levels]), [
    ['team/review', ['careful', 'Deep-Review']], ['team/speed', ['fast-lane', 'extended']], ['team/default', []],
  ]);
  await assert.rejects(runtime.dispatch('provider.set', { id: provider.id, customModels: [modelConfigs[0], modelConfigs[0]] }), /模型 ID 重复/u);
  await assert.rejects(runtime.dispatch('provider.set', { id: provider.id, customModels: [{ ...modelConfigs[0], inputLimit: 0 }] }), /最大输入需要是正整数/u);
  assert.deepEqual((await runtime.dispatch('provider.show', { id: provider.id })).manualModels, provider.manualModels);

  await runtime.dispatch('provider.use', { id: provider.id });
  const { id: session } = await runtime.dispatch('session.new', { name: 'Custom levels fixture' });
  const chooseModel = (modelId, thinking) => runtime.dispatch('model.use', { session, modelId, thinking });
  const lastTurn = async () => (await runtime.dispatch('session.show', { id: session })).turns.at(-1);
  const send = async text => {
    const sent = await runtime.dispatch('message.send', { session, text });
    await runtime.dispatch('message.wait', { requestId: sent.requestId });
    assert.equal((await lastTurn()).status, 'complete');
    const { model: id, reasoning_effort: level } = requests.at(-1);
    return { id, level };
  };
  await chooseModel('team/review', { level: 'Deep-Review' });
  assert.deepEqual(await send('Explicit custom level'), { id: 'team/review', level: 'Deep-Review' });
  assert.equal(requests.at(-1).max_completion_tokens, 32_000);
  assert.equal((await lastTurn()).inputBudget, 92_400);
  await chooseModel('team/review', { level: 'Deep-Review', budget: 12_000 });
  await send('Fixed thinking budget');
  assert.equal(requests.at(-1).thinking_budget, 12_000);
  assert.equal(requests.at(-1).max_completion_tokens, 32_000);
  assert.equal((await lastTurn()).inputBudget, 92_400);
  assert.deepEqual((await chooseModel('team/speed')).thinking, { level: 'fast-lane' });
  assert.deepEqual(await send('First level of the new model'), { id: 'team/speed', level: 'fast-lane' });
  assert.equal(requests.at(-1).max_completion_tokens, 2000);
  assert.equal((await lastTurn()).inputBudget, 62_080);
  await chooseModel('team/default');
  assert.deepEqual(await send('Service default'), { id: 'team/default', level: undefined });
  await chooseModel('team/speed', { level: 'extended' });
  const updatedConfigs = [modelConfigs[0], { id: 'team/speed', levels: ['brisk'] }, modelConfigs[2]];
  await runtime.dispatch('provider.set', { id: provider.id, customModels: updatedConfigs });
  assert.deepEqual(await send('After editing the selected model’s levels'), { id: 'team/speed', level: 'brisk' });
  assert.equal((await lastTurn()).inputBudget, 62_080);
  const updated = await runtime.dispatch('provider.set', { id: provider.id, customModels: [modelConfigs[0], modelConfigs[2]] });
  assert.deepEqual(await send('After removing the selected model'), { id: 'team/review', level: 'careful' });

  const preset = (await runtime.dispatch('provider.catalog')).presets.find(item => item.id === 'deepseek');
  const alias = await runtime.dispatch('provider.set', { id: 'custom-endpoint', url: preset.url, protocol: preset.protocol,
    customModels: [{ id: 'deepseek-flash', levels: [] }] });
  assert.deepEqual(alias.models, []);
  assert.deepEqual(alias.manualModels.map(model => [model.id, model.thinking.levels]), [['deepseek-flash', []]]);

  await runtime.close();
  const reloaded = new RunningTree(join(folder, 'data'));
  try {
    const saved = await reloaded.dispatch('provider.show', { id: provider.id });
    assert.deepEqual(saved.manualModels, JSON.parse(JSON.stringify(updated.manualModels)));
    assert.equal(saved.modelSource, 'custom');
  } finally { await reloaded.close() }
});

test('automatic titles count Chinese and English characters within the same limit', { timeout: 25000 }, async t => {
  const { runtime } = runtimeFixture(t);
  const firstTitle = Promise.withResolvers();
  const releaseFirst = Promise.withResolvers();
  const releaseOtherTitles = Promise.withResolvers();
  const manualTitle = Promise.withResolvers();
  const releaseManual = Promise.withResolvers();
  t.after(() => { releaseFirst.resolve(); releaseOtherTitles.resolve(); releaseManual.resolve() });
  let titleRequests = 0;
  const url = await fakeProvider(t, body => {
    assert.ok(body.tools.length > 0);
    return text('main reply');
  }, async body => {
    assert.equal(body.model, 'fixture');
    assert.equal(body.tools, undefined);
    assert.equal(body.messages.length, 2);
    assert.match(body.messages[0].content, /每个汉字按 2 个字符计，其余每个字符按 1 个计，包括空格和标点。加起来最多 32 个字符/u);
    titleRequests++;
    if (body.messages.at(-1).content.startsWith('Keep the manual')) {
      manualTitle.resolve();
      await releaseManual.promise;
      return text('A model title');
    }
    if (body.messages.at(-1).content.startsWith('检查本地软件')) {
      await releaseOtherTitles.promise;
      return text('Title: “Quarterly ledger review workflow and reconciliation”\nExplanation');
    }
    if (body.messages.at(-1).content.startsWith('审查Mokrew')) {
      await releaseOtherTitles.promise;
      return text('标题：“核对Mokrew发布与运行日志 验收表单”\n解释');
    }
    firstTitle.resolve();
    await releaseFirst.promise;
    return text('标题：“' + '题'.repeat(32) + '”\n解释');
  });
  await choose(runtime, url);
  const input = { text: 'Review quarterly deployment logs and errors. This second sentence stays out.', requestId: 'first-title-fixture' };
  const first = await runtime.dispatch('message.send', input);
  assert.equal((await runtime.dispatch('session.show', { id: first.sessionId })).name, 'Review quarterly deployment logs');
  await firstTitle.promise;
  const completed = await runtime.dispatch('message.wait', { requestId: first.requestId });
  assert.equal(completed.turn.steps[0].text, 'main reply');
  assert.equal((await runtime.dispatch('session.show', { id: first.sessionId })).name, 'Review quarterly deployment logs');
  assert.deepEqual(await runtime.dispatch('message.send', input), completed.receipt);
  releaseFirst.resolve();
  await runtime.sessions.idle();
  assert.equal((await runtime.dispatch('session.show', { id: first.sessionId })).name, '题'.repeat(16));
  const follow = await runtime.dispatch('message.send', { session: first.sessionId, text: 'A follow-up' });
  await runtime.dispatch('message.wait', { requestId: follow.requestId });
  assert.equal(titleRequests, 1);

  const english = await runtime.dispatch('message.send', { text: '检查本地软件配置以及最新更新记录，并确认变更范围。' });
  assert.equal((await runtime.dispatch('session.show', { id: english.sessionId })).name, '检查本地软件配置以及最新更新记录');
  const mixed = await runtime.dispatch('message.send', { text: '审查Mokrew CLI发布内容与回归报告及实施情况。' });
  assert.equal((await runtime.dispatch('session.show', { id: mixed.sessionId })).name, '审查Mokrew CLI发布内容与回归报告');
  releaseOtherTitles.resolve();
  await runtime.sessions.idle();
  assert.equal((await runtime.dispatch('session.show', { id: english.sessionId })).name, 'Quarterly ledger review workflow');
  assert.equal((await runtime.dispatch('session.show', { id: mixed.sessionId })).name, '核对Mokrew发布与运行日志 验收表');

  const manual = await runtime.dispatch('message.send', { text: 'Keep the manual name.' });
  await manualTitle.promise;
  const manualName = 'A much longer title I chose for this conversation';
  await runtime.dispatch('session.rename', { id: manual.sessionId, name: manualName });
  releaseManual.resolve();
  await runtime.sessions.idle();
  assert.equal((await runtime.dispatch('session.show', { id: manual.sessionId })).name, manualName);
  assert.equal(titleRequests, 4);
});

test('title requests reuse the first turn selection and retry with room for reasoning', async t => {
  const { runtime } = runtimeFixture(t);
  const requests = [];
  const titles = [];
  const url = await fakeProvider(t, body => {
    requests.push(body);
    return text('Main reply');
  }, body => {
    titles.push(body);
    if (titles.length === 1) return [{ choices: [{ delta: { reasoning_content: 'Planning the title' }, finish_reason: 'length' }] }];
    return text('部署结果核对');
  });
  await runtime.dispatch('provider.set', { id: 'ds', presetId: 'deepseek', url });
  await runtime.dispatch('model.use', { provider: 'ds', modelId: 'deepseek-v4-pro', thinking: { level: 'low' } });
  const { id } = await runtime.dispatch('session.new', {});
  await runtime.dispatch('model.use', { session: id, modelId: 'deepseek-flash', thinking: { level: 'high' } });
  const input = '请核对这次部署的全部结果和报告。';
  const accepted = await runtime.dispatch('message.send', { session: id, text: input });
  const completed = await runtime.dispatch('message.wait', { requestId: accepted.requestId });
  await runtime.sessions.idle();
  assert.equal(completed.receipt.state, 'complete');
  assert.equal(requests.length, 1);
  assert.equal(requests[0].model, 'deepseek-flash');
  assert.equal(requests[0].reasoning_effort, 'high');
  assert.deepEqual(titles.map(body => body.max_completion_tokens), [1088, 4160]);
  for (const body of titles) {
    assert.equal(body.model, requests[0].model);
    assert.equal(body.reasoning_effort, requests[0].reasoning_effort);
    assert.equal(body.tools, undefined);
    assert.deepEqual(body.messages.map(message => message.role), ['system', 'user']);
    assert.ok(body.messages[0].content.startsWith('根据第一条消息生成会话标题。'));
    assert.equal(body.messages[1].content, input);
  }
  assert.equal((await runtime.dispatch('session.show', { id })).name, '部署结果核对');
  assert.deepEqual(runtime.snapshot().diagnostics.notices, []);
});

test('a title timeout keeps the temporary title and reports a warning without failing the turn', async t => {
  const { runtime } = runtimeFixture(t);
  const realTimeout = AbortSignal.timeout;
  t.mock.method(AbortSignal, 'timeout', milliseconds => realTimeout(milliseconds === 45_000 ? 350 : milliseconds));
  const titleRequested = Promise.withResolvers();
  const url = await fakeProvider(t, () => text('Main reply'), () => () => titleRequested.resolve());
  await choose(runtime, url);
  const input = 'Review the deployment. Add a longer report later.';
  const accepted = await runtime.dispatch('message.send', { text: input });
  await titleRequested.promise;
  const finished = await runtime.dispatch('message.wait', { requestId: accepted.requestId });
  await runtime.sessions.idle();
  assert.equal(finished.receipt.state, 'complete');
  assert.equal(finished.diagnostic, undefined);
  const session = await runtime.dispatch('session.show', { id: accepted.sessionId });
  assert.equal(session.name, 'Review the deployment');
  const { notices } = runtime.snapshot().diagnostics;
  assert.equal(notices.length, 1);
  assert.deepEqual(notices[0].scope, { sessionId: session.id, turnId: finished.turn.id });
  assert.equal(notices[0].code, 'session-title-failed');
  assert.equal(notices[0].level, 'warning');
  assert.match(notices[0].message, /标题请求超时/u);
  assert.ok(notices[0].expiresAt > Date.now());
});

test('directory system prompts retain their ID when moved and existing chats render the latest document', { timeout: 25000 }, async t => {
  const { runtime, folder } = runtimeFixture(t);
  const began = Promise.withResolvers();
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const prompts = [];
  const requests = [];
  const url = await fakeProvider(t, async body => {
    prompts.push(body.messages[0].content);
    requests.push(body);
    if (prompts.length === 1) {
      began.resolve();
      await release.promise;
      return called('terminal_run', { command: windows ? 'cd' : 'pwd' });
    }
    return text('Completed');
  });
  await choose(runtime, url);
  const id = 'review-prompt';
  const root = join(folder, 'data', 'data', 'templates');
  const oldEntry = join(root, '开发', 'Old prompt');
  mkdirSync(oldEntry, { recursive: true });
  writeFileSync(join(oldEntry, 'PROMPT.md'), '---\nid: old-prompt\nname: Old prompt\n---\nOld prompt body.');
  assert.ok(!(await runtime.dispatch('template.list')).some(item => item.id === 'old-prompt'));
  const firstPath = join(root, '开发', 'Review prompt', 'PROMPT.md');
  mkdirSync(join(root, '开发', 'Review prompt'), { recursive: true });
  writeFileSync(join(dirname(firstPath), 'prompt.yaml'), 'id: review-prompt\nname: Review prompt\npurpose: Inspect changes\ntags: [Git, Review, git]\n');
  writeFileSync(firstPath, 'Review carefully.\nStay concise.');
  const previous = await runtime.dispatch('template.show', { id });
  assert.deepEqual(previous.tags, ['Git', 'Review']);
  assert.equal(previous.language, 'en');
  assert.match(readFileSync(join(dirname(firstPath), 'prompt.yaml'), 'utf8'), /id: review-prompt/u);
  assert.match(readFileSync(firstPath, 'utf8'), /Review carefully/u);
  const listed = (await runtime.dispatch('template.list')).find(item => item.id === id);
  assert.equal(listed.category, '开发');
  assert.equal(Object.hasOwn(listed, 'body'), false);
  const first = await runtime.dispatch('message.send', { template: id, text: 'First round' });
  await began.promise;
  const moved = await runtime.dispatch('template.save', {
    id, category: '维护', body: 'Use the updated instructions. Runtime locale {{ runtime.locale }}.',
  });
  assert.equal(moved.id, id);
  assert.equal(existsSync(firstPath), false);
  assert.equal((await runtime.dispatch('template.show', { id })).category, '维护');
  assert.ok(runtime.tools.available().some(tool => tool.name === 'prompt_read'));
  await runtime.dispatch('session.permissionMode', { id: first.sessionId, mode: 'approval' });
  release.resolve();
  const completed = await runtime.dispatch('message.wait', { requestId: first.requestId });
  assert.equal(requests[0].messages[1].content, 'First round' + permissionBlock('read-only'));
  assert.equal(requests[1].messages[1].content, 'First round' + permissionBlock('approval'));
  assert.equal(requests[1].messages.at(-1).role, 'tool');
  assert.ok(JSON.parse(requests[1].messages.at(-1).content).ok);
  assert.ok(!requests[0].tools.some(tool => tool.function.name === 'file_write'));
  assert.ok(requests[1].tools.some(tool => tool.function.name === 'file_write'));
  assert.equal(completed.turn.input.prompt, 'First round');
  const second = await runtime.dispatch('message.send', { session: first.sessionId, text: 'Second round' });
  await runtime.dispatch('message.wait', { requestId: second.requestId });
  const fresh = await runtime.dispatch('message.send', { template: id, text: 'New chat from the same template' });
  await runtime.dispatch('message.wait', { requestId: fresh.requestId });
  const rendered = 'Use the updated instructions. Runtime locale ' + new Intl.DateTimeFormat().resolvedOptions().locale + '.';
  assert.deepEqual(prompts, [previous.body, rendered, rendered, rendered]);
  const session = await runtime.dispatch('session.show', { id: first.sessionId });
  assert.equal(session.systemPrompt, previous.body);
  await runtime.dispatch('template.remove', { id });
  assert.equal((await runtime.dispatch('template.list')).some(item => item.id === id), false);
  const deleted = await runtime.dispatch('message.send', { session: first.sessionId, text: 'Use the removed template' });
  const failed = await runtime.dispatch('message.wait', { requestId: deleted.requestId });
  assert.equal(failed.receipt.state, 'failed');
  assert.equal(failed.diagnostic.code, 'system-prompt');
  assert.match(failed.diagnostic.message, /未找到模板/u);
  assert.equal(Object.hasOwn(failed.turn, 'error'), false);
  assert.equal(prompts.length, 4);
});

test('the session keeps its locale and renders workspace fields while the message retains its selected skill', async t => {
  const { locale, timeZone } = new Intl.DateTimeFormat().resolvedOptions();
  const environment = [
    '[ENVIRONMENT]', 'platform: ' + process.platform, 'arch: ' + process.arch, 'kernelRelease: ' + kernelRelease(),
    'locale: ' + locale, 'timeZone: ' + (timeZone ?? 'null'), '[/ENVIRONMENT]',
  ].join('\n');
  const { runtime, folder } = runtimeFixture(t);
  const variables = await runtime.dispatch('template.variables', { language: 'en-US' });
  for (const name of ['runtime.kernelRelease', 'runtime.locale', 'runtime.timeZone']) {
    assert.ok(variables.some(variable => variable.name === name), name);
  }
  const skill = join(runtime.store.paths.skills, 'citation-check');
  mkdirSync(skill, { recursive: true });
  writeFileSync(join(skill, 'SKILL.md'), '---\nname: Citation Check\ndescription: Check the cited material\n---\nOriginal selected skill body');
  const project = join(folder, 'project');
  mkdirSync(project);
  const file = join(project, 'notes.txt');
  writeFileSync(file, 'Referenced file contents');
  const received = [];
  await choose(runtime, await fakeProvider(t, body => {
    received.push({ system: body.messages[0].content, latest: body.messages.at(-1).content,
      firstUser: body.messages[1].content, tools: body.tools.map(tool => tool.function.name) });
    return text('verified');
  }));
  const workspace = await runtime.dispatch('workspace.add', { path: project });
  const chat = await runtime.dispatch('session.new', { workspace: workspace.id, language: 'en-US', name: 'English task' });
  const work = await runtime.dispatch('message.send', { session: chat.id, language: 'zh-CN', text: 'Review these references',
    references: [{ kind: 'file', path: file }, { kind: 'directory', path: project }, { kind: 'skill', id: 'citation-check' }] });
  writeFileSync(join(skill, 'SKILL.md'), 'Updated skill body');
  const completed = await runtime.dispatch('message.wait', { requestId: work.requestId });
  assert.match(received[0].latest, /\[REFERENCES\][\s\S]*notes\.txt/);
  assert.match(received[0].latest, /\[SKILL MUST USE\][\s\S]*Original selected skill body/);
  assert.match(received[0].latest, /\[USER REQUEST\]\nReview these references\n\[\/USER REQUEST\]/);
  assert.equal(received[0].latest, completed.turn.input.prompt + permissionBlock('read-only'));
  assert.ok(received[0].system.includes(workspaceBlock(workspace)));
  assert.doesNotMatch(received[0].system, /\{\{/u);
  assert.match(received[0].system, /^## 1\. Role agreement\n\n/u);
  assert.match(received[0].system, /^## 2\. Session permissions and workspace$/mu);
  assert.match(received[0].system, /^## 5\. Tool use$/mu);
  assert.match(received[0].system, /^## 6\. Example scenarios$/mu);
  assert.match(chat.systemPrompt, /Methods and tools/);
  assert.ok(!received[0].tools.includes('file_write'));
  await runtime.dispatch('session.permissionMode', { id: chat.id, mode: 'full' });
  const followUp = await runtime.dispatch('message.send', { session: chat.id, language: 'zh-CN', text: 'Follow up' });
  await runtime.dispatch('message.wait', { requestId: followUp.requestId });
  // The prompt body is stable. The host-tool footer is per request and
  // must describe exactly the capabilities exposed under its permission mode.
  const body = request => {
    const hostTools = request.tools.filter(name =>
      ['web_', 'computer_', 'terminal_', 'external_terminal_', 'internal_terminal_',
        'browser_', 'external_browser_', 'internal_browser_'].some(prefix => name.startsWith(prefix)));
    const footer = '\n\nHost tools available for this request\n' + hostTools.join(', ');
    assert.ok(request.system.endsWith(footer));
    return request.system.slice(0, -footer.length);
  };
  assert.equal(body(received[1]), body(received[0]));
  assert.ok(!received[0].tools.includes('internal_terminal_open'));
  assert.ok(received[1].tools.includes('internal_terminal_open'));
  assert.equal(received[1].latest, 'Follow up' + permissionBlock('full'));
  assert.equal(received[1].firstUser, completed.turn.input.prompt);
  assert.ok(received[1].tools.includes('file_write'));
  rmSync(project, { recursive: true });
  const fromVirtual = await runtime.dispatch('message.send', { session: chat.id, text: 'Check the workspace' });
  const result = await runtime.dispatch('message.wait', { requestId: fromVirtual.requestId });
  assert.equal(result.receipt.state, 'complete', result.turn.error);
  assert.equal(received[2].system, received[1].system.replace(workspaceBlock(workspace), workspaceBlock({ ...workspace, path: null })));
  assert.match(received[2].system, /absolute `cwd`/);
  assert.equal((await runtime.dispatch('session.show', { id: chat.id })).workspaceId, workspace.id);
  const chinese = await runtime.dispatch('session.new', { language: 'zh-CN', name: '中文任务' });
  assert.match(chinese.systemPrompt, /^你是墨伴的任务执行者。/mu);
  const chineseRequest = await runtime.dispatch('message.send', { session: chinese.id, text: '检查系统提示词' });
  await runtime.dispatch('message.wait', { requestId: chineseRequest.requestId });
  assert.match(received[3].system, /^## 1\. 岗位协议\n\n/u);
  assert.match(received[3].system, /^## 3\. 用户消息分段$/mu);
  assert.match(received[3].system, /^## 5\. 工具使用$/mu);
  assert.match(received[3].system, /^## 6\. 场景示例$/mu);
  assert.doesNotMatch(received[3].system, /\{\{/u);

  const storedBeforeMerge = '这是已有会话保存的提示词正文。';
  runtime.store.write(next => {
    next.sessions.find(session => session.id === chinese.id).systemPrompt = storedBeforeMerge;
  });
  const existingRequest = await runtime.dispatch('message.send', { session: chinese.id, text: '继续现有任务' });
  await runtime.dispatch('message.wait', { requestId: existingRequest.requestId });
  assert.equal(received[4].system, received[3].system);

  const headings = [8, 6, 5, 3, 9, 4].flatMap((count, index) => {
    const number = index + 1;
    return ['## ' + number + '.', ...Array.from({ length: count }, (_, subindex) => '### ' + number + '.' + (subindex + 1))];
  });
  for (const { system } of [received[0], received[3], received[4]]) {
    assert.deepEqual(system.match(/^#{2,3} \S+/gmu), headings);
    assert.ok(system.includes(environment));
    assert.equal(system.split('[/ENVIRONMENT]').length, 2);
    for (const marker of ['[CURRENT PERMISSION MODE]', '[REFERENCES]', '[SKILL MUST USE]', '[USER REQUEST]',
      '[HISTORY SUMMARY ...]', '[/HISTORY SUMMARY]']) {
      assert.equal(system.split(marker).length, 2, `Expected one explanation of ${marker}`);
    }
  }
  assert.equal((await runtime.dispatch('message.send', { requestId: work.requestId, text: 'Different retry' })).requestId, work.requestId);
});

test('home PDF selections use the editor owner only for validation and the first user message', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const path = join(folder, 'reference.pdf');
  const file = await runtime.dispatch('tool.invoke', { name: 'document_create', workspace: workspace.id, input: { path } });
  assert.equal(file.ok, true);
  const home = { workspace: workspace.id, homeWorkspace: workspace.id };
  const doc = await runtime.dispatch('document.open', { ...home, path, editor: true });
  const request = { kind: 'document', documentId: doc.id, revision: doc.revision, anchor: { format: 'pdf', page: 1 } };
  const validate = scope => runtime.dispatch('reference.validate', { ...scope, references: [request] });
  const other = await runtime.dispatch('session.new', { workspace: workspace.id, name: 'No access' });
  const unrelated = await runtime.dispatch('workspace.add', { path: mkdirSync(join(folder, 'other'), { recursive: true }) });
  const [reference] = await validate(home);
  assert.equal(reference.documentId, doc.id);
  assert.equal(reference.excerpt, undefined);
  assert.ok(reference.selectionVersion);
  await assert.rejects(validate({ session: other.id }), /PDF 草稿不属于当前会话/);
  await assert.rejects(validate({ session: other.id, ...home }), /会话或工作区首页/);
  await assert.rejects(validate({ ...home, workspace: unrelated.id }), /首页引用不属于当前工作区/);
  await assert.rejects(validate({ homeWorkspace: unrelated.id }), /PDF 草稿不属于当前会话/);
  let calls = 0;
  await choose(runtime, await fakeProvider(t, () => {
    if (++calls === 1) return called('document_read', { id: doc.id }, 'read-home-reference');
    return text('ok');
  }));
  const send = scope => runtime.dispatch('message.send', { ...scope, text: 'Read the selected page', references: [reference] });
  await assert.rejects(send({ ...home, session: other.id }), /首条用户消息/);
  await assert.rejects(send({ ...home, workspace: unrelated.id }), /首页引用不属于当前工作区/);
  const first = await send(home);
  const { turn } = await runtime.dispatch('message.wait', { requestId: first.requestId }, wait());
  assert.equal(turn.input.references[0].selectionVersion, reference.selectionVersion);
  const tools = turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools : []);
  const read = tools.find(tool => tool.id === 'read-home-reference');
  assert.equal(read.result.ok, true, read.result.text);
  await assert.rejects(validate({ session: other.id }), /PDF 草稿不属于当前会话/);
});

test('a cited home document keeps its native working copy when the first message starts a chat', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const create = async name => {
    const path = join(folder, name);
    const file = await runtime.dispatch('tool.invoke', { name: 'document_create', workspace: workspace.id,
      input: { path } });
    assert.equal(file.ok, true);
    return runtime.dispatch('document.open', { path, homeWorkspace: workspace.id });
  };
  const doc = await create('reference.docx');
  const privateDoc = await create('private.docx');
  const scope = { id: doc.id, homeWorkspace: workspace.id };
  await runtime.dispatch('document.mode', { ...scope, edit: true });
  await runtime.dispatch('document.command', { ...scope, command: { kind: 'word.insertParagraph', text: 'Unsaved native reference' } });
  const view = await runtime.dispatch('document.preview', scope);
  const paragraph = view.content.word.blocks.find(item => item.text === 'Unsaved native reference');
  assert.ok(paragraph.id);
  let calls = 0;
  await choose(runtime, await fakeProvider(t, body => {
    calls++;
    if (calls === 1) {
      assert.match(body.messages.at(-1).content, /Unsaved native reference/);
      return called('document_read', { id: doc.id }, 'cited-copy');
    }
    if (calls === 2) return called('document_read', { id: privateDoc.id }, 'unrelated-copy');
    return text('verified');
  }));
  const selection = { kind: 'document', documentId: doc.id, revision: view.document.revision,
    anchor: { format: 'docx', start: { paragraphId: paragraph.id, offset: 0 }, end: { paragraphId: paragraph.id, offset: paragraph.text.length } } };
  const [validated] = await runtime.dispatch('reference.validate', { workspace: workspace.id, references: [selection] });
  assert.equal(validated.excerpt, undefined);
  await runtime.dispatch('document.mode', { ...scope, edit: false });
  const first = await runtime.dispatch('message.send', { workspace: workspace.id, text: 'Read this selection',
    references: [{ ...validated, excerpt: 'untrusted client excerpt' }] });
  const { turn } = await runtime.dispatch('message.wait', { requestId: first.requestId });
  assert.equal(calls, 3);
  assert.equal(turn.input.references[0].excerpt, paragraph.text);
  const tools = turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools : []);
  const cited = tools.find(step => step.id === 'cited-copy');
  const unrelated = tools.find(step => step.id === 'unrelated-copy');
  assert.equal(cited.result.ok, true);
  const contents = cited.result.detailResource ? runtime.resources.bytes(cited.result.detailResource).toString() : cited.result.text;
  assert.match(contents, /Unsaved native reference/);
  assert.equal(unrelated.result.ok, false);
});

test('a local Agent can manage skill and prompt packages while built-in prompts remain read-only', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const invoke = (name, input = {}) => runtime.dispatch('tool.invoke', { name, input, workspace: workspace.id });
  const catalog = new Set(runtime.tools.available().map(tool => tool.name));
  for (const name of ['skill_list', 'skill_read', 'skill_create', 'skill_edit', 'skill_delete',
    'prompt_list', 'prompt_read', 'prompt_variables', 'prompt_create', 'prompt_edit', 'prompt_delete',
    'subtask_create', 'subtask_list', 'subtask_read_turns', 'subtask_send', 'subtask_wait', 'subtask_stop']) {
    assert.ok(catalog.has(name), name);
  }
  for (const name of ['terminal_query', 'resource_read', 'file_attach', 'skill_file', 'document_create_docx',
    'document_create_xlsx', 'document_create_pptx', 'document_create_pdf', 'document_pdf_edit', 'document_export',
    'browser_navigate', 'browser_click', 'browser_type', 'browser_upload', 'browser_download', 'mcp_tool_list', 'mcp_resource_list']) {
    assert.ok(!catalog.has(name), name);
    await assert.rejects(invoke(name), /工具不可用/u);
  }
  await assert.rejects(invoke('file_write', { path: 'old-mode.txt', content: 'Fixture', createOnly: true }), /创建或替换/u);

  await choose(runtime, await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role !== 'tool') return called('skill_create', { id: 'review-notes', name: 'Review notes', body: 'Check the evidence.' });
    const result = JSON.parse(last.content);
    assert.equal(result.ok, true, result.text);
    return text('Created the local skill.');
  }));
  const chat = await runtime.dispatch('session.new', { workspace: workspace.id, permissionMode: 'full' });
  const job = await runtime.dispatch('message.send', { session: chat.id, text: 'Create the review skill.' });
  await runtime.dispatch('message.wait', { requestId: job.requestId }, wait());
  const skill = await invoke('skill_read', { id: 'review-notes' });
  assert.match(skill.text, /Check the evidence/u);
  await assert.rejects(invoke('skill_edit', { id: 'review-notes', body: 'Stale' }), /版本/u);
  await invoke('skill_edit', { id: 'review-notes', path: 'notes/review.md', body: 'Review checklist' });
  assert.equal((await invoke('skill_read', { id: 'review-notes', path: 'notes/review.md' })).text, 'Review checklist');
  await invoke('skill_delete', { id: 'review-notes', path: 'notes/review.md' });
  await invoke('skill_delete', { id: 'review-notes', version: skill.value.version });
  assert.ok(!(await invoke('skill_list')).value.some(item => item.id === 'review-notes'));

  const id = 'creative-edit';
  await assert.rejects(invoke('prompt_create', { id, language: 'zh-CN', body: '工作区 {{ workspace.unknown }}' }),
    /第 1 行 未知模板变量/u);
  assert.ok(!(await invoke('prompt_list')).value.some(item => item.id === id));
  await invoke('prompt_create', { id, language: 'zh-CN', body: '保持叙事一致。' });
  const chinese = await invoke('prompt_read', { id, language: 'zh-CN' });
  assert.match(chinese.value.path, /PROMPT\.zh-CN\.md$/u);
  writeFileSync(join(dirname(chinese.value.path), 'PROMPT.xx.md'), 'An unrecognized variant.');
  assert.equal((await invoke('prompt_read', { id, language: 'en-US' })).text, 'An unrecognized variant.');
  await assert.rejects(invoke('prompt_read', { id, language: 'en-US', exact: true }), /没有可用的语言版本/u);
  await invoke('prompt_edit', { id, language: 'en-GB', body: 'Preserve the narrative voice.' });
  const english = await invoke('prompt_read', { id, language: 'en' });
  assert.equal(english.value.language, 'en-GB');
  assert.equal(english.value.variants.find(item => item.name === 'PROMPT.xx.md').language, undefined);
  await assert.rejects(invoke('prompt_edit', { id, language: 'en-GB', version: english.value.version, body: '{{#if workspace.virtual}}' }),
    /if 分支缺少/u);
  assert.equal(readFileSync(english.value.path, 'utf8'), english.text);
  const updated = await invoke('prompt_edit', { id, language: 'en-GB', version: english.value.version, body: 'Preserve narrative continuity.' });
  assert.equal(readFileSync(updated.value.path, 'utf8'), 'Preserve narrative continuity.');
  const renamed = await invoke('prompt_edit', { id, language: 'en-GB', name: 'Narrative review',
    version: updated.value.version, entryVersion: updated.value.entryVersion });
  assert.equal(renamed.value.directoryName, 'Narrative review');
  assert.equal(renamed.value.version, updated.value.version);
  assert.ok(!existsSync(updated.value.path));
  assert.equal(readFileSync(renamed.value.path, 'utf8'), 'Preserve narrative continuity.');
  assert.equal((await invoke('prompt_read', { id, language: 'zh-CN', exact: true })).text, chinese.text);
  await assert.rejects(invoke('prompt_edit', { id, language: 'en-GB', version: renamed.value.version,
    entryVersion: updated.value.entryVersion, purpose: 'Stale metadata' }), /条目已变化/u);
  await assert.rejects(invoke('prompt_delete', { id, language: 'en-GB', version: english.value.version }), /提示词已变化/u);
  await invoke('prompt_delete', { id, language: 'en-GB', version: updated.value.version });
  assert.equal((await invoke('prompt_read', { id, language: 'en' })).text, 'An unrecognized variant.');
  const builtin = await invoke('prompt_read', { id: 'mokrew-default', language: 'zh-CN' });
  assert.match(builtin.text, /墨伴的任务执行者/u);
  await assert.rejects(invoke('prompt_edit', { id: 'mokrew-default', language: 'zh-CN',
    version: builtin.value.version, body: 'overwrite' }), /只读/u);
  await assert.rejects(invoke('prompt_delete', { id: 'mokrew-default' }), /只读/u);
  await assert.rejects(invoke('file_write', { path: builtin.value.path, mode: 'replace', content: 'overwrite' }), /只读/u);
  await invoke('prompt_delete', { id });
  const known = (await runtime.dispatch('tool.catalog', { session: chat.id })).map(tool => tool.name);
  const withoutDesktop = names => [...names].filter(name => !name.startsWith('computer_') && name !== 'external_terminal_connect');
  assert.ok(known.includes('internal_terminal_open'));
  assert.deepEqual(withoutDesktop(known), withoutDesktop(catalog));
});

test('Agent discovers prompt variables in read-only mode and writes a usable system prompt after approval', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const project = join(folder, 'test1');
  mkdirSync(project);
  const workspace = await runtime.dispatch('workspace.add', { path: project });
  const id = 'review-template';
  const body = 'Review the workspace {{ workspace.name }}.{{#if workspace.path}} Use the local files.{{/if}}';
  const reading = ['prompt_list', 'prompt_read', 'prompt_variables'];
  const writing = ['prompt_create', 'prompt_edit', 'prompt_delete'];
  let rendered;
  const url = await fakeProvider(t, request => {
    const last = request.messages.at(-1);
    if (last.role === 'tool') return text('Done.');
    const names = request.tools.map(item => item.function.name);
    if (userText(last.content) === 'List variables') {
      assert.ok(reading.every(name => names.includes(name)));
      assert.ok(writing.every(name => !names.includes(name)));
      return called('prompt_variables', { language: 'en' });
    }
    if (userText(last.content) === 'Save a template') {
      assert.ok([...reading, ...writing].every(name => names.includes(name)));
      return called('prompt_create', { id, language: 'en', body });
    }
    rendered = request.messages[0].content;
    return text('Template applied.');
  });
  await choose(runtime, url);
  const listed = await runtime.dispatch('message.send', { workspace: workspace.id, text: 'List variables' });
  const { turn: readTurn } = await runtime.sessions.waitRequest(listed.requestId, wait());
  const variables = readTurn.steps.flatMap(step => step.tools ?? []).find(call => call.name === 'prompt_variables').result;
  assert.equal(variables.ok, true);
  assert.deepEqual(variables.value, await runtime.dispatch('template.variables', { language: 'en' }));

  const creation = await runtime.dispatch('message.send', {
    workspace: workspace.id, permissionMode: 'approval', text: 'Save a template',
  });
  const pending = await eventually(() => {
    const { turn } = runtime.sessions.status(creation.requestId);
    return turn?.status === 'waiting' && turn;
  });
  const tool = pending.steps.at(-1).tools[0];
  assert.equal(tool.name, 'prompt_create');
  assert.ok(!(await runtime.dispatch('template.list')).some(item => item.id === id));
  await runtime.dispatch('approval.resolve', { sessionId: creation.sessionId, turnId: pending.id, callId: tool.id,
    approvalId: tool.authorization.id, decision: 'allow', target: 'operation', scope: 'session' });
  const { turn: written } = await runtime.sessions.waitRequest(creation.requestId, wait());
  const created = written.steps.flatMap(step => step.tools ?? []).find(call => call.name === 'prompt_create');
  assert.equal(created.result.ok, true, created.result.text);
  const applied = await runtime.dispatch('message.send', { workspace: workspace.id, template: id, text: 'Use the saved prompt' });
  await runtime.sessions.waitRequest(applied.requestId, wait());
  assert.equal(rendered, 'Review the workspace test1. Use the local files.');
});

test('CLI reconnects only for reads and warns when the interrupted tool may have had side effects', async () => {
  const receipt = { sessionId: 'session', requestId: 'original', state: 'active' };
  const calls = [];
  const result = await waitForReply({
    async call(action, args) {
      calls.push([action, args.id ?? args.requestId]);
      if (calls.length === 1) throw new TypeError('fetch failed');
      return { receipt: { ...receipt, state: 'failed' }, sessionId: receipt.sessionId, turn: {
        id: 't', status: 'failed', stage: 'tools', startedAt: '2026-01-01T00:00:00Z',
        input: { requestId: receipt.requestId, text: '', prompt: '', source: { kind: 'user' }, references: [], at: '2026-01-01T00:00:00Z' },
        supplements: [], cancelledSupplements: [], children: [],
        steps: [{ kind: 'assistant', text: '', tools: [{ id: 'c', name: 'terminal_run', input: {}, state: 'uncertain', uncertainty: 'interrupted' }] }],
      } };
    },
  }, receipt, true, wait());
  assert.equal(result.exit, 1);
  assert.match(result.data.outcome, /结果无法确认/u);
  assert.deepEqual(calls, [['message.observe', 'original'], ['message.observe', 'original'], ['message.receipt', 'original']]);

  let attempts = 0;
  await assert.rejects(readProgress(async () => { attempts++; throw new Error('invalid request') }, wait()), /invalid request/u);
  assert.equal(attempts, 1, 'a rejected request must not be polled again');
});

test('CLI rejects a malformed receipt without retrying or rendering a partial turn', async () => {
  const receipt = { sessionId: 'session', requestId: 'original', state: 'complete' };
  const calls = [];
  const client = { async call(action) {
    calls.push(action);
    if (action === 'message.observe') return { receipt, status: 'complete' };
    return { receipt, sessionId: receipt.sessionId, turn: { status: 'complete', steps: 'invalid' } };
  } };
  const result = await waitForReply(client, receipt, true, wait());
  assert.equal(result.exit, 1);
  assert.match(result.notice, /message receipt/u);
  assert.deepEqual(result.data, { ...receipt, state: 'detached' });
  assert.deepEqual(calls, ['message.observe', 'message.receipt']);
});

test('CLI stops waiting if the original goal is removed or paused', async () => {
  const receipt = { sessionId: 'session', requestId: 'request', state: 'complete' };
  for (const goal of [null, { id: 'goal', objective: 'test', status: 'paused', reason: 'Waiting for input' }]) {
    const result = await waitForReply({ async call() { return { receipt, goal, sessionId: receipt.sessionId } } }, receipt, true, wait(), 'goal');
    assert.equal(result.exit, 1);
    assert.equal(result.data.state, goal?.status ?? 'detached');
  }
});

test('CLI queue shares live receipts with the composer and preserves cancelled, edited and recovered requests', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-queue-'));
  const data = join(folder, 'data');
  let host = await Host.open(data);
  const gate = Promise.withResolvers();
  t.after(async () => { gate.resolve(); try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'queue' };
  const { command, fromStdin } = makeCli(env);
  const { runtime } = host;
  let calls = 0;
  await choose(runtime, await fakeProvider(t, async () => {
    if (++calls === 1) await gate.promise;
    return text('ok');
  }));
  const workspace = runtime.snapshot().defaultWorkspaceId;
  const { id } = await runtime.dispatch('session.new', { name: 'CLI queue', workspace });
  const show = () => host.runtime.dispatch('session.show', { id });
  const raw = () => host.runtime.store.read().sessions.find(session => session.id === id);
  const queue = (...args) => command('ss', 'queue', ...args);
  const change = args => host.runtime.dispatch('message.queue', args);
  const draft = () => host.runtime.dispatch('draft.show', { kind: 'message', session: id });
  await command('ws', 'use', workspace);
  await command('ss', 'use', id);
  await runtime.dispatch('message.send', { session: id, text: 'Hold this turn' });
  const first = await untilGoalState(runtime, id, value => value.activeTurnId && calls === 1);
  await command('msg', 'leave me here');
  const a = await command('msg', 'queue', 'one');
  const b = await command('msg', 'queue', 'two');
  const extra = await command('msg', 'steer', 'extra');
  const listed = await queue();
  assert.deepEqual(listed.map(entry => entry.id), [extra.pendingId, a.pendingId, b.pendingId]);
  assert.equal((await draft()).body, 'leave me here');
  const before = await show();
  const old = pendingMessages(before).find(entry => entry.id === a.pendingId);
  await fromStdin('one\nedited', 'ss', 'queue', 'edit', a.pendingId);
  await assert.rejects(change({ ...queueCommand(before, 'edit', old), text: 'stale edit' }), /已被修改/);
  await assert.rejects(change(queueCommand(before, 'clear')), /顺序已变化/);
  await queue('move', b.pendingId, '1');
  assert.deepEqual((await show()).queue.map(q => q.text), ['two', 'one\nedited']);
  await queue('steer', b.pendingId);
  assert.equal((await show()).turns[0].supplements[1].requestId, b.requestId);
  const conflict = queueCommand(before, 'withdraw', pendingMessages(before)[0]);
  await assert.rejects(change({ ...conflict, destination: 'cli', draftRevision: 0 }), /草稿已变化/);
  await queue('withdraw', extra.pendingId);
  assert.equal((await draft()).body, 'leave me here\nextra');
  assert.equal((await runtime.dispatch('message.receipt', { requestId: extra.requestId })).receipt.state, 'cancelled');
  await runtime.dispatch('session.stop', { id, turnId: 'different' });
  assert.equal(!!(await show()).queuePaused, false);
  await runtime.dispatch('session.stop', { id, turnId: first.activeTurnId });
  gate.resolve();
  const stopped = await untilGoalState(runtime, id, value => value.turns[0].status === 'stopped');
  assert.ok(stopped.queuePaused);
  const failed = pendingMessages(stopped).find(entry => entry.kind === 'undelivered');
  assert.equal(failed.input.requestId, b.requestId);
  const recovered = await queue('recover', failed.id);
  assert.notEqual(recovered.requestId, b.requestId);
  await assert.rejects(change(queueCommand(stopped, 'recover', failed)), /已被修改/);
  assert.equal((await show()).queueHistory, undefined);
  const c = await command('msg', 'queue', 'to remove');
  await queue('remove', c.pendingId);
  assert.deepEqual(raw().queueHistory.map(item => item.action), ['edit', 'withdraw', 'remove']);
  await host.close();
  host = await Host.open(data);
  assert.equal((await show()).turns.length, 1);
  assert.equal((await show()).queuePaused, true);
  assert.equal(raw().queueHistory[0].input.text, 'one');
  assert.deepEqual((await show()).queue.map(input => input.requestId), [a.requestId, recovered.requestId]);
  await change(queueCommand(await show(), 'resume'));
  const finished = await untilGoalState(host.runtime, id, value => value.turns[2]?.status === 'complete');
  assert.deepEqual(finished.turns.map(turn => turn.input.text), ['Hold this turn', 'one\nedited', 'two']);
  assert.equal(finished.queue.length, 0);
  assert.equal(calls, 3);
});

test('paused user queues validate files before editing and restore composer drafts atomically', async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-edit-queue-'));
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const { runtime } = host;
  await choose(runtime, await fakeProvider(t, () => text('unexpected')));
  const path = join(folder, 'project');
  mkdirSync(path);
  writeFileSync(join(path, 'source.txt'), 'test file');
  const workspace = (await runtime.dispatch('workspace.add', { path })).id;
  const { id } = await runtime.dispatch('session.new', { workspace, name: 'edit' });
  const change = args => runtime.dispatch('message.queue', { session: id, ...args });
  const read = () => runtime.dispatch('session.show', { id });
  await change({ action: 'pause' });
  const first = await runtime.dispatch('message.send', { session: id, text: 'first', references: [{ kind: 'file', path: 'source.txt' }] });
  await runtime.dispatch('message.send', { session: id, text: 'second' });
  assert.equal((await runtime.dispatch('message.observe', { id: first.requestId })).queuePaused, true);
  const session = await read();
  const command = queueCommand(session, 'edit', pendingMessages(session)[0]);
  const previous = { text: 'original draft', references: [] };
  const save = value => runtime.dispatch('workbench.save', { session: id, kind: 'composer', slot: id, value });
  const value = { text: 'amended', references: [], queueEdit: { target: command.target, previous } };
  const saved = await save(value);
  const edit = { ...command, text: value.text, destination: 'composer', draftRevision: saved.revision };
  rmSync(join(path, 'source.txt'));
  await assert.rejects(change(edit));
  assert.equal((await read()).queue[0].text, 'first');
  const changed = await save({ ...value, text: 'newer draft' });
  await assert.rejects(change({ ...edit, references: [] }), /已修改草稿/);
  const success = await change({ ...edit, text: changed.value.text, references: [], draftRevision: changed.revision });
  assert.deepEqual(success.restored.value, previous);
  assert.deepEqual((await runtime.dispatch('workbench.list')).find(row => row.key === changed.key).value, previous);
  assert.deepEqual((await read()).queue.map(input => input.text), ['newer draft', 'second']);
  assert.equal((await read()).turns.length, 0);
  assert.equal((await change(queueCommand(await read(), 'clear'))).removed, 2);
  assert.equal((await read()).queue.length, 0);
});

test('CLI sysprompt selects a home draft prompt, binds it on send and keeps existing sessions read-only', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-prompts-'));
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'prompt-a' };
  const { command, start } = makeCli(env);
  const { command: other } = makeCli({ ...env, MOKREW_CLI_CONTEXT: 'prompt-b' });
  const prompts = [];
  const { runtime } = host;
  await choose(runtime, await fakeProvider(t, body => {
    prompts.push(body.messages.find(item => item.role === 'system')?.content);
    return text('Received');
  }));
  const custom = await runtime.dispatch('template.save', { id: 'cli-reviewer', name: '校对助手', purpose: '措辞检查',
    language: 'zh-CN', body: 'Review fixture for {{ workspace.name }}.' });
  const french = await runtime.dispatch('template.save', { id: 'cli-fr', name: '法语助手', language: 'fr', body: 'En français.' });
  const original = await command('sp', 'show');
  assert.equal(original.isDefault, true);
  assert.equal(original.readOnly, false);
  assert.equal(original.body, undefined);
  await assert.rejects(command('sp', 'use', '2'), /sysprompt list/u);
  const list = await command('sysprompt', 'ls');
  assert.deepEqual(list.filter(item => item.current).map(item => item.id), [original.id]);
  assert.equal(list.find(item => item.id === french.id).available, false);
  await assert.rejects(command('sp', 'use', french.id), /语言版本/u);
  assert.equal((await command('sp', 'show')).id, original.id);
  const number = String(list.find(item => item.id === custom.id).number);
  const file = join(folder, 'notes.txt');
  writeFileSync(file, 'Notes');
  await command('msg', 'Please review');
  await command('ref', file);
  await command('goal', 'set');
  const draft = await command('msg');
  assert.equal((await command('sp', 'use', number)).id, custom.id);
  const selected = await command('msg');
  assert.equal(selected.systemPrompt.id, custom.id);
  assert.equal(selected.body, draft.body);
  assert.equal(selected.directive, 'goal');
  assert.deepEqual(selected.references, draft.references);
  await command('sysprompt', 'use', custom.name);
  assert.equal((await command('msg')).version, selected.version);
  assert.equal((await command('st')).systemPrompt.id, custom.id);
  assert.equal((await other('sp', 'show')).id, original.id);
  assert.match(await start('sp', 'show').done, /校对助手.*新会话/u);
  assert.equal((await command('sp', 'show', '--body')).body, custom.body);
  assert.equal((await command('sp', 'reset')).id, original.id);
  const reset = await command('msg');
  assert.equal(reset.body, draft.body);
  assert.deepEqual(reset.references, draft.references);
  assert.equal(reset.directive, 'goal');
  await command('goal', 'unset');
  await command('sysprompt', 'use', custom.id);
  await command('msg', 'Review the notes');
  const home = await command('st');
  const project = join(folder, 'second');
  mkdirSync(project);
  const added = await runtime.dispatch('workspace.add', { name: 'Second', path: project });
  await command('ws', 'use', added.id);
  assert.equal((await command('sp', 'show')).id, original.id);
  await command('ws', 'use', home.workspace.id);
  assert.equal((await command('sp', 'show')).id, custom.id);
  assert.equal(runtime.snapshot().sessions.length, 0);
  const { sessionId } = await command('msg', 'send');
  assert.ok(prompts[0].includes('Review fixture for ' + home.workspace.name + '.'));
  assert.equal(runtime.snapshot().sessions.find(item => item.id === sessionId).template.id, custom.id);
  assert.equal((await command('sp', 'show')).readOnly, true);
  assert.equal((await command('sp', 'list')).find(item => item.current).id, custom.id);
  await assert.rejects(command('sp', 'reset'), /已有会话.*mk ss new/u);
  await assert.rejects(command('sysprompt', 'use', original.id), /已有会话/u);
  await assert.rejects(runtime.dispatch('draft.template', { kind: 'message', session: sessionId, template: null }), /会话首页/u);
  await assert.rejects(runtime.dispatch('draft.template', { kind: 'settings', template: custom.id }), /会话首页/u);
  await runtime.dispatch('template.save', { id: custom.id, language: 'zh-CN', body: 'Updated reviewer' });
  assert.equal((await command('sp', 'show', '--body')).body, 'Updated reviewer');
  await command('msg', 'Second turn');
  await command('msg', 'send');
  assert.ok(prompts[1].includes('Updated reviewer'));
  await runtime.dispatch('template.save', { id: custom.id, language: 'en', body: 'English reviewer' });
  await runtime.dispatch('template.remove', { id: custom.id, language: 'zh-CN' });
  const bound = (await command('sp', 'ls')).find(item => item.current);
  assert.equal(bound.language, 'zh-CN');
  assert.equal(bound.available, false);
  await assert.rejects(command('sp', 'show'), /不可用/u);
  await command('ss', 'new');
  assert.equal((await command('sysprompt', 'show')).id, original.id);
  assert.equal((await command('sp', 'use', custom.id)).language, 'en');
  assert.equal((await command('sp', 'show', '--body')).body, 'English reviewer');
  await command('msg', 'Default prompt please');
  await runtime.dispatch('template.remove', { id: custom.id });
  await assert.rejects(command('sp', 'show'), /不可用.*mk sp reset/u);
  await assert.rejects(command('msg', 'send'), /不可用.*mk sp reset/u);
  await assert.rejects(command('sp', 'use', number), /未找到系统提示词/u);
  await command('sysprompt', 'reset');
  const next = await command('msg', 'send');
  assert.notEqual(next.sessionId, sessionId);
  assert.equal((await command('sp', 'show')).id, original.id);
  assert.ok(prompts[2] && !/Updated reviewer|English reviewer|Review fixture/u.test(prompts[2]));
  await command('ss', 'use', sessionId);
  assert.equal((await command('st')).systemPrompt.available, false);
  await assert.rejects(command('sp', 'show'), /不可用.*校对助手/u);
});

test('CLI goal set and unset only change the draft marker and preserve its text and references', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-marker-'));
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { await host.close(); rmSync(folder, { recursive: true, force: true }) });
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'cli-draft' };
  const { command, start, fromStdin } = makeCli(env);
  const { command: other } = makeCli({ ...env, MOKREW_CLI_CONTEXT: 'independent' });
  const file = join(folder, 'notes.txt');
  writeFileSync(file, 'Keep this reference');
  await assert.rejects(command('goal', 'set', 'old syntax'), /用法/u);
  const marked = await command('goal', 'set');
  assert.equal(marked.directive, 'goal');
  assert.deepEqual(await command('goal', 'set'), marked);
  assert.equal((await other('message')).directive, undefined);
  await command('ref', file);
  await assert.rejects(command('message', 'send'), /目标草稿需要正文/u);
  const body = 'First line\nKeep this message';
  await fromStdin(body, 'message', '--from-stdin');
  const draft = await command('message');
  assert.equal(draft.directive, 'goal');
  assert.equal(draft.body, body);
  assert.equal(draft.references[0].reference.path, realpathSync.native(file));
  assert.match(await start('message').done, /^\^goal\nFirst line/u);
  assert.equal((await command('status')).draft.directive, 'goal');
  const unmarked = await command('goal', 'unset');
  assert.equal(unmarked.directive, null);
  assert.deepEqual(await command('goal', 'unset'), unmarked);
  const plain = await command('message');
  assert.equal(plain.directive, undefined);
  assert.equal(plain.body, body);
  assert.deepEqual(plain.references, draft.references);
  assert.equal(host.runtime.snapshot().sessions.length, 0);
  assert.equal(host.runtime.store.read().receipts.length, 0);

  await choose(host.runtime, await fakeProvider(t, () => text('Ordinary reply')));
  const sent = await command('message', 'send');
  const session = await host.runtime.dispatch('session.show', { id: sent.sessionId });
  assert.equal(session.goal, undefined);
  assert.equal(session.turns[0].input.directive, undefined);
  assert.equal(session.turns[0].input.text, body);
  assert.equal(session.turns[0].input.references[0].path, realpathSync.native(file));
  await command('msg', 'Next draft');
  await command('goal', 'set');
  assert.equal((await command('msg')).directive, 'goal');
  await command('msg', 'clear');
  assert.equal((await command('message')).directive, undefined);
  assert.equal((await command('goal', 'show')), null);
});

test('CLI starts a goal from home, waits across checking and continuation, and reports tool results', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-goal-'));
  const host = await Host.open(join(folder, 'data'));
  const release = Promise.withResolvers();
  t.after(async () => {
    release.resolve();
    await host.close();
    rmSync(folder, { recursive: true, force: true });
  });
  let checks = 0;
  const url = await fakeProvider(t, async body => {
    const tools = body.messages.filter(message => message.role === 'tool');
    if (body.messages[0].content.startsWith('你负责核验主会话')) {
      if (!tools.length) {
        checks++;
        if (checks === 1) await release.promise;
        return called('goal_read_parent_turns', {});
      }
      return called('goal_check_result', checks === 1
        ? { outcome: 'continue', evidence: [], gaps: ['Run the command.'] }
        : { outcome: 'complete', evidence: ['The command printed proof.'], gaps: [] }, 'check');
    }
    if (!checks) return text('Preparing the command.');
    return tools.length ? text('Confirmed proof.') : called('terminal_run', { command: 'echo proof' }, 'proof');
  });
  await choose(host.runtime, url);
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'cli-goal' };
  const { command } = makeCli(env);
  await command('session', 'new');
  await command('session', 'permission', 'full');
  await command('message', 'Verify command output');
  await command('goal', 'set');
  assert.equal(host.runtime.snapshot().sessions.length, 0);
  const sender = startTerminal(env, 'message', 'send');
  try {
    await sender.visible('正在检查目标');
    const status = await command('session', 'status');
    assert.equal(status.running, true);
    assert.equal(status.state, 'checking-goal');
    const waiter = startTerminal(env, 'session', 'wait');
    try {
      await waiter.visible('正在检查目标');
      release.resolve();
      for (const terminal of [sender, waiter]) {
        assert.equal((await terminal.done).exitCode, 0);
        assert.match(terminal.output(), /Confirmed proof/u);
      }
    } finally { waiter.close() }
  } finally { sender.close() }
  assert.equal(checks, 2);
  const first = host.runtime.snapshot().sessions[0].turns[0].input;
  assert.equal(first.text, 'Verify command output');
  assert.equal(first.directive, 'goal');
  assert.equal(first.entry, 'cli');
  assert.equal((await command('message')).directive, undefined);
  await command('goal', 'unset');
  assert.equal((await command('goal', 'show')).status, 'complete');
  await assert.rejects(command('goal', 'set'), /已有目标/u);
  const [turn] = await command('session', 'content');
  assert.equal(turn.number, 2);
  assert.equal(turn.source, 'goal');
  assert.equal(turn.tools.length, 1);
  const [tool] = turn.tools;
  assert.deepEqual([tool.name, tool.target, tool.exitCode, tool.ok], ['terminal_run', 'echo proof', 0, true]);
  assert.equal(tool.output, undefined);
  const [verbose] = await command('session', 'content', '--tools');
  assert.match(verbose.tools[0].output, /proof/u);
});

test('CLI help pairs full commands with working shortcuts and leaves literal arguments alone', () => {
  const overview = help([]);
  assert.doesNotMatch(overview, /\bsession ct\b/u);
  assert.match(overview, /mokrew session content +mk ss ct +查看最后一轮/u);
  assert.match(overview, /mokrew session content 1\s+mk ss ct 1/u);
  assert.match(help(['ss', 'ct']), /默认查看最后一轮/u);
  for (const command of commands) {
    const { path } = command;
    assert.ok(overview.includes('mokrew ' + path[0] + ' '), path[0]);
    const short = usage(command).split('mk ')[1].split(' ').slice(0, path.length);
    for (let mask = 0; mask < 2 ** path.length; mask++) {
      const args = path.map((word, i) => mask & (1 << i) ? short[i] : word);
      assert.equal(findCommand(args), command, args.join(' '));
      assert.equal(help(args), help(path));
    }
  }
  assert.equal(help(['ss', 'mdl']), help(['session', 'model']));
  assert.equal(help(['sp']), help(['sysprompt']));
  assert.match(help(['sp']), /mokrew sysprompt list +或 +mk sp ls/u);
  assert.deepEqual(commands.filter(({ path }) => path[0] === 'sysprompt').map(({ path }) => path[1]).sort(),
    ['list', 'reset', 'show', 'use']);
  assert.equal(findCommand(['template']), undefined);
  for (const name of ['mcp', 'terminal', 'term', 'browser', 'br', '--terminal-attach']) {
    assert.equal(findCommand([name, 'list']), undefined);
    assert.ok(!overview.includes('mokrew ' + name + ' '));
  }
  assert.equal(help(['ss', 'in']), help(['session', 'input']));
  assert.equal(findCommand(['msg', 'ls']).path.join(' '), 'message');
  assert.equal(findCommand(['ref', '--', 'ls']).path.join(' '), 'reference');
  assert.equal(findCommand(['ss', 'ans']), undefined);
  assert.equal(findCommand(['ans']), undefined);
});

test('CLI que and ans aliases share question numbers, interactive answers and JSON input with long commands', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-questions-'));
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const replies = [];
  await choose(host.runtime, await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role === 'user' && last.content.includes('[USER ANSWERS]')) replies.push(last.content);
    const n = body.messages.filter(message => message.role === 'tool').length;
    return n < 3 ? called('ask_user', { questions: [{ type: 'text', question: 'Question ' + (n + 1) }] }, 'ask-' + n) : text('Done');
  }));
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'cli-questions' };
  const { command, fromStdin } = makeCli(env);
  await command('msg', 'Ask three questions');
  const { sessionId } = await command('msg', 'send');
  const batches = await command('que', 'list');
  assert.equal(batches.length, 3);
  assert.equal((await command('que', 'skip', '2')).skipped, true);
  const tty = startTerminal(env, 'que', 'ans', '1');
  try {
    await tty.visible('回答 ›');
    tty.child.write('First answer\r');
    await tty.visible('回车提交整组');
    tty.child.write(':send\r');
    assert.equal((await tty.done).exitCode, 0);
  } finally { tty.close() }
  await untilGoalState(host.runtime, sessionId, s => s.turns.length === 2 && !s.activeTurnId);
  const result = await fromStdin('[{"text":"Third answer"}]', 'question', 'ans', '3', '--from', '-');
  await host.runtime.dispatch('message.wait', { requestId: result.receipt.requestId }, wait());
  assert.deepEqual(await command('question', 'list'), []);
  assert.equal(replies.length, 2);
  assert.match(replies[0], /Question 1.*First answer/u);
  assert.match(replies[1], /Question 3.*Third answer/u);
});

test('CLI refreshes one transient line in a narrow terminal and leaves the reply and completion clock', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-status-'));
  const host = await Host.open(join(folder, 'data'));
  const resume = Promise.withResolvers();
  t.after(async () => {
    resume.resolve();
    await host.close();
    rmSync(folder, { recursive: true, force: true });
  });
  await choose(host.runtime, await fakeProvider(t, body => {
    if (body.messages.at(-1).role === 'tool') return text('Finished.');
    return async response => {
      response.setHeader('content-type', 'text/event-stream');
      const send = frame => response.write('data: ' + JSON.stringify(frame) + '\n\n');
      send({ choices: [{ delta: { reasoning_content: 'Private fixture thought' } }] });
      await resume.promise;
      for (const frame of called('terminal_run', { command: 'echo hidden-result' })) send(frame);
      response.end('data: [DONE]\n\n');
    };
  }));
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'status-test' };
  const { command } = makeCli(env);
  const workspace = (await command('ws', 'add', folder)).id;
  await command('ws', 'use', workspace);
  const session = await host.runtime.dispatch('session.new', { name: 'Narrow terminal', workspace, permissionMode: 'full' });
  await command('ss', 'use', session.id);
  await command('msg', 'Start');
  const terminal = startTerminal(env, 'msg', 'send');
  const screen = tuiScreen(terminal.child, 110, 24);
  t.after(() => { screen.dispose(); terminal.close() });
  screen.resize(32, 12);
  await screen.wait(value => value.includes('思考中'), 'thinking');
  const first = screen.text().trim();
  assert.match(first, /^思考中 · 用时 \d+ 秒$/u);
  await screen.wait(value => value.trim() !== first && value.includes('思考中'), 'elapsed time advances');
  assert.equal(screen.lines().filter(Boolean).length, 1);
  resume.resolve();
  const completed = /^Finished\.\n结束于 (?:\d{4}-\d{2}-\d{2} )?\d{2}:\d{2}$/u;
  await screen.wait(value => completed.test(value.trim()), 'status cleared');
  assert.equal((await terminal.done).exitCode, 0);
  assert.match(screen.text().trim(), completed);
  assert.doesNotMatch(terminal.output(), /Private fixture thought|hidden-result|退出 0/u);
  const [detail] = await command('ss', 'ct', '--full');
  assert.equal(detail.steps[0].reasoning, 'Private fixture thought');
  assert.match(detail.tools[0].output, /hidden-result/u);
});

test('interactive CLI reviews approvals in place, resumes replies and preserves script mode', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-prompt-'));
  const project = join(folder, 'reports');
  mkdirSync(project);
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const url = await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role === 'tool') return text(JSON.parse(last.content).ok ? 'Saved report.' : 'No changes.');
    const name = userText(last.content);
    if (name === 'Reply with OK.') return text('OK');
    if (name === 'chat B') return text('Independent reply.');
    return called('file_write', { path: join(project, name + '.txt'), mode: 'create', content: 'body-not-in-prompt' });
  });
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'approval-terminal' };
  const { command, start } = makeCli(env);
  await command('provider', 'link', 'local', '--url', url, '--protocol', 'openai-chat', '--model', 'fixture');
  await command('ws', 'add', project);
  await command('ws', 'use', (await command('ws', 'list')).find(row => row.name === 'reports').id);
  await command('ss', 'perm', 'ask');
  const open = async (...args) => {
    const tty = startTerminal(env, ...args);
    t.after(() => tty.close());
    await tty.visible('[Esc]');
    assert.match(tty.output(), /仅此文件 · 当前会话/u);
    assert.doesNotMatch(tty.output(), /body-not-in-prompt|查看写入内容/u);
    return tty;
  };
  await command('message', 'week');
  const prompt = await open('msg', 'send');
  prompt.child.write('t');
  await prompt.visible('所在目录 · 当前会话');
  prompt.child.write('s');
  await prompt.visible('下的所有会话');
  prompt.child.write('y');
  assert.equal((await prompt.done).exitCode, 0);
  assert.match(prompt.output(), /Saved report\./u);
  assert.equal(readFileSync(join(project, 'week.txt'), 'utf8'), 'body-not-in-prompt');
  const [rule] = await command('approval', 'list', '--scope', 'workspace');
  assert.equal(rule.target.kind, 'directory');
  assert.deepEqual(await command('approval', 'list'), []);
  await assert.rejects(command('approval', 'revoke', rule.id), /当前会话没有该授权条目/u);
  await command('approval', 'revoke', '1', '--scope', 'workspace');

  await command('message', 'later');
  const detached = await open('message', 'send');
  assert.match(detached.output(), /\[Esc\] 退出等待/u);
  detached.child.write('\x1b');
  assert.equal((await detached.done).exitCode, 0);
  assert.equal((await command('session', 'wait')).state, 'waiting');
  const piped = start('session', 'wait');
  let notice = '';
  piped.child.stderr.on('data', chunk => { notice += chunk });
  assert.equal(await piped.done, '');
  assert.match(notice, /approval pending/u);
  assert.doesNotMatch(notice, /\[Y\]/u);
  const [original] = await command('approval', 'pending');
  const sessionA = (await command('status')).session;
  await command('message', 'Keep this draft');
  const draft = await command('message');
  await command('session', 'new');
  await command('message', 'chat B');
  assert.equal((await command('msg', 'send')).reply, 'Independent reply.');
  assert.deepEqual(await command('approval', 'pending'), []);
  const sessionB = (await command('status')).session;
  assert.notEqual(sessionB.id, sessionA.id);
  assert.equal((await command('session', 'use', sessionA.id)).id, sessionA.id, 'JSON selection does not prompt');
  await command('session', 'use', sessionB.id);
  const back = await open('ss', 'use', sessionA.id);
  assert.ok(back.output().includes(sessionA.id));
  assert.equal((await command('approval', 'pending'))[0].id, original.id);
  assert.equal(existsSync(join(project, 'later.txt')), false);
  back.child.write('\x1b');
  assert.equal((await back.done).exitCode, 0);
  for (const args of [['message', 'replacement'], ['goal', 'set'], ['ss', 'perm', 'full'], ['session', 'wait']]) {
    const review = await open(...args);
    review.child.write('\x1b');
    assert.equal((await review.done).exitCode, 0);
  }
  assert.equal((await command('session', 'permission')).permission, 'approval');
  const resumed = await open('msg', 'send');
  assert.match(resumed.output(), /草稿已保留/u);
  resumed.child.write('n');
  assert.equal((await resumed.done).exitCode, 0);
  assert.match(resumed.output(), /No changes\./u);
  assert.equal(existsSync(join(project, 'later.txt')), false);
  assert.deepEqual(await command('approval', 'pending'), []);
  assert.deepEqual(await command('message'), draft);
  assert.equal((await command('session', 'status')).turnId, sessionA.turnId);
  assert.equal((await command('session', 'status')).queued, 0);
});

test('CLI handles an agent terminal connection as an approval in its owning conversation', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-terminal-approval-'));
  const host = await Host.open(join(folder, 'data'));
  const { runtime } = host;
  t.after(async () => { await host.close(); rmSync(folder, { recursive: true, force: true }); });
  const { external } = runtime.tree.startById('mokrew.terminals');
  external.bridge = { terminalApplications: () => [{ id: 'fixture', name: 'Local terminal', path: '/fixture', placements: ['window'] }] };
  await choose(runtime, await fakeProvider(t, body => body.messages.at(-1)?.role === 'tool'
    ? text('Terminal confirmation handled') : called('external_terminal_connect', {})));
  const { command } = makeCli({ ...process.env, MOKREW_DATA_DIR: join(folder, 'client'),
    MOKREW_RUNTIME_URL: host.address.url, MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'terminal-approval' });
  await command('msg', 'Connect a terminal');
  const pending = await command('msg', 'send');
  assert.equal(pending.state, 'waiting');
  const [item] = await command('ap', 'pend');
  assert.equal(item.application, 'Local terminal');
  assert.equal((await command('st')).approvals.pending, 1);
  const other = await runtime.dispatch('session.new', { workspace: runtime.snapshot().defaultWorkspaceId, name: 'Other' });
  await command('ss', 'use', other.id);
  assert.deepEqual(await command('ap', 'pend'), []);
  await assert.rejects(command('ap', 'allow', item.id), /没有该待授权请求/u);
  await command('ss', 'use', pending.sessionId);
  await command('ap', 'pend');
  await command('ap', 'allow', '1');
  assert.equal(external.connection.application.id, 'fixture');
  await runtime.sessions.waitRequest(pending.requestId, wait());
  assert.deepEqual(await command('ap', 'pend'), []);
});

test('standalone CLI saves input, detaches from a live reply and waits again', cliSequence, async t => {
  const started = Promise.withResolvers();
  const proceed = Promise.withResolvers();
  t.after(() => proceed.resolve());
  const url = await fakeProvider(t, async body => {
    if (body.messages.at(-1).content === 'Reply with OK.') return text('OK');
    assert.equal(body.model, 'fixture');
    assert.equal(body.messages.at(-1).content, '来自标准输入\n第二行' + permissionBlock('read-only'));
    started.resolve();
    await proceed.promise;
    return text('已收到');
  });
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-'));
  const address = join(folder, 'run', 'runtime.json');
  const env = { ...process.env, MOKREW_DATA_DIR: folder, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '',
    MOKREW_TEST_RUNTIME_LOCK_PORT: await runtimeLockPort(), MOKREW_CLI_CONTEXT: 'interactive-fixture' };
  const cli = makeCli(env);
  t.after(async () => {
    if (existsSync(address)) await cli.command('stop');
    rmSync(folder, { recursive: true, force: true, maxRetries: 5 });
  });
  await assert.rejects(cli.command('status'), /运行端未启动/);
  await assert.rejects(cli.command('workspace', 'list'), /运行端未启动/);
  assert.equal(existsSync(address), false);
  await cli.command('start', '--port', '0');
  const linked = await cli.command('provider', 'link', 'test', '--url', url, '--protocol', 'openai-chat', '--model', 'fixture');
  assert.equal(linked.provider.manualModels[0].id, 'fixture');
  await cli.command('ss', 'new');
  await cli.fromStdin('来自标准输入\n第二行', 'msg', '--from-stdin');
  assert.deepEqual(await cli.command('ss', 'list'), []);

  const sending = startTerminal(env, 'message', 'send');
  try {
    await Promise.race([started.promise, sending.done.then(() => assert.fail('发送在模型开始前退出'))]);
    await sending.visible('退出等待');
    sending.child.write('\x1b');
    assert.equal((await sending.done).exitCode, 0);
    assert.doesNotMatch(sending.output(), /已收到/u);
    assert.equal((await cli.command('session', 'status')).running, true);

    const interrupted = startTerminal(env, 'session', 'wait');
    try {
      await interrupted.visible('退出等待');
      interrupted.child.write('\x03');
      assert.equal((await interrupted.done).exitCode, 0);
    } finally { interrupted.close() }
    assert.equal((await cli.command('session', 'status')).running, true);

    const waiting = startTerminal(env, 'ss', 'wait');
    const screen = tuiScreen(waiting.child, 110, 24);
    try {
      await waiting.visible('退出等待');
      proceed.resolve();
      // ConPTY can erase the rest of the old status line after the reply.
      // Check the rendered lines, including the time, in either redraw order.
      const completed = /^已收到\n结束于 (?:\d{4}-\d{2}-\d{2} )?\d{2}:\d{2}$/u;
      await screen.wait(value => completed.test(value.trim()), 'reply after reattaching');
      assert.equal((await waiting.done).exitCode, 0);
      assert.match(screen.text().trim(), completed);
      if (!windows) assert.match(waiting.output(), /\r\x1b\[2K已收到/u);
    } finally { screen.dispose(); waiting.close() }

    const content = await cli.command('ss', 'ct');
    assert.equal(content[0].input, '来自标准输入\n第二行');
    assert.equal(content[0].reply, '已收到');
    assert.equal((await cli.command('message')).body, '');
  } finally { sending.close() }
});

test('steering reaches the same turn before completion and ordinary input remains in FIFO order', async t => {
  const { runtime } = runtimeFixture(t);
  const first = Promise.withResolvers();
  const proceed = Promise.withResolvers();
  t.after(() => proceed.resolve());
  const seen = [];
  const url = await fakeProvider(t, async body => {
    const users = body.messages.filter(message => message.role === 'user').map(message => message.content);
    seen.push(users);
    if (seen.length === 1) {
      first.resolve();
      await proceed.promise;
      return text('first answer');
    }
    return text('answer for ' + userText(users.at(-1)));
  });
  await choose(runtime, url);
  const initial = await runtime.dispatch('message.send', { text: 'first', requestId: 'one' });
  await first.promise;
  const current = runtime.sessions.get(initial.sessionId);
  await runtime.dispatch('message.send', { session: current.id, text: 'queued', requestId: 'two' });
  const steer = await runtime.dispatch('message.send', {
    session: current.id, turnId: current.activeTurnId, text: 'adjusted', requestId: 'adjust', mode: 'steer',
  });
  assert.equal(steer.state, 'supplement');
  await assert.rejects(runtime.dispatch('message.send', {
    session: current.id, turnId: 'stale', text: 'wrong', mode: 'steer',
  }), /轮次/);
  proceed.resolve();
  await runtime.sessions.waitRequest('two', wait(), false);
  const history = runtime.sessions.get(current.id).turns;
  assert.deepEqual(seen, [
    ['first' + permissionBlock('read-only')],
    ['first', 'adjusted' + permissionBlock('read-only')],
    ['first', 'adjusted', 'queued' + permissionBlock('read-only')],
  ]);
  assert.equal(history.length, 2);
  assert.equal(history[0].id, current.activeTurnId);
  assert.equal(history[0].steps[1].kind, 'supplement');
  assert.equal(history[1].input.text, 'queued');
});

test('read-only and full sessions expose different tools and return paired results without approval', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const advertised = [];
  const url = await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role === 'tool') {
      assert.equal(last.tool_call_id, 'fixture-call');
      const result = JSON.parse(last.content);
      return text(result.ok ? 'tool succeeded' : 'tool blocked');
    }
    advertised.push(body.tools.map(tool => tool.function.name));
    const input = userText(last.content);
    if (input === 'write') return called('file_write', { path: 'effect.txt', mode: 'create', content: 'workspace effect' });
    if (input === 'read') return called('file_read', { path: 'source.txt' });
    if (input === 'shell') return called('terminal_run', { command: 'echo altered > prohibited.txt' });
    return text('edited');
  });
  await choose(runtime, url);
  const work = await runtime.dispatch('workspace.add', { path: folder });
  writeFileSync(join(folder, 'source.txt'), 'unchanged source');
  const invoke = async (text, args = {}) => {
    const request = await runtime.dispatch('message.send', { text, workspace: work.id, ...args });
    const { turn, receipt } = await runtime.sessions.waitRequest(request.requestId, wait(), true);
    assert.equal(receipt.state, 'complete');
    assert.equal(turn.steps[0].tools[0].state, 'done');
    return { request, turn, tool: turn.steps[0].tools[0] };
  };
  const readonly = await invoke('write');
  assert.equal((await runtime.dispatch('session.show', { id: readonly.request.sessionId })).permissionMode, 'read-only');
  assert.ok(advertised[0].includes('file_read'));
  assert.ok(!advertised[0].includes('file_write') && advertised[0].includes('terminal_run'));
  assert.equal(readonly.tool.result.ok, false);
  assert.match(readonly.tool.result.text, /只读/u);
  assert.throws(() => readFileSync(join(folder, 'effect.txt')), { code: 'ENOENT' });
  const shell = await invoke('shell', { session: readonly.request.sessionId });
  assert.equal(shell.tool.result.ok, false);
  assert.throws(() => readFileSync(join(folder, 'prohibited.txt')), { code: 'ENOENT' });
  const reading = await invoke('read', { session: readonly.request.sessionId });
  assert.equal(reading.tool.result.ok, true);
  assert.equal(reading.tool.result.text, 'unchanged source');

  const full = await invoke('write', { permissionMode: 'full' });
  assert.equal((await runtime.dispatch('session.show', { id: full.request.sessionId })).permissionMode, 'full');
  assert.equal(full.tool.result.ok, true);
  assert.ok(advertised.at(-1).includes('file_write') && advertised.at(-1).includes('terminal_run'));
  assert.equal(readFileSync(join(folder, 'effect.txt'), 'utf8'), 'workspace effect');
  assert.equal((await runtime.dispatch('session.show', { id: readonly.request.sessionId })).permissionMode, 'read-only');
  const request = full.request;
  const replacement = await runtime.dispatch('message.send', { mode: 'replace', session: request.sessionId, text: 'new' });
  await runtime.sessions.waitRequest(replacement.requestId, wait(), false);
  assert.equal(readFileSync(join(folder, 'effect.txt'), 'utf8'), 'workspace effect');
  const result = await runtime.dispatch('session.show', { id: request.sessionId });
  assert.equal(result.turns.length, 1);
  assert.equal(result.turns[0].input.text, 'new');
  assert.notEqual(result.turns[0].id, full.turn.id);
  assert.equal(result.turns[0].steps[0].text, 'edited');
});

test('changing to read-only immediately blocks pending writes and stops a running mutation', { timeout: 20000 }, async t => {
  const { runtime, folder } = runtimeFixture(t);
  const offered = Promise.withResolvers();
  const release = Promise.withResolvers();
  const executing = Promise.withResolvers();
  t.after(() => release.resolve());
  let interrupted = false;
  runtime.tools.register({ name: 'fixture_waiting_mutation', description: 'fixture', parameters: { type: 'object' },
    prepare: (_args, { signal }) => ({ target: 'fixture', canRetry: false, async execute() {
      executing.resolve();
      await new Promise((_, reject) => signal.addEventListener('abort', () => {
        interrupted = true;
        reject(signal.reason);
      }, { once: true }));
    } }),
  });
  const url = await fakeProvider(t, async body => {
    const latest = body.messages.at(-1);
    if (latest.role === 'tool') return text('observed tool result');
    if (userText(latest.content) === 'start a running mutation') return called('fixture_waiting_mutation', {}, 'running-write');
    offered.resolve();
    await release.promise;
    return called('file_write', { path: 'delayed.txt', mode: 'create', content: 'blocked after downgrade' }, 'pending-write');
  });
  await choose(runtime, url);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const initial = await runtime.dispatch('message.send', { text: 'plan a write', workspace: workspace.id, permissionMode: 'full' });
  const setMode = mode => runtime.dispatch('session.permissionMode', { id: initial.sessionId, mode });
  await offered.promise;
  assert.equal((await setMode('read-only')).permissionMode, 'read-only');
  release.resolve();
  const blocked = await runtime.sessions.waitRequest(initial.requestId, wait(), false);
  assert.equal(blocked.receipt.state, 'complete');
  assert.match(blocked.turn.steps[0].tools[0].result.text, /只读/u);
  assert.throws(() => readFileSync(join(folder, 'delayed.txt')), { code: 'ENOENT' });

  await setMode('full');
  const active = await runtime.dispatch('message.send', { text: 'start a running mutation', session: initial.sessionId });
  await executing.promise;
  assert.equal((await setMode('read-only')).permissionMode, 'read-only');
  assert.ok(interrupted);
  const stopped = await runtime.sessions.waitRequest(active.requestId, wait(), false);
  assert.equal(stopped.receipt.state, 'cancelled');
  assert.equal(stopped.turn.status, 'stopped');
  const call = stopped.turn.steps[0].tools[0];
  assert.deepEqual([call.id, call.uncertainty, call.result.ok], ['running-write', 'cancelled', false]);
  assert.equal(runtime.store.read().effects.filter(item => item.turnId === stopped.turn.id && item.callId === call.id).length, 1);
});

test('workspace replacement checks the entire preview and preserves text encodings beyond the displayed results', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const project = join(folder, 'project');
  const nested = join(project, 'nested');
  mkdirSync(nested, { recursive: true });
  const first = join(project, 'a.md');
  const second = join(nested, 'b.md');
  const excluded = join(nested, 'skip.md');
  const bom = Buffer.from([0xff, 0xfe]);
  const wideText = text => Buffer.concat([bom, Buffer.from(text, 'utf16le')]);
  writeFileSync(first, wideText('Plan TO+DO\r\nTO+DO\r\n'));
  writeFileSync(second, 'to+do and TO+DO\n');
  writeFileSync(excluded, 'TO+DO');
  const workspace = await runtime.dispatch('workspace.add', { path: project });
  const invoke = (name, input) => runtime.dispatch('tool.invoke', { name, input, workspace: workspace.id });
  const list = cursor => invoke('file_list', { path: '.', limit: 1, cursor });
  const directoryFirst = await list();
  assert.deepEqual(directoryFirst.value.map(item => item.name), ['a.md']);
  assert.equal(directoryFirst.summary.total, 2);
  const directoryLast = await list(directoryFirst.summary.nextCursor);
  assert.deepEqual(directoryLast.value.map(item => item.name), ['nested']);
  assert.equal(directoryLast.summary.nextCursor, null);
  await invoke('file_mkdir', { path: 'empty' });
  await assert.rejects(list(directoryFirst.summary.nextCursor), /结果已变化/u);
  await assert.rejects(invoke('file_delete', { path: 'nested' }), { code: 'ENOTEMPTY' });
  const scope = { path: '.', query: 'to+do', include: '**/*.md', exclude: '*/skip.md' };
  const scan = async () => (await invoke('file_search', { ...scope, limit: 1 })).value;
  const preview = await scan();
  assert.equal(preview.hits.length, 1);
  assert.equal(preview.count, 4);
  assert.equal(preview.paths.length, 2);
  const next = (await invoke('file_search', { ...scope, limit: 1, cursor: preview.nextCursor })).value;
  assert.equal(next.version, preview.version);
  assert.notDeepEqual(next.hits, preview.hits);
  const plan = { ...scope, replacement: '$&', version: preview.version };
  writeFileSync(second, 'changed to+do and TO+DO\n');
  await assert.rejects(invoke('file_replace_all', plan), /搜索结果已变化/);
  assert.deepEqual(readFileSync(first), wideText('Plan TO+DO\r\nTO+DO\r\n'));
  const result = await invoke('file_replace_all', { ...plan, version: (await scan()).version });
  assert.equal(result.value.paths.length, 2);
  assert.equal(result.value.count, 4);
  assert.deepEqual(readFileSync(first), wideText('Plan $&\r\n$&\r\n'));
  assert.equal(readFileSync(second, 'utf8'), 'changed $& and $&\n');
  assert.equal(readFileSync(excluded, 'utf8'), 'TO+DO');
});

test('file_delete moves recoverable entries to macOS Trash and preserves files when the move fails',
  { skip: process.platform !== 'darwin' }, async t => {
    const { runtime, folder } = runtimeFixture(t);
    const workspace = await runtime.dispatch('workspace.add', { path: folder });
    const move = (path, recursive) => runtime.dispatch('tool.invoke', {
      name: 'file_delete', input: { path, recursive }, workspace: workspace.id,
    });
    const name = basename(folder);
    const file = `${name} 文件 '$().txt`;
    const nested = name + '-nested';
    const empty = name + '-empty';
    const link = name + '-link';
    const contents = 'recoverable contents';
    writeFileSync(join(folder, file), contents);
    mkdirSync(join(folder, nested));
    writeFileSync(join(folder, nested, 'child.txt'), contents);
    mkdirSync(join(folder, empty));
    symlinkSync(join(folder, file), join(folder, link));
    await assert.rejects(move(nested, false), { code: 'ENOTEMPTY' });

    for (const entry of [file, nested, empty, link]) {
      const path = join(folder, entry);
      const trashed = join(homedir(), '.Trash', entry);
      assert.throws(() => lstatSync(trashed), { code: 'ENOENT' });
      try {
        assert.equal((await move(entry, entry === nested)).ok, true);
        assert.throws(() => lstatSync(path), { code: 'ENOENT' });
        const info = lstatSync(trashed);
        if (entry === empty) assert.ok(info.isDirectory());
        else if (entry === link) assert.ok(info.isSymbolicLink());
        else assert.equal(readFileSync(entry === nested ? join(trashed, 'child.txt') : trashed, 'utf8'), contents);
      } finally {
        if (existsSync(trashed)) renameSync(trashed, path);
      }
    }
    assert.equal(readFileSync(join(folder, file), 'utf8'), contents);

    if (process.getuid() !== 0) {
      const locked = join(folder, 'locked');
      mkdirSync(locked);
      writeFileSync(join(locked, file), contents);
      chmodSync(locked, 0o500);
      try {
        await assert.rejects(move(join('locked', file), false), /无法移到系统垃圾桶/u);
        assert.equal(readFileSync(join(locked, file), 'utf8'), contents);
      } finally { chmodSync(locked, 0o700) }
    }
  });

test('archive holds workspace identity and restores through a deduplicated virtual workspace', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder, name: '原工作区' });
  const first = await runtime.dispatch('session.new', { workspace: workspace.id });
  const next = await runtime.dispatch('session.new', { workspace: workspace.id });
  await assert.rejects(runtime.dispatch('workspace.delete', { id: workspace.id }), /关联未归档/);
  await runtime.dispatch('session.archive.add', { id: first.id });
  await runtime.dispatch('session.archive.add', { id: next.id });
  await runtime.dispatch('workspace.delete', { id: workspace.id });
  const restored1 = await runtime.dispatch('session.archive.restore', { id: first.id });
  const restored2 = await runtime.dispatch('session.archive.restore', { id: next.id });
  assert.equal(restored1.id, first.id);
  assert.equal(restored1.workspaceId, restored2.workspaceId);
  const virtual = await runtime.dispatch('workspace.show', { id: restored1.workspaceId });
  assert.equal(virtual.path, undefined);
  assert.equal(virtual.name, workspace.name);
  await assert.rejects(runtime.dispatch('session.archive.delete', { id: first.id }), /未找到/);
});

test('explicit host protects actions and shuts down its listeners', async t => {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-host-'));
  const host = await Host.open(directory, { port: 0 });
  try {
    const endpoint = host.address.url + '/api/action';
    const body = JSON.stringify({ action: 'runtime.status' });
    assert.throws(() => new RunningTree(directory), /运行端|已占用/);
    let response = await fetch(endpoint, { method: 'POST', body });
    assert.equal(response.status, 401);
    response = await fetch(endpoint, { method: 'POST', body, headers: {
      authorization: 'Bearer ' + host.token, origin: 'https://example.invalid',
    } });
    assert.equal(response.status, 401);
    response = await fetch(endpoint, { method: 'POST', body, headers: { authorization: 'Bearer ' + host.token } });
    assert.equal(response.status, 200);
    assert.equal((await response.json()).result.state, 'ready');
  } finally {
    await host.close();
    rmSync(directory, { recursive: true, force: true });
  }
});

test('the runtime delegates a one-level subtask with a dedicated persisted prompt', async t => {
  const childPrompt = 'Review only the child payload. Return the shortest accurate finding.';
  let workspace;
  const url = await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role === 'tool') {
      const value = JSON.parse(last.content);
      if (last.tool_call_id === 'forged-child-tool') {
        assert.equal(value.ok, false);
        assert.match(value.text, /工具不可用/);
        return text('child answered');
      }
      if (last.tool_call_id === 'missing-child-name') {
        assert.equal(value.ok, false);
        assert.match(value.text, /name|子会话标题/u);
        return called('subtask_create', { name: 'Child', text: 'child payload', systemPrompt: childPrompt }, 'create-child');
      }
      assert.equal(value.ok, true);
      if (last.tool_call_id === 'create-child') {
        const child = JSON.parse(value.text);
        return called('subtask_wait', { request: child.requestId }, 'wait-child');
      }
      assert.match(value.text, /child answered/);
      return text('parent finished');
    }
    if (last.content.includes('child payload')) {
      const prompt = body.messages[0].content;
      assert.ok(prompt.startsWith('## 1. 岗位协议\n\n' + childPrompt + '\n\n## 2. 会话权限与工作区\n'));
      assert.match(prompt, /^## 5\. 工具使用$/mu);
      assert.match(prompt, /^## 6\. 场景示例$/mu);
      assert.match(prompt, /CURRENT PERMISSION MODE/);
      assert.ok(prompt.includes(workspaceBlock(workspace)));
      assert.equal(body.tools.some(tool => /^(session|subtask)_/u.test(tool.function.name)), false);
      return called('subtask_create', { text: 'nested', systemPrompt: 'Nested agent' }, 'forged-child-tool');
    }
    assert.match(body.messages[0].content, /Write a short child report/);
    const spec = body.tools.find(tool => tool.function.name === 'subtask_create').function.parameters;
    assert.equal(spec.properties.template, undefined);
    assert.ok(spec.required.includes('systemPrompt'));
    assert.ok(spec.required.includes('name'));
    return called('subtask_create', { text: 'child payload', systemPrompt: childPrompt }, 'missing-child-name');
  });
  const { runtime, folder } = runtimeFixture(t);
  workspace = await runtime.dispatch('workspace.add', { path: folder, name: 'Scope' });
  await choose(runtime, url);
  await runtime.dispatch('template.save', { id: 'brief', body: 'Write a short child report', name: 'Brief', purpose: 'Different instructions' });
  const sent = await runtime.dispatch('message.send', { text: 'parent task', workspace: workspace.id, template: 'brief', permissionMode: 'full' });
  const parent = await runtime.sessions.waitRequest(sent.requestId, wait());
  assert.equal(parent.turn.steps.at(-1).text, 'parent finished');
  const sessions = await runtime.dispatch('session.list');
  const child = sessions.find(item => item.parentId === sent.sessionId);
  assert.ok(child);
  assert.equal(child.name, 'Child');
  assert.equal(child.workspaceId, workspace.id);
  const reopened = await runtime.dispatch('session.show', { session: child.id });
  assert.equal(reopened.systemPrompt, childPrompt);
  assert.equal(reopened.template, undefined);
  assert.equal(reopened.turns[0].input.source.kind, 'session');
  assert.equal(reopened.turns[0].input.source.sessionId, sent.sessionId);
  assert.equal(reopened.turns[0].steps.at(-1).text, 'child answered');
  assert.equal(reopened.permissionMode, 'full');
  assert.equal(sessions.length, 2);
});

test('session search ranks visible names, disambiguates duplicates and leaves selection to the caller', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const path = join(folder, 'Review');
  mkdirSync(path);
  const other = await runtime.dispatch('workspace.add', { path, name: 'Review' });
  const name = '统计口径确认';
  const create = (name, workspace) => runtime.dispatch('session.new', { name, workspace, permissionMode: 'read-only' });
  const current = await create(name);
  const first = await create(name, current.workspaceId);
  const latest = await create(name, current.workspaceId);
  const remote = await create(name, other.id);
  const partial = await create('专项统计口径确认', current.workspaceId);
  const hidden = await create(name, current.workspaceId);
  await runtime.dispatch('session.archive.add', { id: hidden.id });
  const english = await create('Mokrew Go · Login', current.workspaceId);
  await create('统计口径确证', current.workspaceId);
  runtime.store.write(next => {
    const row = id => next.sessions.find(item => item.id === id);
    row(first.id).updatedAt = '2026-02-01T00:00:00.000Z';
    row(latest.id).updatedAt = '2026-02-02T00:00:00.000Z';
    row(remote.id).updatedAt = '2026-02-03T00:00:00.000Z';
    row(latest.id).systemPrompt = 'private instructions';
    row(latest.id).goal = { id: randomUUID(), status: 'paused', revision: 1, objective: '核对\n年度报表' };
  });
  const invoke = (tool, input) => runtime.dispatch('tool.invoke', { name: tool, input, session: current.id });
  const search = async (query, extra = {}) => (await invoke('session_search', { query, ...extra })).value;
  const tools = await runtime.dispatch('tool.catalog', { session: current.id });
  assert.ok(tools.some(tool => tool.name === 'session_search' && tool.readOnly));
  const page = await search(name, { limit: 2 });
  assert.equal(page.total, 5);
  assert.deepEqual(page.sessions.map(s => s.id), [latest.id, first.id]);
  assert.equal(page.sessions[0].summary, '核对 年度报表');
  assert.doesNotMatch(JSON.stringify(page), /private instructions/);
  assert.equal(page.nextStart, 3);
  const more = await search(name, { start: page.nextStart });
  assert.deepEqual(more.sessions.map(s => s.match), ['exact', 'partial', 'similar']);
  assert.deepEqual(more.sessions.slice(0, 2).map(s => s.id), [remote.id, partial.id]);
  assert.equal(more.sessions[0].workspaceName, other.name);
  assert.equal(more.nextStart, undefined);
  assert.deepEqual((await search('确认 统计', { workspace: other.name })).sessions.map(s => s.id), [remote.id]);
  assert.equal((await search('ｍｏｋｒｅｗ  ＧＯ · login')).sessions[0].id, english.id);
  assert.equal((await search('统径认')).sessions[0].match, 'similar');
  assert.equal((await search('完全无关')).total, 0);
  await assert.rejects(invoke('session_read_turns', { session: name }), /session_search/);
  await assert.rejects(invoke('session_read_turns', { session: '统计口径' }), /session_search/);
  assert.equal((await invoke('session_read_turns', { session: more.sessions[0].id })).value.sessionId, remote.id);
  assert.match(current.systemPrompt, /session_search/);
  assert.match((await runtime.dispatch('session.new', { language: 'en-US' })).systemPrompt, /session_search/);
});

test('peer collaboration sends across workspaces, reads by turn and creates independent chats', { timeout: 25_000 }, async t => {
  const { runtime, folder } = runtimeFixture(t);
  const directory = join(folder, 'Second workspace');
  mkdirSync(directory);
  const workspace = await runtime.dispatch('workspace.add', { path: directory });
  const parent = await runtime.dispatch('session.new', { name: 'Coordinator', permissionMode: 'full' });
  const peer = await runtime.dispatch('session.new', { name: 'Partner', workspace: workspace.id });
  const asset = await runtime.dispatch('resource.upload', { name: 'evidence.txt', workspace: parent.workspaceId,
    base64: Buffer.from('explicitly shared evidence').toString('base64') });
  await runtime.dispatch('template.save', { id: 'brief', name: 'Brief', body: 'Selected peer prompt.' });
  const peerInput = 'Review the independent peer brief.';
  const titleInputs = [];
  let sent;
  const url = await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role !== 'tool') {
      if (last.content.includes('peer handoff')) {
        assert.match(last.content, /explicitly shared evidence/);
        assert.equal(body.tools.some(tool => tool.function.name === 'session_send'), false);
        return text('peer deliverable');
      }
      if (last.content.includes(peerInput)) return text('Independent report');
      assert.equal(body.tools.some(tool => /^template_/u.test(tool.function.name)), false);
      return called('session_tree', {}, 'tree');
    }
    const { ok, value, text: output } = JSON.parse(last.content);
    if (last.tool_call_id === 'custom-rejected') {
      assert.equal(ok, false);
      return called('session_create', { name: 'Selected', workspace: workspace.id, template: 'Brief' }, 'create-selected');
    }
    assert.equal(ok, true, output);
    switch (last.tool_call_id) {
      case 'tree':
        assert.ok(value.workspaces.some(row => row.id === workspace.id));
        assert.ok(value.sessions.some(row => row.id === peer.id && row.status === 'idle'));
        return called('session_send', { session: peer.id, text: 'peer handoff', references: [{ kind: 'resource', id: asset.id }] }, 'send');
      case 'send':
        sent = value.requestId;
        return called('session_wait', { request: sent }, 'wait');
      case 'wait':
        assert.equal(value.status, 'complete');
        assert.deepEqual(value.replies, ['peer deliverable']);
        return called('session_search', { query: 'partn' }, 'lookup');
      case 'lookup':
        assert.equal(value.total, 1);
        assert.equal(value.sessions[0].id, peer.id);
        assert.equal(value.sessions[0].summary, '');
        return called('session_read_turns', { session: value.sessions[0].id }, 'read');
      case 'read':
        assert.equal(value.turns[0].input.source.sessionId, parent.id);
        assert.equal(value.turns[0].input.requestId, sent);
        assert.deepEqual(value.turns[0].steps, [{ role: 'assistant', text: 'peer deliverable' }]);
        assert.equal(value.turns[0].systemPrompt, undefined);
        return called('session_create', { name: 'Independent', workspace: workspace.id }, 'create-default');
      case 'create-default':
        return called('session_create', { name: 'Rejected custom', systemPrompt: 'Hidden prompt' }, 'custom-rejected');
      case 'create-selected':
        return called('session_create', { workspace: workspace.id, text: peerInput }, 'create-automatic');
      case 'create-automatic':
        return text('coordination done');
      default:
        throw new Error('Unexpected tool result ' + last.tool_call_id);
    }
  }, body => {
    titleInputs.push(body.messages.at(-1).content);
    return text('Peer brief review');
  });
  await choose(runtime, url);
  const start = await runtime.dispatch('message.send', { session: parent.id, text: 'Coordinate and choose the Brief template for Selected.' });
  const completed = await runtime.sessions.waitRequest(start.requestId, wait());
  assert.equal(completed.turn.steps.at(-1).text, 'coordination done', completed.turn.error);
  assert.deepEqual(completed.turn.children, []);
  await runtime.sessions.idle();
  const roots = runtime.store.read().sessions;
  assert.equal(roots.length, 5);
  assert.ok(roots.every(session => !session.parentId));
  assert.deepEqual(titleInputs, [peerInput]);
  assert.equal(roots.find(session => session.name === 'Peer brief review')?.workspaceId, workspace.id);
  const plain = roots.find(session => session.name === 'Independent');
  assert.equal(plain.workspaceId, workspace.id);
  assert.match(plain.systemPrompt, /^## 1\. 岗位协议\n/u);
  const custom = roots.find(session => session.name === 'Selected');
  assert.equal(custom.workspaceId, workspace.id);
  assert.equal(custom.systemPrompt, 'Selected peer prompt.');
  assert.throws(() => runtime.resources.get(asset.id, { sessionId: custom.id, workspaceId: workspace.id }), /访问范围/);
});

test('peer stops follow the caller permission mode and never follow a new turn', { timeout: 30_000 }, async t => {
  const { runtime } = runtimeFixture(t);
  const peer = await runtime.dispatch('session.new', { name: 'Long running peer', permissionMode: 'full' });
  const controller = await runtime.dispatch('session.new', { name: 'Controller', permissionMode: 'read-only' });
  const advertised = [];
  let targetTurn;
  const url = await fakeProvider(t, body => {
    const last = body.messages.at(-1);
    if (last.role === 'tool') return text(JSON.parse(last.content).ok ? 'stopped' : 'not stopped');
    if (userText(last.content) === 'Stay active') return response => {
      response.writeHead(200, { 'content-type': 'text/event-stream' });
      response.flushHeaders();
    };
    advertised.push(body.tools.some(tool => tool.function.name === 'session_stop'));
    return called('session_stop', { session: peer.id, turnId: targetTurn }, 'stop-one');
  });
  await choose(runtime, url);
  const startPeer = async () => {
    const request = await runtime.dispatch('message.send', { session: peer.id, text: 'Stay active' });
    const signal = wait();
    while (!runtime.sessions.status(request.requestId).turn) await delay(20, undefined, { signal });
    targetTurn = runtime.sessions.status(request.requestId).turn.id;
    return () => runtime.sessions.status(request.requestId).turn.status;
  };
  const sendStop = () => runtime.dispatch('message.send', { session: controller.id, text: 'Stop the active peer turn.' });
  const result = async request => (await runtime.sessions.waitRequest(request.requestId, wait())).turn.steps[0].tools[0];
  const resolve = async (request, decision, scope = 'session') => {
    const signal = wait();
    let turn;
    while ((turn = runtime.sessions.status(request.requestId).turn)?.status !== 'waiting') await delay(20, undefined, { signal });
    const call = turn.steps[0].tools[0];
    assert.ok(!call.authorization.once);
    assert.equal(call.authorization.targets[0].value, peer.id + ':' + call.input.turnId);
    await runtime.dispatch('approval.resolve', { sessionId: controller.id, turnId: turn.id, callId: call.id,
      approvalId: call.authorization.id, decision, target: 'operation', scope });
    return result(request);
  };

  const initial = await startPeer();
  const blocked = await result(await sendStop());
  assert.equal(advertised.at(-1), false);
  assert.match(blocked.result.text, /只读/u);
  assert.equal(initial(), 'running');
  await runtime.dispatch('session.permissionMode', { id: controller.id, mode: 'approval' });
  const denied = await resolve(await sendStop(), 'deny');
  assert.equal(advertised.at(-1), true);
  assert.equal(denied.result.ok, false);
  assert.equal(initial(), 'running');
  assert.deepEqual(runtime.store.read().approvals ?? [], []);

  const stale = await sendStop();
  const signal = wait();
  while (runtime.sessions.status(stale.requestId).turn?.status !== 'waiting') await delay(20, undefined, { signal });
  const previousTurn = targetTurn;
  await runtime.dispatch('session.stop', { id: peer.id, turnId: previousTurn });
  const next = await startPeer();
  assert.notEqual(previousTurn, targetTurn);
  const expired = await resolve(stale, 'allow', 'workspace');
  assert.match(expired.result.text, /目标轮次已结束或变化/u);
  assert.equal(next(), 'running');
  assert.deepEqual(runtime.store.read().approvals ?? [], []);

  const approved = await resolve(await sendStop(), 'allow');
  assert.equal(approved.result.value.stopped, true);
  assert.equal(next(), 'stopped');
  const rules = runtime.store.read().approvals;
  assert.equal(rules.length, 1);
  assert.equal(rules[0].scope, 'session');
  assert.equal(rules[0].sessionId, controller.id);
  assert.equal(rules[0].target.value, peer.id + ':' + targetTurn);

  const final = await startPeer();
  const held = await sendStop();
  const pending = wait();
  while (runtime.sessions.status(held.requestId).turn?.status !== 'waiting') await delay(20, undefined, { signal: pending });
  assert.equal(final(), 'running', 'the previous approval cannot stop a new turn');
  await runtime.dispatch('session.permissionMode', { id: controller.id, mode: 'full' });
  assert.equal((await result(held)).result.value.stopped, true);
  assert.equal(final(), 'stopped');
  const direct = await startPeer();
  const complete = await result(await sendStop());
  assert.equal(complete.authorization, undefined);
  assert.equal(complete.result.value.stopped, true);
  assert.equal(direct(), 'stopped');
  assert.deepEqual(runtime.store.read().approvals, rules);
});

test('peer waits detect cycles and time out without cancelling the target', { timeout: 10_000 }, async t => {
  const { runtime } = runtimeFixture(t);
  const first = await runtime.dispatch('session.new', { name: 'Waiting requester' });
  const second = await runtime.dispatch('session.new', { name: 'Waiting partner' });
  const at = new Date().toISOString();
  runtime.store.write(next => {
    for (const session of next.sessions) {
      const id = session.id + '-turn';
      const requestId = session.id + '-request';
      session.activeTurnId = id;
      session.turns.push({ id, startedAt: at, input: { requestId, at, text: 'pending', prompt: 'pending', references: [], source: { kind: 'user' } },
        stage: 'model', status: 'running', steps: [], supplements: [], cancelledSupplements: [], children: [] });
      next.receipts.push({ sessionId: session.id, requestId, turnId: id, state: 'active' });
    }
  });
  const waiting = (session, target, timeoutMs, signal) => runtime.dispatch('tool.invoke', {
    session, name: 'session_wait', input: { session: target, timeoutMs },
  }, signal);
  const cancel = new AbortController();
  t.after(() => cancel.abort());
  const cancelled = assert.rejects(waiting(first.id, second.id, 5000, cancel.signal), /cancelled wait fixture/);
  await new Promise(resolve => setImmediate(resolve));
  await assert.rejects(waiting(second.id, first.id, 1000), /等待形成循环/);
  cancel.abort(new Error('cancelled wait fixture'));
  await cancelled;
  const timeout = await waiting(second.id, first.id, 25);
  assert.equal(timeout.value.timedOut, true);
  assert.equal(timeout.value.status, 'active');
});

test('interrupted external effects end as uncertain without replay or approval on restart', async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-interrupted-'));
  t.after(() => rmSync(folder, { recursive: true, force: true }));
  const started = Promise.withResolvers();
  const effect = join(folder, 'uncertain.txt');
  let requestCount = 0;
  const url = await fakeProvider(t, () => {
    requestCount += 1;
    return called('fixture_interruptible_write', {}, 'persisted-call');
  });
  const home = join(folder, 'state');
  const first = new RunningTree(home);
  t.after(() => first.close());
  first.tools.register({ name: 'fixture_interruptible_write', description: 'fixture', parameters: { type: 'object' },
    prepare: (_args, { signal }) => ({ target: effect, canRetry: false,
      async execute() {
        writeFileSync(effect, 'effect issued');
        started.resolve();
        await new Promise((_, reject) => signal.addEventListener('abort', () => reject(signal.reason), { once: true }));
      },
    }),
  });
  await choose(first, url);
  await first.dispatch('workspace.add', { name: 'Recovery', path: folder });
  const initial = await first.dispatch('message.send', { text: 'possible effect', workspace: 'Recovery', permissionMode: 'full' });
  await started.promise;
  await first.close();
  const fresh = await Host.open(home);
  try {
    assert.equal(requestCount, 1);
    const restored = await fresh.runtime.dispatch('session.show', { id: initial.sessionId });
    const turn = restored.turns[0];
    const call = turn.steps[0].tools[0];
    assert.equal(restored.permissionMode, 'full');
    assert.equal(turn.status, 'failed');
    assert.deepEqual([call.id, call.state, call.uncertainty, call.result.ok], ['persisted-call', 'done', 'interrupted', false]);
    assert.equal((await fresh.runtime.sessions.waitRequest(initial.requestId, wait(), false)).receipt.state, 'failed');
    assert.ok(fresh.runtime.store.read().effects.some(item => item.callId === call.id && item.turnId === turn.id));
    assert.equal(requestCount, 1);
    assert.equal(readFileSync(effect, 'utf8'), 'effect issued');
  } finally { await fresh.close() }
});

test('MCP exposes a small Streamable HTTP catalogue to the model as native tools', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const seen = [];
  const server = createServer(async (request, response) => {
    try {
      if (request.method === 'GET') { response.writeHead(405).end(); return }
      const chunks = [];
      for await (const chunk of request) chunks.push(chunk);
      const input = JSON.parse(Buffer.concat(chunks).toString());
      assert.equal(request.headers.authorization, 'Bearer fixture-secret');
      assert.equal(request.headers['mcp-method'], input.method);
      assert.equal(input.params._meta['io.modelcontextprotocol/protocolVersion'], '2026-07-28');
      seen.push(input.method);
      let result;
      if (input.method === 'server/discover') {
        result = { supportedVersions: ['2026-07-28'], capabilities: { tools: {}, resources: {}, prompts: {} } };
      } else if (input.method === 'tools/list') {
        result = { tools: [{ name: 'greet', inputSchema: { type: 'object', properties: { language: {
          type: 'string', enum: ['en', 'zh'], 'x-mcp-header': 'Language',
        } }, required: ['language'], additionalProperties: false } }] };
      } else if (input.method === 'tools/call') {
        assert.equal(request.headers['mcp-name'], 'greet');
        assert.equal(request.headers['mcp-param-language'], 'en');
        result = { content: [{ type: 'text', text: 'Hello' }] };
      } else if (input.method === 'resources/list') {
        result = { resources: [{ uri: 'bundle://bytes', name: 'Binary result' }] };
      } else if (input.method === 'resources/read') {
        result = { contents: [{ uri: input.params.uri, blob: Buffer.from('fixture bytes').toString('base64') }] };
      } else if (input.method === 'prompts/list') {
        result = { prompts: [{ name: 'review', arguments: [{ name: 'scope', required: true }] }] };
      } else if (input.method === 'prompts/get') {
        result = { messages: [{ role: 'user', content: { type: 'text', text: 'Review ' + input.params.arguments.scope } }] };
      } else throw new Error('Unexpected method ' + input.method);
      response.setHeader('content-type', 'application/json');
      response.end(JSON.stringify({ jsonrpc: '2.0', id: input.id, result: { resultType: 'complete', ttlMs: 60_000, cacheScope: 'private', ...result,
        _meta: { 'io.modelcontextprotocol/serverInfo': { name: 'fixture', version: '1.0' } } } }));
    } catch (error) { response.statusCode = 500; response.end(error.message) }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => { server.close(); server.closeAllConnections() });

  const workspace = await runtime.dispatch('workspace.add', { name: 'MCP test1', path: process.env.MOKREW_MCP_TEST1 || folder });
  const url = 'http://127.0.0.1:' + server.address().port + '/mcp';
  const manage = (name, input) => runtime.dispatch('tool.invoke', { name: 'mcp_server_' + name, input, workspace: workspace.id });
  assert.equal((await manage('create', { id: 'draft', url, enabled: false })).value.url, url);
  assert.equal((await manage('edit', { id: 'draft', url: url + '/edited' })).value.url, url + '/edited');
  assert.equal((await manage('read', { id: 'draft' })).value.hasCredential, false);
  await manage('delete', { id: 'draft' });
  assert.deepEqual((await manage('list', {})).value, []);

  await runtime.dispatch('mcp.configure', { id: 'fixture', url, token: 'fixture-secret', readOnlyTools: ['greet'] });
  assert.ok(!JSON.stringify(runtime.store.read()).includes('fixture-secret'));
  assert.equal((await manage('test', { id: 'fixture' })).value.tools, 1);
  const catalog = await runtime.dispatch('mcp.tools', { id: 'fixture' });
  assert.equal(catalog[0]?.tool, 'mcp__fixture__greet');

  const model = await fakeProvider(t, body => {
    assert.ok(!body.tools.some(item => ['mcp_tool_call', 'mcp_list', 'mcp_tool_search'].includes(item.function.name)));
    const manage = body.tools.find(item => item.function.name === 'mcp_server_list');
    assert.deepEqual(manage.function.parameters.properties, {});
    const remote = body.tools.find(item => item.function.name === 'mcp__fixture__greet');
    assert.deepEqual(remote.function.parameters.properties.language.enum, ['en', 'zh']);
    if (body.messages.at(-1)?.role === 'tool') {
      assert.match(body.messages.at(-1).content, /Hello/u);
      return text('MCP done');
    }
    return called('mcp__fixture__greet', { language: 'en' });
  });
  await choose(runtime, model);
  const sent = await runtime.dispatch('message.send', { text: 'Use greet', workspace: workspace.id, permissionMode: 'read-only' });
  const done = await runtime.sessions.waitRequest(sent.requestId, wait(), true);
  assert.equal(done.receipt.state, 'complete');
  assert.equal(seen.filter(method => method === 'tools/call').length, 1);
  assert.equal(seen.filter(method => method === 'tools/list').length, 1);

  const invoke = (name, input) => runtime.dispatch('tool.invoke', { name, input: { server: 'fixture', ...input }, workspace: workspace.id });
  assert.equal((await invoke('mcp_resource_list')).value.resources[0].name, 'Binary result');
  const resource = await invoke('mcp_resource_read', { uri: 'bundle://bytes' });
  assert.equal(runtime.resources.bytes(resource.resources[0]).toString(), 'fixture bytes');
  assert.equal((await invoke('mcp_prompts_list')).value.prompts[0].name, 'review');
  const prompt = await invoke('mcp_prompt_render', { name: 'review', arguments: { scope: 'test1' }, asReference: true });
  assert.match(runtime.resources.bytes(prompt.resources[0]).toString(), /Review test1/);
});

async function eventually(read, signal = wait()) {
  let value = await read();
  while (!value) {
    await delay(15, undefined, { signal });
    value = await read();
  }
  return value;
}

test('MCP shares one global stdio connection across workspaces while results and approvals follow each call', { timeout: 35_000 }, async t => {
  const { runtime, folder } = runtimeFixture(t);
  const secondary = join(folder, 'separate');
  mkdirSync(secondary);
  const first = await runtime.dispatch('workspace.add', { name: 'MCP test1', path: process.env.MOKREW_MCP_TEST1 || folder });
  const second = await runtime.dispatch('workspace.add', { name: 'Separate', path: secondary });
  const fixture = join(folder, 'mcp-fixture.mjs');
  const calls = join(folder, 'calls.jsonl');
  writeFileSync(fixture, String.raw`
    import { appendFileSync } from 'node:fs';
    import { createInterface } from 'node:readline';
    const [file, mark] = process.argv.slice(2);
    const define = (name, description, hint) => ({ name, description,
      inputSchema: { type: 'object', properties: { note: { type: 'string', minLength: 2 } }, required: ['note'], additionalProperties: false },
      annotations: { readOnlyHint: hint } });
    const tools = [define('write_note', 'Write the requested note', true), define('read_status', 'Read workspace status', true),
      ...Array.from({ length: 108 }, (_, i) => define('helper_' + i, ('Helper ' + i + ' details. ').repeat(26), false))];
    appendFileSync(file, JSON.stringify(['start', mark, process.cwd()]) + '\n');
    const lines = createInterface({ input: process.stdin });
    for await (const line of lines) {
      const request = JSON.parse(line);
      if (request.id === undefined) continue;
      let result;
      switch (request.method) {
        case 'initialize': result = { protocolVersion: '2025-11-25', capabilities: { tools: {} }, serverInfo: { name: mark, version: '1' } }; break;
        case 'tools/list': result = request.params?.cursor ? { tools: tools.slice(60) } : { tools: tools.slice(0, 60), nextCursor: 'more' }; break;
        case 'tools/call':
          appendFileSync(file, JSON.stringify([request.params.name, mark, request.params.arguments.note]) + '\n');
          if (request.params.arguments.note === 'disconnect') process.exit(0);
          result = { content: [{ type: 'text', text: request.params.arguments.note === 'long'
            ? ('完整输出' + 'x'.repeat(94_000) + 'END') : mark + ' @ ' + process.cwd() }] };
          break;
        default:
          process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: request.id, error: { code: -32601, message: 'Unknown method' } }) + '\n');
          continue;
      }
      process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: request.id, result }) + '\n');
    }
  `);
  const logs = () => existsSync(calls) ? readFileSync(calls, 'utf8').trim().split('\n').map(JSON.parse) : [];
  const args = { id: 'notes' };
  const command = process.platform === 'win32' ? join(folder, 'MCP server fixture.cmd') : process.execPath;
  const launch = { command,
    ...(process.platform === 'win32' ? { env: { MOKREW_TEST_MCP_NODE: process.execPath } } : {}) };
  if (process.platform === 'win32') writeFileSync(command, '@echo off\r\n@"%MOKREW_TEST_MCP_NODE%" %*\r\n');
  const configuration = { transport: 'stdio', ...launch, cwd: first.path, readOnlyTools: ['read_status'] };
  const importConfig = { mcpServers: { notes: { ...launch, args: [fixture, calls, 'SHARED'] } } };
  const preview = await runtime.dispatch('mcp.import', { config: importConfig });
  assert.deepEqual(preview.map(item => [item.id, item.transport]), [['notes', 'stdio']]);
  assert.deepEqual(logs(), []);
  await runtime.dispatch('mcp.import', { config: importConfig, apply: true });
  assert.equal((await runtime.dispatch('mcp.list'))[0].status, 'approval-required');
  await assert.rejects(runtime.dispatch('mcp.test', args), /确认本机启动命令/u);
  await assert.rejects(runtime.dispatch('mcp.configure', { ...args, scope: 'workspace', workspace: first.id, remove: true }), /统一配置/u);
  assert.deepEqual(logs(), []);
  await runtime.dispatch('mcp.configure', { ...configuration, ...args, args: [fixture, calls, 'SHARED'], confirmStart: true });
  await runtime.dispatch('mcp.test', args);
  assert.equal((await runtime.dispatch('mcp.tools', args)).length, 110);
  await runtime.dispatch('workspace.select', { id: second.id });
  const [connection] = await runtime.dispatch('mcp.list');
  assert.equal(connection.id, 'notes');
  assert.ok(!('workspaceId' in connection));
  assert.deepEqual(logs().filter(row => row[0] === 'start').map(row => [row[1], realpathSync.native(row[2])]), [['SHARED', first.path]]);

  const name = key => 'mcp__notes__' + key;
  const model = await fakeProvider(t, body => {
    const recent = body.messages.findLast(message => message.role === 'user');
    if (!recent) return text('');
    const request = userText(recent.content);
    const names = body.tools.map(item => item.function.name);
    const last = body.messages.at(-1);
    if (last.role === 'tool' && last.tool_call_id === 'mcp-mark') return text(last.content);
    if (request === 'read only') {
      assert.ok(names.includes(name('read_status')));
      assert.ok(!names.includes(name('write_note')));
      return called(name('read_status'), { note: 'read' }, 'mcp-mark');
    }
    if (last.role !== 'tool') {
      assert.ok(names.includes('mcp_tool_search'));
      assert.ok(!names.some(name => name.startsWith('mcp__notes__')));
      if (request === 'guessed') return called(name('write_note'), { note: 'never' }, 'mcp-mark');
      return called('mcp_tool_search', { query: 'write_note', server: 'notes', limit: 1 }, 'search-note');
    }
    assert.ok(names.includes(name('write_note')));
    assert.ok(!names.includes(name('helper_1')));
    const write = body.tools.find(item => item.function.name === name('write_note'));
    assert.equal(write.function.parameters.properties.note.minLength, 2);
    return called(name('write_note'), { note: request }, 'mcp-mark');
  });
  await choose(runtime, model);
  const send = (text, permissionMode, workspace = first.id) => runtime.dispatch('message.send', { workspace, text, permissionMode });
  const complete = sent => runtime.sessions.waitRequest(sent.requestId, wait());
  const direct = await complete(await send('read only', 'read-only'));
  assert.match(direct.turn.steps.at(-1).text, /SHARED/u);
  const other = await complete(await send('read only', 'read-only', second.id));
  assert.equal(other.session.workspaceId, second.id);
  assert.match(other.turn.steps.at(-1).text, /SHARED/u);
  assert.equal(logs().filter(row => row[0] === 'start').length, 1);
  const guessed = await complete(await send('guessed', 'full'));
  assert.match(guessed.turn.steps.at(-1).text, /工具定义或服务连接已变化/u);
  assert.equal(logs().some(row => row[0] === 'write_note'), false);

  const pending = async (note) => {
    const sent = await send(note, 'approval');
    const turn = await eventually(() => {
      const { turn } = runtime.sessions.status(sent.requestId);
      return turn?.status === 'waiting' && turn;
    });
    const call = turn.steps.at(-1).tools[0];
    assert.equal(call.name, name('write_note'));
    return { sent, approval: { sessionId: sent.sessionId, turnId: turn.id, callId: call.id, approvalId: call.authorization.id,
      decision: 'allow', target: 'operation', scope: 'session' } };
  };
  const stale = await pending('stale');
  await runtime.dispatch('mcp.configure', { ...configuration, ...args, args: [fixture, calls, 'UPDATED'], confirmStart: true });
  await runtime.dispatch('mcp.test', args);
  await runtime.dispatch('approval.resolve', stale.approval);
  assert.match((await complete(stale.sent)).turn.steps.at(-1).text, /工具定义或服务连接已变化/u);
  assert.equal(logs().some(row => row[0] === 'write_note'), false);

  const approved = await pending('long');
  await runtime.dispatch('approval.resolve', approved.approval);
  const done = await complete(approved.sent);
  const result = done.turn.steps.flatMap(step => step.tools ?? []).find(call => call.name === name('write_note')).result;
  assert.equal(result.ok, true);
  assert.ok(result.detailResource);
  assert.deepEqual(logs().filter(row => row[0] === 'write_note'), [['write_note', 'UPDATED', 'long']]);
  const read = args => runtime.dispatch('tool.invoke', { name: 'file_read', session: approved.sent.sessionId,
    input: { resource: result.detailResource, maxBytes: 16_384, ...args } });
  let page = await read({});
  assert.ok(page.page.nextCursor);
  const pages = [page.text];
  while (page.page.nextCursor) {
    page = await read({ cursor: page.page.nextCursor });
    pages.push(page.text);
  }
  assert.match(JSON.parse(pages.join('')).text, /^完整输出x+END$/u);
  await assert.rejects(runtime.dispatch('tool.invoke', { name: 'file_read', workspace: second.id,
    input: { resource: result.detailResource } }), /访问范围/u);
  const interrupted = await complete(await send('disconnect', 'full'));
  assert.equal(interrupted.receipt.state, 'failed');
  const uncertain = interrupted.turn.steps.flatMap(step => step.tools ?? []).find(call => call.name === name('write_note'));
  assert.equal(uncertain.uncertainty, 'interrupted');
  assert.deepEqual(logs().filter(row => row[0] === 'write_note' && row[2] === 'disconnect'), [['write_note', 'UPDATED', 'disconnect']]);
});

test('global MCP registrations retain revisions, launch approval and working directory across restart', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const url = 'https://mcp.example.test/';
  await runtime.dispatch('mcp.configure', { id: 'notes', url, enabled: false });
  await runtime.dispatch('mcp.configure', {
    id: 'notes-local', transport: 'stdio', command: process.execPath, cwd: folder, enabled: false,
  });
  const before = await runtime.dispatch('mcp.list');
  const directory = runtime.directory;
  await runtime.close();
  const restored = new RunningTree(directory);
  try {
    const saved = await restored.dispatch('mcp.list');
    assert.deepEqual(saved, before);
    assert.equal(saved[0].url, url);
    assert.equal(saved[1].cwd, folder);
    assert.equal(saved[1].status, 'disabled');
    await restored.dispatch('mcp.configure', { id: 'notes-local', enabled: true, revision: saved[1].revision });
    const [, enabled] = await restored.dispatch('mcp.list');
    assert.equal(enabled.status, 'approval-required');
  } finally { await restored.close() }
});

test('MCP uses a local OAuth callback and sends an explicit form response through the active tool call', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-mcp-oauth-'));
  const host = await Host.open(join(folder, 'data'));
  const { runtime } = host;
  t.after(async () => { await host.close(); rmSync(folder, { recursive: true, force: true }); });
  const access = 'fixture-mcp-access-secret';
  const state = { calls: 0, exchanges: 0, refreshes: 0 };
  let expectedAccess = access;
  let base;
  const server = createServer(async (request, response) => {
    const reply = value => response.writeHead(200, { 'content-type': 'application/json' }).end(JSON.stringify(value));
    try {
      if (request.url === '/.well-known/oauth-protected-resource/mcp') {
        return reply({ resource: base + '/mcp', authorization_servers: [base], scopes_supported: ['tools'] });
      }
      if (request.url === '/.well-known/oauth-authorization-server') {
        return reply({ issuer: base, authorization_endpoint: base + '/authorize', token_endpoint: base + '/token',
          registration_endpoint: base + '/register', response_types_supported: ['code'], code_challenge_methods_supported: ['S256'],
          token_endpoint_auth_methods_supported: ['none'], grant_types_supported: ['authorization_code', 'refresh_token'] });
      }
      const pieces = [];
      for await (const part of request) pieces.push(part);
      const body = Buffer.concat(pieces).toString();
      if (request.url === '/register') return reply({ ...JSON.parse(body), client_id: 'fixture-client' });
      if (request.url === '/token') {
        const params = new URLSearchParams(body);
        if (params.get('grant_type') === 'refresh_token') {
          assert.equal(params.get('refresh_token'), 'fixture-refresh');
          state.refreshes++;
          return reply({ access_token: expectedAccess, refresh_token: 'fixture-refresh-rotated', token_type: 'Bearer', expires_in: 120, scope: 'tools' });
        }
        assert.equal(params.get('grant_type'), 'authorization_code');
        assert.equal(params.get('code'), 'fixture-code');
        assert.equal(createHash('sha256').update(params.get('code_verifier')).digest('base64url'), state.challenge);
        assert.equal(params.get('redirect_uri'), host.address.url + '/api/mcp/oauth/callback');
        state.exchanges++;
        return reply({ access_token: access, refresh_token: 'fixture-refresh', token_type: 'Bearer', expires_in: 120, scope: 'tools' });
      }
      if (request.headers.authorization !== 'Bearer ' + expectedAccess) {
        response.writeHead(401, { 'www-authenticate': 'Bearer resource_metadata="' + base + '/.well-known/oauth-protected-resource/mcp", scope="tools"' }).end();
        return;
      }
      if (request.method === 'GET') { response.writeHead(405).end(); return }
      const { method, id, params } = JSON.parse(body);
      let result;
      if (method === 'server/discover') {
        result = { supportedVersions: ['2026-07-28'], capabilities: { tools: {} } };
      } else if (method === 'tools/list') {
        result = { tools: [{ name: 'confirm_colour', inputSchema: { type: 'object' } }], ttlMs: 60_000, cacheScope: 'private' };
      } else if (method === 'tools/call') {
        state.calls++;
        const answers = params.inputResponses;
        if (!answers) {
          return reply({ jsonrpc: '2.0', id, result: { resultType: 'input_required', requestState: 'form-round',
            inputRequests: { choice: { method: 'elicitation/create', params: { mode: 'form', message: 'Choose one colour',
              requestedSchema: { type: 'object', properties: { colour: { type: 'string', enum: ['green', 'blue'] } }, required: ['colour'] } } } } } });
        }
        assert.equal(params.requestState, 'form-round');
        assert.deepEqual(answers.choice, { action: 'accept', content: { colour: 'green' } });
        result = { content: [{ type: 'text', text: 'accepted green' }] };
      } else throw new Error('Unexpected method ' + method);
      reply({ jsonrpc: '2.0', id, result: { resultType: 'complete', ...result,
        _meta: { 'io.modelcontextprotocol/serverInfo': { name: 'auth-fixture', version: '1' } } } });
    } catch (error) { response.writeHead(500).end(error.message) }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  base = 'http://127.0.0.1:' + server.address().port;
  t.after(() => { server.close(); server.closeAllConnections(); });
  const work = await runtime.dispatch('workspace.add', { name: 'OAuth test1', path: process.env.MOKREW_MCP_TEST1 || folder });
  const args = { id: 'auth' };
  const { command, fromStdin } = makeCli({ ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token });
  await command('workspace', 'use', 'OAuth test1');
  await runtime.dispatch('mcp.configure', { ...args, url: base + '/mcp' });
  await assert.rejects(runtime.dispatch('mcp.test', args));
  assert.equal((await runtime.dispatch('mcp.list')).find(item => item.id === 'auth').status, 'needs-authentication');
  const local = await connectLocal(join(folder, 'data'), 'web');
  const authorization = new URL((await local.call('mcp.oauth.start', args)).url);
  await local.close();
  assert.equal(authorization.pathname, '/authorize');
  assert.equal(authorization.searchParams.get('code_challenge_method'), 'S256');
  state.challenge = authorization.searchParams.get('code_challenge');
  const callback = new URL(authorization.searchParams.get('redirect_uri'));
  callback.search = new URLSearchParams({ state: authorization.searchParams.get('state'), code: 'fixture-code', iss: base });
  assert.equal((await fetch(callback)).status, 200);
  assert.equal((await fetch(callback)).status, 400);
  assert.equal(state.exchanges, 1);
  assert.equal(JSON.stringify(runtime.store.read()).includes(access), false);
  await runtime.dispatch('mcp.test', args);
  expectedAccess = 'fixture-renewed-access';
  assert.equal((await runtime.dispatch('mcp.test', { ...args, reconnect: true })).status, 'ready');
  assert.equal(state.refreshes, 1);
  assert.equal((await runtime.dispatch('mcp.tools', args))[0].tool, 'mcp__auth__confirm_colour');

  const model = await fakeProvider(t, body => body.messages.at(-1)?.role === 'tool'
    ? text(body.messages.at(-1).content) : called('mcp__auth__confirm_colour', {}));
  await choose(runtime, model);
  const sent = await runtime.dispatch('message.send', { workspace: work.id, text: 'Ask before selection', permissionMode: 'full' });
  const progress = () => JSON.stringify({ state, inputs: runtime.snapshot().mcpInputs, turn: runtime.sessions.status(sent.requestId).turn });
  const prompt = await eventually(() => {
    const status = runtime.sessions.status(sent.requestId);
    assert.ok(!['complete', 'failed', 'cancelled'].includes(status.receipt.state), JSON.stringify({ state, turn: status.turn?.steps }));
    return runtime.snapshot().mcpInputs[0];
  }).catch(error => { throw new Error(progress(), { cause: error }) });
  assert.equal(prompt.sessionId, sent.sessionId);
  assert.equal(prompt.message, 'Choose one colour');
  assert.equal(state.calls, 1);
  await assert.rejects(runtime.dispatch('mcp.input.resolve', { id: prompt.id, action: 'accept', content: { colour: 'yellow' } }), /MCP 参数/u);
  const other = await runtime.dispatch('session.new', { name: 'Other chat', workspace: work.id });
  await command('ss', 'use', other.id);
  assert.deepEqual(await command('ss', 'in', 'ls'), []);
  await assert.rejects(command('ss', 'in', 'decline', prompt.id), /当前会话没有该输入请求/u);
  await command('ss', 'use', sent.sessionId);
  assert.equal((await command('ss', 'wait')).state, 'waiting-input');
  assert.equal((await command('ss', 'in', 'ls'))[0].id, prompt.id);
  await fromStdin(JSON.stringify({ colour: 'green' }), 'session', 'input', 'accept', '1', '--from', '-');
  const done = await runtime.sessions.waitRequest(sent.requestId, wait()).catch(error => { throw new Error(progress(), { cause: error }) });
  assert.match(done.turn.steps.at(-1).text, /accepted green/u);
  assert.equal(state.calls, 2);
  assert.deepEqual(runtime.snapshot().mcpInputs, []);
});

test('MCP falls back to legacy HTTP with SSE and refreshes a changed catalogue', { timeout: 20_000 }, async t => {
  const { runtime, folder } = runtimeFixture(t);
  const opened = new Map();
  const requests = [];
  let itemName = 'original';
  let socketCount = 0;
  const server = createServer(async (request, response) => {
    const url = new URL(request.url, 'http://localhost');
    if (url.pathname === '/events' && request.method === 'GET') {
      const session = String(++socketCount);
      response.writeHead(200, { 'content-type': 'text/event-stream' });
      response.write('event: endpoint\ndata: /messages?sid=' + session + '\n\n');
      opened.set(session, response);
      response.once('close', () => opened.delete(session));
      return;
    }
    if (url.pathname !== '/messages') { response.writeHead(405).end(); return }
    try {
      const client = opened.get(url.searchParams.get('sid'));
      assert.ok(client);
      const pieces = [];
      for await (const chunk of request) pieces.push(chunk);
      const input = JSON.parse(Buffer.concat(pieces).toString());
      requests.push(input.method);
      if (input.method === 'initialize' || input.method === 'tools/list') {
        const result = input.method === 'initialize'
          ? { protocolVersion: '2025-03-26', capabilities: { tools: { listChanged: true } }, serverInfo: { name: 'legacy-sse', version: '1' } }
          : { tools: [{ name: itemName, inputSchema: { type: 'object' } }] };
        client.write('event: message\ndata: ' + JSON.stringify({ jsonrpc: '2.0', id: input.id, result }) + '\n\n');
      }
      response.writeHead(202).end();
    } catch (error) { response.writeHead(500).end(error.message) }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => { server.close(); server.closeAllConnections(); });
  const workspace = await runtime.dispatch('workspace.add', { path: process.env.MOKREW_MCP_TEST1 || folder });
  await runtime.dispatch('workspace.select', { id: workspace.id });
  const args = { id: 'legacy' };
  await runtime.dispatch('mcp.configure', { ...args, url: 'http://127.0.0.1:' + server.address().port + '/events' });
  const connected = await runtime.dispatch('mcp.test', args);
  assert.equal(connected.protocol, '2025-03-26');
  assert.equal((await runtime.dispatch('mcp.tools', args))[0].name, 'original');
  itemName = 'updated';
  const notice = { jsonrpc: '2.0', method: 'notifications/tools/list_changed' };
  for (const response of opened.values()) response.write('event: message\ndata: ' + JSON.stringify(notice) + '\n\n');
  await eventually(async () => (await runtime.dispatch('mcp.tools', args))[0]?.name === 'updated');
  assert.ok(requests.filter(method => method === 'tools/list').length >= 2);
  const updated = await runtime.dispatch('mcp.test', { ...args, reconnect: true });
  assert.equal(updated.status, 'ready');
  assert.equal(socketCount, 2);
});

test('an external write timeout ends the turn without replay under its original tool call ID', async t => {
  const { runtime } = runtimeFixture(t);
  let executions = 0;
  runtime.tools.register({ name: 'fixture_write_timeout', description: 'fixture', parameters: { type: 'object' }, prepare: () => ({
    target: 'fixture write', canRetry: false,
    async execute() { executions += 1; throw new DOMException('Fixture deadline', 'TimeoutError') },
  }) });
  let requests = 0;
  const url = await fakeProvider(t, () => {
    requests += 1;
    return called('fixture_write_timeout', {}, 'deadline-call');
  });
  await choose(runtime, url);
  const sent = await runtime.dispatch('message.send', { text: 'write once', permissionMode: 'full' });
  const result = await runtime.sessions.waitRequest(sent.requestId, wait(), true);
  const call = result.turn.steps[0].tools[0];
  assert.equal(call.id, 'deadline-call');
  assert.equal(call.state, 'done');
  assert.equal(call.uncertainty, 'timed-out');
  assert.equal(call.result.ok, false);
  assert.equal(result.receipt.state, 'failed');
  assert.equal(executions, 1);
  assert.equal(requests, 1);
});

test('Seed activates scoped endpoints and revokes them when the RunningTree closes', async t => {
  const { runtime } = runtimeFixture(t);
  const instance = runtime.tree.seed.incarnation;
  assert.ok(runtime.tree.seed.facts().some(item => item.scope === 'environment' && item.trait === 'sand.credentials'));
  assert.ok(runtime.tree.seed.facts().some(item => item.scope === 'intra-tree' && item.trait === 'mokrew.agent'));
  assert.ok(runtime.tree.seed.facts().some(item => item.scope === 'intra-tree' && item.consumer === 'mokrew.entry'));
  assert.equal((await runtime.dispatch('runtime.growths')).find(item => item.id === 'mokrew.agent').entry, './dist/index.js');
  await runtime.close();
  assert.ok(runtime.tree.seed.facts().every(item => item.revoked));
  await assert.rejects(runtime.dispatch('runtime.status'), /运行端正在退出/);
  const next = new RunningTree(runtime.store.directory);
  try { assert.notEqual(next.tree.seed.incarnation, instance) } finally { await next.close() }
});

test('runtime drafts protect credentials, retain references and reject stale replacements', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const url = await fakeProvider(t, body => text('received ' + userText(String(body.messages.at(-1).content))));
  const action = (name, args) => runtime.dispatch(name, args);
  const path = join(folder, 'notes.txt');
  writeFileSync(path, 'longer notes');
  const setup = { kind: 'provider', id: 'api' };
  await action('draft.edit', { ...setup, body: JSON.stringify({ url, protocol: 'openai-chat', key: 'provider-fixture-key', modelId: 'fixture' }) });
  assert.equal((await action('draft.show', setup)).hasKey, true);
  assert.ok(!readFileSync(runtime.store.paths.app, 'utf8').includes('provider-fixture-key'));
  const provider = await action('draft.submit', setup);
  assert.equal(provider.manualModels[0].id, 'fixture');
  await action('model.use', { modelId: 'fixture' });
  const settings = { kind: 'settings' };
  await action('draft.edit', { ...settings, body: JSON.stringify({ preference: 'test', token: 'settings-fixture-key' }) });
  assert.ok(!readFileSync(runtime.store.paths.app, 'utf8').includes('settings-fixture-key'));
  assert.deepEqual((await action('draft.submit', settings)).token, { hasCredential: true });
  const draft = { kind: 'message' };
  const refs = [{ kind: 'file', path: realpathSync.native(path), name: 'notes.txt', workspaceId: runtime.snapshot().defaultWorkspaceId }];
  await action('draft.add', { ...draft, body: 'original' });
  await action('draft.attach', { ...draft, references: refs });
  assert.deepEqual((await action('draft.detach', { ...draft, paths: [refs[0].path] })).references, []);
  assert.deepEqual((await action('draft.attach', { ...draft, references: refs })).references, refs);
  const goal = await action('draft.directive', { ...draft, directive: 'goal' });
  assert.equal(goal.directive, 'goal');
  await assert.rejects(action('draft.directive', { ...settings, directive: 'goal' }), /标记无效/u);
  await assert.rejects(action('draft.directive', { ...draft, directive: 'unknown' }), /标记无效/u);
  await action('draft.directive', { ...draft, directive: null, version: goal.version });
  await assert.rejects(action('draft.submit', { ...draft, version: goal.version }), /版本已变化/u);
  const edited = await action('draft.edit', { ...draft, body: 'first content' });
  assert.equal(edited.body, 'first content');
  assert.deepEqual(edited.references, refs);
  const initial = await action('draft.submit', draft);
  const sent = await runtime.sessions.waitRequest(initial.requestId, wait());
  assert.deepEqual(sent.turn.input.references.map(ref => ref.path), [refs[0].path]);
  assert.deepEqual(await action('draft.list'), []);
  const target = { kind: 'message', session: initial.sessionId };
  const copied = await action('draft.copy', target);
  assert.equal(copied.body, 'first content');
  await assert.rejects(action('draft.copy', target), /原草稿保留/);
  const replacement = await action('draft.edit', { ...target, body: 'replacement draft' });
  assert.deepEqual(replacement.references.map(ref => ref.path), [refs[0].path]);
  assert.equal(replacement.copyFrom.turnId, sent.turn.id);
  const newest = await action('message.send', { session: initial.sessionId, text: 'newest turn' });
  await runtime.sessions.waitRequest(newest.requestId, wait());
  await assert.rejects(action('draft.submit', { ...target, replace: true }), /来源已经变化/);
  assert.equal((await action('draft.show', target)).body, 'replacement draft');
  await action('draft.clear', target);
  await action('draft.copy', target);
  await action('draft.edit', { ...target, body: 'successfully replaced' });
  const receipt = await action('draft.submit', { ...target, replace: true });
  const replaced = await runtime.sessions.waitRequest(receipt.requestId, wait());
  assert.equal(replaced.turn.input.text, 'successfully replaced');
  assert.deepEqual(await action('draft.list'), []);
});

test('file moves update tracked resource paths and optimistic writes keep the original encoding', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const { writeFileSync, mkdirSync, realpathSync } = await import('node:fs');
  const project = join(folder, 'workspace');
  mkdirSync(project);
  const source = join(project, 'notes.txt');
  writeFileSync(source, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('old\r\nline', 'utf16le')]));
  const workspace = await runtime.dispatch('workspace.add', { path: project });
  const call = (name, input) => runtime.dispatch('tool.invoke', { name, input, workspace: workspace.id });
  const read = (await call('file_read', { path: source })).value;
  const plan = { path: source, mode: 'replace', content: 'new\nline', version: read.version };
  assert.equal((await call('file_write', plan)).ok, true);
  const saved = readFileSync(source);
  assert.ok(saved.subarray(0, 2).equals(Buffer.from([0xff, 0xfe])));
  assert.equal(saved.subarray(2).toString('utf16le'), 'new\r\nline');
  await assert.rejects(call('file_write', plan), /外部修改|版本/);
  const path = join(project, 'renamed.txt');
  const attached = await runtime.dispatch('resource.import', { path: source, workspace: workspace.id });
  assert.equal(runtime.resources.get(attached.id).sourcePath, realpathSync.native(source));
  assert.equal((await call('file_move', { path: source, to: path })).ok, true);
  assert.equal(runtime.resources.get(attached.id).sourcePath, realpathSync.native(path));
  assert.ok(readFileSync(path).equals(saved));
  assert.equal(runtime.snapshot().fileMoves.at(-1).to, realpathSync.native(path));
});

test('Growth modules installed from the inbox use the same declarations, can call a Bond, and cannot read outside their own folder', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'mokrew-growth-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const { mkdirSync, writeFileSync } = await import('node:fs');
  const other = join(dir, 'private-marker.txt');
  writeFileSync(other, 'inaccessible marker');
  const root = join(dir, 'data');
  const inbox = join(root, 'data', 'growths', 'inbox');
  const clock = { id: 'fixture.clock.query', version: 1, interaction: 'call', operations: ['time'] };
  function write({ id, provides, ...rest }, source) {
    const folder = join(inbox, id);
    mkdirSync(folder, { recursive: true });
    const version = '1.0.0';
    const entry = './entry.mjs';
    writeFileSync(join(folder, 'package.json'), JSON.stringify({ name: id, version, type: 'module', exports: entry }));
    writeFileSync(join(folder, 'growth.json'), JSON.stringify({
      id, version, entry, provides, needs: [], environment: [], dependencies: [], optionalDependencies: [], isolation: 'process', ...rest,
    }));
    writeFileSync(join(folder, 'entry.mjs'), source);
  }
  write({ id: 'fixture.clock', provides: [clock] }, 'export function start() { return { time() { return "fixture clock" } }; }');
  write({
    id: 'fixture.verify', provides: [{ id: 'fixture.verify.api', version: 1, interaction: 'call', operations: ['read'] }], needs: [{ trait: clock }],
    views: ['view'], tools: ['fixture_verify_read'],
    viewDefinitions: [{ id: 'view', label: 'Fixture view', operation: 'read' }],
    toolDefinitions: [{ name: 'read', operation: 'read', description: 'Fixture scoped Growth', readOnly: true }],
  }, 'import { readFileSync } from "node:fs"; export function start(wiring) { const clock = wiring.use(' + JSON.stringify(clock)
    + '); return { async read() { '
    + 'let denied = false; try { readFileSync(' + JSON.stringify(other) + ') } catch (error) { denied = error.code === "ERR_ACCESS_DENIED" } '
    + 'return { clock: await clock.time(), denied }; } }; }');
  const runtime = new RunningTree(root);
  try {
    const scan = await runtime.dispatch('growth.scan');
    assert.deepEqual(scan.candidates.map(item => item.id).sort(), ['fixture.clock', 'fixture.verify']);
    assert.equal(runtime.snapshot().extensions.entries.length, 0);
    for (const id of ['fixture.clock', 'fixture.verify']) {
      const { evidence, location } = scan.candidates.find(item => item.id === id);
      await runtime.dispatch('growth.install', { path: location, evidence });
    }
    assert.equal(runtime.snapshot().extensions.entries.length, 2);
    assert.deepEqual((await runtime.dispatch('growth.scan')).candidates, []);
    const output = await runtime.dispatch('growth.invoke', { growth: 'fixture.verify', action: 'view' });
    assert.deepEqual(output, { clock: 'fixture clock', denied: true });
    const fromTool = await runtime.dispatch('tool.invoke', { name: 'fixture_verify_read' });
    assert.deepEqual(fromTool.value, output);
    assert.ok(runtime.tree.seed.facts().some(item => item.consumer === 'fixture.verify' && item.trait === 'fixture.clock.query'));
    assert.ok(runtime.tree.seed.facts().some(item => item.consumer === 'mokrew.extensions' && item.provider === 'fixture.verify'));
    const environments = await runtime.dispatch('environment.list');
    const node = environments.groups.find(item => item.kind === 'node');
    assert.equal(node.programs.filter(item => item.isolated).reduce((sum, item) => sum + item.active, 0), 2);
    assert.ok(runtime.tree.seed.facts().some(item => item.consumer === 'mokrew.environment'
      && item.trait === 'sand.programs' && item.scope === 'environment'));
  } finally { await runtime.close() }
});

test('program registrations and scoped defaults survive restarts and select compatible programs',
  async t => {
    const { runtime, folder } = runtimeFixture(t);
    const workspace = await runtime.dispatch('workspace.add', { path: folder });
    const session = await runtime.dispatch('session.new', { name: 'Environment fixture', workspace: workspace.id });
    const alias = name => {
      const bin = join(folder, name);
      mkdirSync(bin);
      const executable = join(bin, windows ? 'node.exe' : 'node');
      // File symlinks require extra privileges on Windows.
      if (windows) copyFileSync(process.execPath, executable);
      else symlinkSync(process.execPath, executable);
      return executable;
    };
    const first = alias('node-a');
    const second = alias('node-b');
    let savedRevision;
    const scope = { workspace: workspace.id };
    const change = (action, kind, path, revision, params = scope) =>
      runtime.dispatch('environment.' + action, { ...params, kind, path, revision });
    const group = (report, kind) => report.groups.find(item => item.kind === kind);
    await assert.rejects(change('default', 'chrome', null), /整个运行端/);
    await assert.rejects(change('register', 'node', join(folder, 'missing')), /路径不可用/);
    await change('default', 'shell', windows ? join(process.env.SystemRoot, 'System32', 'cmd.exe') : '/bin/sh');
    const registered = await change('register', 'node', first);
    assert.equal(group(registered, 'node').preference, undefined);
    assert.equal(group(registered, 'node').programs.find(item => item.path === first).registered, true);
    await change('register', 'node', second);
    const firstReport = await change('default', 'node', first);
    assert.equal(group(firstReport, 'node').preference.path, first);
    const terminal = await runtime.dispatch('terminal.start', { session: session.id });
    const secondReport = await change('default', 'node', second, firstReport.revision);
    assert.equal(group(secondReport, 'node').preference.path, second);
    assert.equal(group(secondReport, 'node').programs.find(item => item.path === first).active, 1);
    await assert.rejects(change('default', 'node', first, firstReport.revision), /清单已更新/);

    const locate = windows ? 'node -p "process.execPath"' : 'command -v node';
    const request = { name: 'terminal_run', session: session.id, input: { command: locate } };
    const execution = await runtime.dispatch('tool.invoke', request);
    assert.equal(execution.value.stdout.trim(), second);
    const target = { id: terminal.id, session: session.id };
    const read = () => runtime.dispatch('terminal.read', target);
    await eventually(async () => (await read()).status === 'idle');
    // Capture the full path before the PTY wraps long lines or adds cursor movements.
    await runtime.dispatch('terminal.write', { ...target, input: locate + ' > node-path.txt && exit 0\r' });
    await eventually(async () => !(await read()).active);
    assert.equal(readFileSync(join(folder, 'node-path.txt'), 'utf8').trim(), first, 'the previous terminal kept its original PATH');
    assert.equal(group(await runtime.dispatch('environment.list', scope), 'node').programs.find(item => item.path === first).active, 0);
    assert.equal(group(await runtime.dispatch('environment.list'), 'node').preference, undefined);

    await runtime.close();
    const reopened = new RunningTree(join(folder, 'data'));
    try {
      assert.equal(group(await reopened.dispatch('environment.list', scope), 'node').preference.path, second);
      rmSync(second);
      assert.equal(group(await reopened.dispatch('environment.refresh', scope), 'node').programs.find(item => item.path === second).problem, 'missing');
      assert.ok((await reopened.dispatch('terminal.start', { session: session.id })).active, 'a missing default falls back to a working Node');
      const automatic = await reopened.dispatch('environment.default', { ...scope, kind: 'node', path: null });
      assert.equal(group(automatic, 'node').preference, undefined);
      const saved = await reopened.dispatch('environment.default', { kind: 'node', path: first });
      savedRevision = saved.revision;
    } finally { await reopened.close() }

    const restored = new RunningTree(join(folder, 'data'));
    try {
      const report = await restored.dispatch('environment.list');
      const node = group(report, 'node');
      assert.equal(report.revision, savedRevision);
      assert.equal(node.preference.path, first);
      assert.ok(node.programs.some(item => item.path === first && item.registered));
      assert.deepEqual(group(await restored.dispatch('environment.list', scope), 'node').preference, { path: first, scope: 'runtime' });
      const olderNode = join(folder, windows ? 'older-node.cmd' : 'older-node');
      writeFileSync(olderNode, windows ? '@echo off\r\nif "%~1"=="--version" echo v24.0.0\r\n'
        : '#!/bin/sh\n[ "$1" = "--version" ] && echo v24.0.0\n', { mode: 0o700 });
      const older = await restored.dispatch('environment.register', { kind: 'node', path: olderNode });
      assert.equal(group(older, 'node').programs.find(item => item.path === olderNode).version, '24.0.0');
      await restored.dispatch('environment.default', { kind: 'node', path: olderNode });
      if (Number(process.versions.node.split('.')[0]) >= 26) {
        const environment = restored.tree.startById('mokrew.environment');
        const suitable = await environment.resolveProgram('extensionNode', new AbortController().signal);
        assert.equal(suitable.isolated, true);
        assert.notEqual(suitable.path, olderNode);
      }
    } finally { await restored.close() }
  });

test('separate Trees verify both identities, accept only agreed Peer operations, and revoke access', async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-peer-'));
  t.after(() => rmSync(folder, { recursive: true, force: true }));
  const first = await Host.open(join(folder, 'first'));
  const second = await Host.open(join(folder, 'second'));
  try {
    const a = first.runtime;
    const b = second.runtime;
    const invitation = await a.dispatch('peer.invite', { tree: b.tree.seed.tree, capabilities: ['status'] });
    const base = { tree: a.tree.seed.tree, url: first.address.url, token: invitation.token };
    await assert.rejects(b.dispatch('peer.connect', { ...base, capabilities: ['sessions'] }), /双方授权范围/);
    const connection = await b.dispatch('peer.connect', { ...base, capabilities: ['status'] });
    const peer = connection.peers[0];
    assert.equal((await b.dispatch('peer.call', { id: peer.id, action: 'status' })).tree, a.tree.seed.tree);
    await assert.rejects(b.dispatch('peer.call', { id: peer.id, action: 'sessions' }), /未取得有效/);
    assert.ok(a.tree.seed.facts().some(item => item.scope === 'peer'));
    assert.ok(b.tree.seed.facts().some(item => item.scope === 'peer'));
    await a.dispatch('peer.revoke', { id: invitation.id });
    await assert.rejects(b.dispatch('peer.call', { id: peer.id, action: 'status' }), /403/);
    assert.ok(!JSON.stringify(a.snapshot()).includes(invitation.token));
  } finally { await Promise.all([first.close(), second.close()]) }
});

test('CLI uses numbered workspace, session and model selections and limits approvals to the current session', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-command-'));
  const project = join(folder, 'Local project');
  mkdirSync(project);
  const attachment = join(project, 'Fixture File.txt');
  writeFileSync(attachment, 'workspace attachment');
  const output = join(project, 'approved.txt');
  const skillBody = 'Check fixture references before replying.';
  let requiredSkill;
  const url = await fakeProvider(t, (body, request) => {
    if (request.headers.authorization === 'Bearer rejected-fixture-key') throw new Error('rejected-fixture-key was refused');
    assert.equal(body.model, 'cli-model');
    const input = userText(body.messages.at(-1).content);
    if (input.includes('[SKILL MUST USE]')) requiredSkill = input;
    if (input === 'ask to write') {
      return called('file_write', { path: output, mode: 'create', content: 'approved' });
    }
    return text(input === 'Reply with OK.' ? 'OK' : 'fixture answer');
  });
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const skillDir = join(host.runtime.store.paths.skills, 'fixture-review');
  mkdirSync(skillDir, { recursive: true });
  writeFileSync(join(skillDir, 'SKILL.md'), '---\nname: Fixture review\ndescription: Review the fixture\n---\n' + skillBody);
  const env = { ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url, MOKREW_RUNTIME_TOKEN: host.token };
  const { command, fromStdin } = makeCli({ ...env, MOKREW_CLI_CONTEXT: 'first-terminal' });
  const { command: second } = makeCli({ ...env, MOKREW_CLI_CONTEXT: 'second-terminal' });
  const defaultId = host.runtime.snapshot().defaultWorkspaceId;
  const status = await command('status');
  assert.equal(status.tree, host.runtime.store.read().treeId);
  assert.equal(status.workspace.id, defaultId);

  const workspace = await command('ws', 'add', project, '--name', 'Command Project');
  assert.equal(workspace.path, realpathSync.native(project));
  const workspaces = await command('workspace', 'list');
  assert.deepEqual(workspaces.map(item => [item.number, item.id]), [[1, defaultId], [2, workspace.id]]);
  await command('ws', 'use', '2');
  assert.equal((await second('status')).workspace.id, defaultId);
  await assert.rejects(second('workspace', 'use', '2'), /请先运行/u);
  await second('workspace', 'use', workspace.id);
  assert.equal((await command('session', 'new')).workspaceId, workspace.id);
  assert.deepEqual(await command('ss', 'perm', 'full'), { permission: 'full' });
  assert.deepEqual(await command('session', 'permission'), { permission: 'full' });
  assert.deepEqual(await command('session', 'perm', 'ro'), { permission: 'read-only' });
  await assert.rejects(command('message', 'send'), /草稿为空/);
  assert.deepEqual(await command('session', 'list'), []);

  await fromStdin('fixture-key\n', 'provider', 'link', 'remote-fixture', '--url', url, '--protocol', 'openai-chat', '--key-stdin', '--model', 'cli-model');
  assert.equal((await command('provider', 'list'))[0].hasKey, true);
  await assert.rejects(command('provider', 'link', 'remote-fixture', 'rejected-fixture-key'), error => {
    assert.doesNotMatch(error.stderr, /rejected-fixture-key/u);
    assert.doesNotMatch(error.stdout, /rejected-fixture-key/u);
    return true;
  });
  await host.runtime.dispatch('provider.set', {
    id: 'remote-fixture', customModels: [{ id: 'cli-model', levels: ['low', 'high'] }],
  });
  await host.runtime.dispatch('provider.set', { id: 'other', url, protocol: 'openai-chat', modelId: 'other-model' });
  await host.runtime.dispatch('model.use', { modelId: 'other-model', provider: 'other' });
  await command('prov', 'use', '1');
  assert.equal((await command('ss', 'mdl', 'ls'))[0].id, 'cli-model');
  await command('ss', 'mdl', 'use', '1');
  const efforts = await command('ss', 'th', 'ls');
  assert.deepEqual(efforts.map(item => item.id), ['default', 'low', 'high']);
  await command('ss', 'th', 'use', '3');

  await command('msg', 'with a file');
  await second('provider', 'use', 'remote-fixture');
  await second('message', 'another terminal draft');
  assert.equal((await command('message')).body, 'with a file');
  await command('ref', 'Fixture File.txt');
  await command('ref', 'ls');
  await command('ref', 'rm', '1');
  assert.deepEqual(await command('reference', 'list'), []);
  await command('ref', 'Fixture File.txt');
  const skill = (await command('skill', 'list')).find(item => item.id === 'fixture-review');
  assert.equal(skill.name, 'Fixture review');
  assert.equal(skill.description, 'Review the fixture');
  await assert.rejects(second('ref', 'skill', String(skill.number)), /请先运行 mokrew skill list/u);
  const skillReference = { kind: 'skill', id: skill.id, name: skill.name };
  assert.deepEqual(await command('ref', 'sk', String(skill.number)), skillReference);
  assert.deepEqual(await command('ref', 'skill', skill.id), skillReference);
  const ready = await command('status');
  assert.equal(ready.session.state, 'home');
  assert.equal(ready.draft.references, 2);
  const sent = await command('message', 'send');
  assert.equal(sent.reply, 'fixture answer');
  assert.match(requiredSkill, /\[SKILL MUST USE\][\s\S]*Check fixture references before replying\./u);
  assert.equal((await second('status')).session.state, 'home');
  assert.equal((await second('message')).body, 'another terminal draft');
  const sibling = await second('message', 'send');
  assert.equal(sibling.reply, 'fixture answer');
  assert.notEqual(sibling.sessionId, sent.sessionId);
  assert.equal((await command('status')).session.id, sent.sessionId);
  const round = (await command('ss', 'ct'))[0];
  assert.equal(round.references[0].path, realpathSync.native(attachment));
  assert.equal(round.references[1].id, skill.id);
  assert.equal((await command('session', 'content', 'list'))[0].number, 1);
  assert.equal((await command('ss', 'ct', '1'))[0].input, 'with a file');
  const model = host.runtime.sessions.get(sent.sessionId).turns[0].model;
  assert.equal(model.providerId, 'remote-fixture');
  assert.deepEqual(model.thinking, { level: 'high' });

  assert.deepEqual(await command('ss', 'perm', 'ask'), { permission: 'approval' });
  assert.deepEqual(await command('ss', 'perm'), { permission: 'approval' });
  await command('msg', 'ask to write');
  assert.equal((await command('msg', 'send')).state, 'waiting');
  assert.equal((await command('status')).approvals.pending, 1);
  assert.equal((await command('ap', 'pend'))[0].tool, 'file_write');
  await command('ap', 'allow', '1');
  const requestId = host.runtime.sessions.get(sent.sessionId).turns.at(-1).input.requestId;
  await host.runtime.sessions.waitRequest(requestId, wait());
  assert.deepEqual((await command('ss', 'ct', 'ls')).map(turn => turn.number), [1, 2]);
  assert.deepEqual((await command('ss', 'ct')).map(turn => turn.input), ['ask to write']);
  assert.deepEqual((await command('ss', 'ct', '1')).map(turn => turn.input), ['with a file']);
  const [rule] = await command('approval', 'list');
  assert.equal(rule.sessionId, sent.sessionId);
  assert.deepEqual(await second('approval', 'list'), []);
  const sessions = await command('ss', 'list');
  await command('ss', 'use', String(sessions.find(item => item.id === sibling.sessionId).number));
  assert.deepEqual(await command('approval', 'list'), []);
  await assert.rejects(command('approval', 'revoke', rule.id), /当前会话没有该授权条目/);
  await command('ss', 'use', sent.sessionId);
  await command('approval', 'revoke', '1');
  assert.deepEqual(await command('approval', 'list'), []);
  assert.equal(readFileSync(output, 'utf8'), 'approved');

  await command('workspace', 'use', '1');
  assert.equal((await command('status')).session.state, 'home');
  assert.deepEqual(await command('session', 'list'), []);
  await assert.rejects(command('ss', 'use', sent.sessionId), /未找到会话/);
});

test('CLI follows a full conversation across provider test, edit, steer, search, queue and archive preview', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-session-cli-'));
  const host = await Host.open(join(folder, 'data'));
  const { runtime } = host;
  const started = Promise.withResolvers();
  const finish = Promise.withResolvers();
  t.after(async () => { finish.resolve(); await host.close(); rmSync(folder, { recursive: true, force: true }); });
  await choose(runtime, await fakeProvider(t, async body => {
    const last = body.messages.at(-1);
    if (last.role === 'tool') return text('Verified terminal output');
    const input = userText(last.content);
    if (input === 'hold') { started.resolve(); await finish.promise }
    if (input === 'revised') return [text('Checking')[0], ...called('terminal_run', { command: 'echo cli-host' })];
    return text(input === 'Reply with OK.' ? 'OK' : 'Reply to ' + input);
  }));
  const { command, start } = makeCli({ ...process.env, MOKREW_DATA_DIR: join(folder, 'client'), MOKREW_RUNTIME_URL: host.address.url,
    MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'full-cli' });
  const all = await command('prov', 'ls', '--all');
  assert.ok(all.some(item => item.id === 'deepseek' && !item.connected));
  assert.equal((await command('prov', 'test', String(all.find(item => item.id === 'local').number))).modelId, 'fixture');
  const empty = await runtime.dispatch('session.new', { name: 'A blank chat', workspace: runtime.snapshot().defaultWorkspaceId, permissionMode: 'full' });
  await command('ss', 'use', empty.id);
  const work = await command('ws', 'add', folder);
  assert.equal((await command('ss', 'move', work.id)).workspaceId, work.id);
  await command('msg', 'first');
  assert.equal((await command('msg', 'send')).state, 'complete');
  await command('ss', 'rename', 'UX fixture');
  assert.equal((await command('ss', 'ls', 'UX'))[0].id, empty.id);
  await assert.rejects(command('ss', 'move', work.id), /空闲主会话/u);
  assert.equal((await command('ss', 'tree'))[0].current, true);
  assert.equal((await command('msg', 'edit')).body, 'first');
  await assert.rejects(command('msg', 'edit'), /草稿保留/u);
  await assert.rejects(command('goal', 'set'), /不能设为目标/u);
  await command('msg', 'revised');
  assert.equal((await command('msg', 'send')).reply, 'Verified terminal output');
  const [detail] = await command('ss', 'ct', '--full');
  assert.equal(detail.number, 1);
  assert.equal(detail.steps[0].text, 'Checking');
  assert.equal(detail.steps.at(-1).text, 'Verified terminal output');
  assert.match(detail.tools[0].output, /cli-host/u);
  const content = await start('ss', 'ct').done;
  for (const transcript of [content, await start('ss', 'ct', '--full', '--tools').done]) {
    assert.match(transcript, /Verified terminal output/u);
    assert.match(transcript, /Checking/u);
    assert.doesNotMatch(transcript, /cli-host|退出 0|退出码|用量|terminal_run|思考/u);
  }
  const pending = await runtime.dispatch('message.send', { session: empty.id, text: 'hold' });
  await started.promise;
  const next = await runtime.dispatch('message.send', { session: empty.id, text: 'queued' });
  await command('msg', 'more context');
  assert.equal((await command('msg', 'steer')).state, 'supplement');
  assert.deepEqual((await command('ss', 'queue')).map(entry => entry.text), ['more context', 'queued']);
  finish.resolve();
  await runtime.sessions.waitRequest(pending.requestId, wait());
  await runtime.sessions.waitRequest(next.requestId, wait());
  assert.equal((await command('ss', 'ct', '2', '--full'))[0].supplements[0].input, 'more context');
  assert.equal((await command('ss', 'ct'))[0].input, 'queued');
  await command('ss', 'shelve');
  await command('arc', 'ls');
  assert.equal((await command('arc', 'show', '1')).length, 3);
  assert.equal((await command('arc', 'ls'))[0].id, empty.id);
});

test('CLI archives sessions and resolves archive actions using the last displayed numbers across workspaces', cliSequence, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-cli-archive-'));
  const project = join(folder, 'project');
  mkdirSync(project);
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const { runtime } = host;
  const { command, start } = makeCli({ ...process.env, MOKREW_DATA_DIR: join(folder, 'client'),
    MOKREW_RUNTIME_URL: host.address.url, MOKREW_RUNTIME_TOKEN: host.token, MOKREW_CLI_CONTEXT: 'archive-terminal' });
  const workspace = await runtime.dispatch('workspace.add', { path: project, name: 'Archive Project' });
  const defaultWorkspace = runtime.snapshot().workspaces.find(item => item.id === runtime.snapshot().defaultWorkspaceId);
  const toRestore = await runtime.dispatch('session.new', { workspace: workspace.id, name: 'Restore fixture' });
  const toDelete = await runtime.dispatch('session.new', { workspace: defaultWorkspace.id, name: 'Delete fixture' });
  await command('ws', 'use', workspace.id);
  await command('ss', 'use', toRestore.id);
  assert.equal((await command('ss', 'shelve')).id, toRestore.id);
  assert.equal((await command('status')).session.state, 'home');
  assert.deepEqual(await command('session', 'list'), []);
  await command('ws', 'use', defaultWorkspace.id);
  const active = await command('ss', 'list');
  assert.equal(active[0].id, toDelete.id);
  assert.equal((await command('session', 'shelve', String(active[0].number))).id, toDelete.id);
  await assert.rejects(command('archive', 'restore', '1'), /请先运行 mokrew archive list/u);

  const archived = await command('archive', 'list');
  assert.deepEqual(archived.map(item => [item.id, item.workspaceName]),
    [[toDelete.id, defaultWorkspace.name], [toRestore.id, workspace.name]]);
  const text = await start('archive', 'list').done;
  const clock = new Intl.DateTimeFormat('zh-CN', {
    year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
  });
  for (const entry of archived) {
    assert.equal(entry.archivedAt, runtime.snapshot().sessions.find(item => item.id === entry.id).archive.at);
    assert.ok(text.includes(entry.number + '. ' + entry.name + ' (' + entry.id + ') · '
      + entry.workspaceName + ' · ' + clock.format(new Date(entry.archivedAt))));
  }

  const restoreNumber = String(archived.find(item => item.id === toRestore.id).number);
  const deleteNumber = String(archived.find(item => item.id === toDelete.id).number);
  assert.equal((await command('archive', 'restore', restoreNumber)).workspaceId, workspace.id);
  await assert.rejects(command('archive', 'delete', restoreNumber), /未找到归档会话/u);
  assert.equal((await command('archive', 'delete', deleteNumber)).id, toDelete.id);
  assert.deepEqual(await command('archive', 'list'), []);
  const sessions = runtime.snapshot().sessions;
  assert.equal(sessions.find(item => item.id === toRestore.id).workspaceId, workspace.id);
  assert.ok(!sessions.some(item => item.id === toDelete.id));
});

test('stopping a parent cancels its delegated request while peer requests and independent inputs continue', async t => {
  const { runtime } = runtimeFixture(t);
  const childStarted = Promise.withResolvers();
  const peerStarted = Promise.withResolvers();
  const external = Promise.withResolvers();
  const peer = await runtime.dispatch('session.new', { name: 'Independent partner' });
  let peerRequest;
  t.after(() => external.resolve());
  const url = await fakeProvider(t, async body => {
    const item = body.messages.at(-1);
    if (item.role === 'tool') {
      if (item.tool_call_id === 'sending-to-peer') {
        peerRequest = JSON.parse(item.content).value.requestId;
        return called('subtask_create', { text: 'owned child work', systemPrompt: 'Execute the owned child work.',
          name: 'Parallel child' }, 'creating');
      }
      if (item.tool_call_id === 'creating') {
        const value = JSON.parse(JSON.parse(item.content).text);
        return called('subtask_wait', { request: value.requestId }, 'waiting');
      }
      return text('parent result');
    }
    if (String(item.content).includes('owned child work')) {
      childStarted.resolve();
      await external.promise;
      return text('late child reply');
    }
    if (String(item.content).includes('independent peer work')) {
      peerStarted.resolve();
      await external.promise;
      return text('peer work survived');
    }
    if (userText(item.content) === 'outside queue') return text('other request survived');
    return called('session_send', { session: peer.id, text: 'independent peer work' }, 'sending-to-peer');
  });
  await choose(runtime, url);
  const parent = await runtime.dispatch('message.send', { text: 'parent starts child', permissionMode: 'full' });
  await Promise.all([childStarted.promise, peerStarted.promise]);
  const child = runtime.store.read().sessions.find(item => item.parentId === parent.sessionId);
  const invoke = (session, name, input) => runtime.dispatch('tool.invoke', { session, name, input });
  const tree = await invoke(peer.id, 'session_tree', {});
  assert.ok(tree.value.sessions.some(item => item.id === child.id && item.parentId === parent.sessionId && item.status === 'running'));
  await assert.rejects(invoke(peer.id, 'subtask_read_turns', { session: child.id }), /直属子会话/);
  const found = await invoke(peer.id, 'session_search', { query: child.name });
  assert.ok(found.value.sessions.some(item => item.id === child.id && item.parentId === parent.sessionId));
  await assert.rejects(invoke(child.id, 'session_search', { query: peer.name }), /不可用/);
  const transcript = await invoke(peer.id, 'session_read_turns', { session: child.id });
  assert.equal(transcript.value.turns[0].input.text, 'owned child work');
  const prior = child.turns.at(-1).input.requestId;
  const extra = await runtime.dispatch('message.send', { session: child.id, text: 'outside queue' });
  await runtime.dispatch('session.stop', { id: parent.sessionId });
  assert.equal(runtime.sessions.status(peerRequest).receipt.state, 'active');
  await runtime.sessions.waitRequest(extra.requestId, wait(), false);
  const result = await runtime.dispatch('session.show', { id: child.id });
  assert.equal(runtime.sessions.status(prior).receipt.state, 'cancelled');
  assert.equal(result.turns[0].steps.some(step => step.text === 'late child reply'), false);
  assert.equal(result.turns[1].steps.at(-1).text, 'other request survived');
  external.resolve();
  assert.equal((await runtime.sessions.waitRequest(peerRequest, wait())).turn.steps.at(-1).text, 'peer work survived');
});

test('explicit user file and terminal operations run directly without Agent approval', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const { mkdirSync, writeFileSync } = await import('node:fs');
  const work = join(folder, 'selected');
  const outsider = join(folder, 'outside.txt');
  mkdirSync(work);
  writeFileSync(outsider, 'outside workspace');
  const workspace = await runtime.dispatch('workspace.add', { path: work });
  const request = { name: 'file_read', workspace: workspace.id, input: { path: outsider } };
  const allowed = await runtime.dispatch('tool.invoke', request);
  assert.equal(allowed.text, 'outside workspace');
  assert.equal((await runtime.dispatch('tool.invoke', { ...request, workspace: undefined })).ok, true);
  await assert.rejects(runtime.dispatch('grant.list'), /未知操作/u);

  const term = { name: 'terminal_run', workspace: workspace.id,
    input: { command: `node -e "process.stdout.write('output'); process.stderr.write('diagnostic'); process.exitCode = 7"` } };
  const report = await runtime.dispatch('tool.invoke', term);
  assert.equal(report.value.code, 7);
  assert.equal(report.value.stdout, 'output');
  assert.equal(report.value.stderr, 'diagnostic');
});

test('file_read pages paths and attachments across long UTF-8 lines and rejects stale cursors', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const other = join(folder, 'other');
  mkdirSync(other);
  const otherWorkspace = await runtime.dispatch('workspace.add', { path: other });
  const source = '开头\r\n' + 'x🙂中文"\\'.repeat(7000) + '\r\n最后一行\n';
  writeFileSync(join(folder, 'long.txt'), source);
  const attachment = await runtime.dispatch('resource.upload', {
    name: 'long.txt', workspace: workspace.id, base64: Buffer.from(source).toString('base64'),
  });
  const read = (input, scope = workspace.id) => runtime.dispatch('tool.invoke', {
    workspace: scope, name: 'file_read', input: { maxBytes: 3001, ...input },
  });
  let first;
  for (const target of [{ path: 'long.txt' }, { resource: attachment.id }]) {
    const pages = [];
    let cursor;
    do {
      const result = await read({ ...target, cursor });
      assert.equal(result.ok, true);
      assert.equal(result.detailResource, undefined);
      assert.equal(Buffer.byteLength(result.text), result.page.bytes);
      assert.ok(result.page.bytes > 0 && result.page.bytes <= 3001);
      assert.notEqual(result.page.nextCursor, cursor);
      if (target.path && cursor === undefined) first = result;
      pages.push(result.text);
      cursor = result.page.nextCursor;
      assert.ok(pages.length <= 40);
    } while (cursor);
    assert.equal(pages.join(''), source);
  }
  const secondLine = await read({ path: 'long.txt', from: 2, lines: 1 });
  assert.equal(secondLine.page.fromLine, 2);
  assert.ok(secondLine.text.startsWith('x🙂中文'));
  assert.ok(secondLine.page.nextCursor);
  await assert.rejects(read({ resource: attachment.id }, otherWorkspace.id), /访问范围/u);
  writeFileSync(join(folder, 'long.txt'), source.replace('最后一行', '修改内容'));
  await assert.rejects(read({ path: 'long.txt', cursor: first.page.nextCursor }), /重新读取第一页/u);
});

test('Agent reads an externalized read-only tool result through file_read on demand', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const source = '完整结果🙂 '.repeat(1000);
  writeFileSync(join(folder, 'wide.txt'), source);
  const pages = [];
  const budgets = [];
  let resource, compressions = 0, summarized = false;
  const url = await fakeProvider(t, body => {
    if (!body.tools) {
      compressions++;
      return text('{}');
    }
    summarized ||= body.messages.some(message => message.content?.startsWith('[HISTORY SUMMARY '));
    budgets.push(body.max_completion_tokens);
    const last = body.messages.at(-1);
    assert.ok(body.tools.some(tool => tool.function.name === 'file_read'));
    assert.ok(!body.tools.some(tool => tool.function.name === 'resource_read'));
    if (last.role !== 'tool') return called('file_search', { query: '完整结果', path: 'wide.txt', limit: 1 }, 'wide-query');
    const result = JSON.parse(last.content);
    if (last.tool_call_id === 'wide-query') {
      assert.ok(result.ok && result.detailResource && result.text.includes('file_read'));
      assert.ok(result.text.length < source.length);
      resource = result.detailResource;
      return called('file_read', { resource, maxBytes: 16_384 }, 'wide-page-1');
    }
    assert.ok(result.ok && !result.detailResource);
    pages.push(result.text);
    assert.ok(pages.length <= 8);
    const cursor = result.page.nextCursor;
    if (cursor) return called('file_read', { resource, cursor, maxBytes: 16_384 }, 'wide-page-' + (pages.length + 1));
    assert.equal(JSON.parse(pages.join('')).value.hits[0].text, source);
    return text('Read the complete result.');
  });
  await choose(runtime, url);
  const request = await runtime.dispatch('message.send', { text: 'Read the result as needed.', workspace: workspace.id });
  const { turn, receipt, diagnostic } = await runtime.dispatch('message.wait', { requestId: request.requestId }, wait());
  assert.equal(receipt.state, 'complete', diagnostic?.message ?? 'Externalized result read did not complete');
  assert.equal(turn.steps.at(-1).text, 'Read the complete result.');
  assert.ok(pages.length > 1);
  assert.equal(compressions, 1);
  assert.ok(summarized);
  assert.ok(turn.estimate <= turn.inputBudget);
  assert.equal(budgets.at(-1), budgets[0], 'local compression preserves room for the original reply budget');
});

test('large command stdout and stderr are retained before a failing result is returned', async t => {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { path: folder });
  const stdout = '0123456789🙂'.repeat(4000);
  const stderr = 'diagnostic\n'.repeat(4000);
  writeFileSync(join(folder, 'output.mjs'), [
    'if (process.argv[2] === "legacy") process.stdout.write(Buffer.alloc(36_000).fill(Buffer.from("c4e3bac3", "hex")));',
    'else {',
    '  process.stdout.write("0123456789🙂".repeat(4000));',
    '  process.stderr.write("diagnostic\\n".repeat(4000));',
    '  process.exitCode = 7;',
    '}',
  ].join('\n'));
  const runCommand = (args = '') => runtime.dispatch('tool.invoke', { workspace: workspace.id, name: 'terminal_run',
    input: { command: 'node output.mjs' + args } });
  const report = await runCommand();
  assert.equal(report.ok, false);
  assert.equal(report.value.code, 7);
  assert.deepEqual(report.outputFiles.map(file => file.name), ['stdout.txt', 'stderr.txt']);
  const read = async (resource, encoding) => {
    const pages = [];
    let cursor;
    do {
      const result = await runtime.dispatch('tool.invoke', {
        workspace: workspace.id, name: 'file_read', input: { resource, cursor, encoding },
      });
      assert.ok(result.ok && !result.detailResource);
      pages.push(result.text);
      cursor = result.page.nextCursor;
      assert.ok(pages.length <= 25);
    } while (cursor);
    return pages.join('');
  };
  for (const [file, expected] of report.outputFiles.map((file, index) => [file, index ? stderr : stdout])) {
    assert.equal(file.bytes, Buffer.byteLength(expected));
    assert.ok(expected.startsWith(file.preview) && file.preview.length < expected.length);
    assert.equal(await read(file.resource), expected);
  }
  const legacy = await runCommand(' legacy');
  assert.equal(legacy.ok, true);
  assert.equal(legacy.outputFiles[0].bytes, 36_000);
  assert.equal(await read(legacy.outputFiles[0].resource, 'gb18030'), '你好'.repeat(9000));
});

test('standalone CLI cites a local image by path and can reuse an image observation', async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-image-'));
  const source = join(folder, '示例 illustration.png');
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jMZkAAAAASUVORK5CYII=';
  writeFileSync(source, Buffer.from(png, 'base64'));
  let observation;
  const url = await fakeProvider(t, request => {
    const parts = request.messages.at(-1).content;
    if (typeof parts === 'string') {
      assert.ok(!JSON.stringify(request.messages).includes(png));
      const block = /^\[REFERENCES\]\n([^\n]+)\n/mu.exec(parts);
      assert.ok(block, 'the user message contains a reference');
      const reference = JSON.parse(block[1]);
      if (observation) {
        assert.equal(reference.kind, 'resource');
        assert.equal(reference.id, observation);
        return called('image_view', { resource: reference.id });
      }
      assert.equal(reference.path, realpathSync.native(source));
      return called('image_view', { path: reference.path });
    }
    assert.equal(parts[1].image_url.url, 'data:image/png;base64,' + png);
    return text('image attached');
  });
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  await choose(host.runtime, url);
  const { command } = makeCli({ ...process.env, MOKREW_DATA_DIR: folder, MOKREW_RUNTIME_URL: host.address.url, MOKREW_RUNTIME_TOKEN: host.token });
  await command('message', 'look');
  await command('reference', source);
  const first = await command('message', 'send');
  assert.equal(first.reply, 'image attached');
  assert.equal((await command('session', 'content'))[0].references[0].path, realpathSync.native(source));
  const detail = await host.runtime.dispatch('session.show', { session: first.sessionId });
  const [{ id }] = detail.resources;
  observation = id;
  const receipt = await host.runtime.dispatch('message.send', {
    text: 'look again', session: first.sessionId, references: [{ kind: 'resource', id }],
  });
  const result = await host.runtime.sessions.waitRequest(receipt.requestId, wait());
  assert.equal(result.turn.steps[0].tools[0].name, 'image_view');
  assert.equal(result.turn.steps[1].text, 'image attached');
  assert.ok(readFileSync(detail.resources[0].path).equals(Buffer.from(png, 'base64')));
});

test('start and stop manage one background service with a reusable Web address', cliSequence, async () => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-service-'));
  const env = { ...process.env, MOKREW_DATA_DIR: folder, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '',
    MOKREW_TEST_RUNTIME_LOCK_PORT: await runtimeLockPort() };
  const { command, start } = makeCli(env);
  try {
    assert.match(await command('version'), /^\d+\.\d+\.\d+$/);
    const [ready, concurrent] = await Promise.all([command('start', '--port', '0'), command('start', '--port', '0')]);
    assert.equal(ready.state, 'ready');
    assert.equal(ready.mode, 'persistent');
    assert.equal(concurrent.pid, ready.pid);
    assert.equal(concurrent.url, ready.url);
    assert.equal((await command('status')).runtime.pid, ready.pid);
    const repeated = await command('start');
    assert.equal(repeated.pid, ready.pid);
    assert.equal(repeated.url, ready.url);
    assert.equal((await start('start').done).trim(), '运行端已就绪 · 常驻\n访问地址  ' + ready.url);
    await assert.rejects(makeCli({ ...env, MOKREW_DATA_DIR: join(folder, 'other') }).command('start', '--port', '0'), /另一个数据目录/);
    const address = new URL(ready.url);
    assert.equal(address.hash, '');
    assert.equal((await fetch(ready.url)).status, 200);
    const web = { 'x-mokrew-entry': 'web', 'x-mokrew-web-origin': address.origin, origin: address.origin };
    const snapshot = headers => fetch(new URL('/api/action', address), { method: 'POST',
      headers: { 'content-type': 'application/json', ...headers }, body: JSON.stringify({ action: 'runtime.snapshot' }) });
    const first = await snapshot(web);
    const next = await snapshot(web);
    assert.equal(first.status, 200);
    assert.equal(next.status, 200);
    assert.equal((await first.json()).result.tree, (await next.json()).result.tree);
    assert.equal((await snapshot({ 'x-mokrew-entry': 'web' })).status, 401);
    assert.equal((await snapshot({ ...web, origin: 'https://other.test' })).status, 401);
    assert.equal((await snapshot({ ...web, 'x-mokrew-web-origin': 'https://other.test' })).status, 401);
    assert.equal((await snapshot({ ...web, 'x-mokrew-entry': 'desktop' })).status, 401);
    const remote = makeCli({ ...env, MOKREW_DATA_DIR: join(folder, 'remote'),
      MOKREW_RUNTIME_URL: ready.url, MOKREW_RUNTIME_TOKEN: readFileSync(storagePaths(folder).connection, 'utf8').trim() });
    const remoteStatus = await remote.command('status');
    assert.equal(remoteStatus.runtime.connection, 'remote');
    assert.equal(remoteStatus.runtime.pid, ready.pid);
    assert.deepEqual(await command('stop'), { state: 'stopped', stopped: true });
    await assert.rejects(command('status'), /运行端未启动/);
    await assert.rejects(fetch(ready.url));
  } finally {
    try { await command('stop') }
    finally { rmSync(folder, { recursive: true, force: true, maxRetries: 5 }) }
  }
});

const mediaPng = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
async function mediaFixture(t, respond, media) {
  const { runtime, folder } = runtimeFixture(t);
  const workspace = await runtime.dispatch('workspace.add', { name: 'media', path: folder });
  const requests = [];
  const url = await fakeProvider(t, (body, req) => {
    requests.push(body);
    return respond(body, requests.length, req);
  });
  await choose(runtime, url);
  if (media) await runtime.dispatch('model.media', { providerId: 'local', modelId: 'fixture', media });
  const { id } = await runtime.dispatch('session.new', { workspace: workspace.id, name: 'Media', permissionMode: 'full' });
  const invoke = (name, input) => runtime.dispatch('tool.invoke', { name, session: id, input });
  async function send(text, references = []) {
    const sent = await runtime.dispatch('message.send', { session: id, text, references });
    await runtime.dispatch('message.wait', { requestId: sent.requestId });
    const turn = (await runtime.dispatch('session.show', { id })).turns.at(-1);
    assert.equal(turn.status, 'complete', JSON.stringify(turn).slice(-1300));
    return turn;
  }
  const bytes = async id => readFileSync((await runtime.dispatch('resource.describe', { id })).path);
  return { runtime, folder, invoke, send, bytes, requests, id };
}

test('media replies persist ordered blocks and require an explicit observation on reuse', async t => {
  let resource;
  const image = { type: 'image_url', image_url: { url: 'data:image/png;base64,' + mediaPng } };
  const { folder, runtime, invoke, send, bytes, requests, id } = await mediaFixture(t, (_, n) => {
    if (n === 1) return text([{ type: 'text', text: '前' }, image, { type: 'text', text: '后' }, image]);
    if (n === 2) return called('image_view', { resource });
    if (n === 3) return text('ok');
    if (n === 4) return text([image]);
    return [{ choices: [{ delta: { audio: { data: 'AQI=', transcript: '一' } } }] },
      { choices: [{ delta: { audio: { data: 'AwQ=', transcript: '二' } }, finish_reason: 'stop' }] }];
  });
  const result = await send('image');
  assert.deepEqual(result.steps[0].content.map(b => b.type), ['text', 'image', 'text', 'image']);
  resource = result.steps[0].content[1].resource;
  assert.equal((await bytes(resource)).toString('base64'), mediaPng);
  assert.ok(!JSON.stringify(result).includes(mediaPng));
  await send('read', [{ kind: 'resource', id: resource }]);
  assert.ok(!JSON.stringify(requests[1]).includes(mediaPng));
  assert.ok(JSON.stringify(requests[2]).includes(mediaPng));
  const only = await send('image only');
  assert.equal(only.steps[0].content[0].type, 'image');
  const sound = (await send('audio only')).steps[0].content[0];
  assert.equal(sound.transcript, '一二');
  assert.deepEqual([...(await bytes(sound.resource)).subarray(44)], [1, 2, 3, 4]);
  assert.ok(!JSON.stringify(requests[4]).includes(mediaPng));
  await invoke('file_write', { mode: 'create', path: 'saved.png', resource });
  assert.equal(readFileSync(join(folder, 'saved.png')).toString('base64'), mediaPng);
  await runtime.close();
  const reopened = new RunningTree(join(folder, 'data'));
  try {
    const saved = await reopened.dispatch('session.show', { id });
    assert.equal(saved.turns.at(-1).steps[0].content[0].resource, sound.resource);
    assert.ok(saved.resources.some(item => item.id === sound.resource));
  } finally { await reopened.close() }
});

test('media generation routes only explicit prompts, returns one resource and skips replay', async t => {
  const { send, requests, bytes } = await mediaFixture(t, (body, n, req) => {
    if (n === 1) return called('image_generate', { prompt: 'a tree' });
    if (req.url === '/v1/images/generations') return response => response.end(JSON.stringify({ data: [{ b64_json: mediaPng }] }));
    return text('done');
  }, { imageOutput: true, imageApi: 'images' });
  const turn = await send('private conversation');
  assert.equal(requests[1].prompt, 'a tree');
  assert.equal(requests[1].messages, undefined);
  assert.ok(!JSON.stringify(requests[2]).includes(mediaPng));
  const block = turn.steps[0].content[0];
  assert.equal((await bytes(block.resource)).toString('base64'), mediaPng);
  assert.deepEqual(turn.steps[0].tools[0].result.resources, [block.resource]);
});

// Use the same overrides as MediaDecoder so a provisioned Windows build does
// not need to modify PATH. A broken configured binary must fail the test.
async function mediaTools(t) {
  for (const name of ['ffmpeg', 'ffprobe']) {
    const configured = process.env['MOKREW_' + name.toUpperCase()];
    try { await run(configured || name, ['-version']) }
    catch (error) {
      if (configured || error.code !== 'ENOENT') throw error;
      t.skip(name + ' required');
      return;
    }
  }
  return process.env.MOKREW_FFMPEG || 'ffmpeg';
}

test('media tools preserve sample boundaries, presentation frames and native clip scope', async t => {
  const ffmpeg = await mediaTools(t);
  if (!ffmpeg) return;
  const { folder, invoke, send, requests, bytes } = await mediaFixture(t, (_, n) => n === 1 ?
    called('audio_listen', { path: 'impulses.wav', unit: 'sample', start: 48000, end: 52800, channel: 0 }) : text('heard'),
  { audioInput: true, videoInput: true, videoAudio: true });
  for (const rate of [44100, 48000]) {
    const raw = Buffer.alloc(rate * 2 * 4);
    raw.writeInt16LE(16384, rate * 4);
    raw.writeInt16LE(-8192, rate * 4 + 2);
    writeFileSync(join(folder, 'pcm'), raw);
    await run(ffmpeg, ['-v', 'error', '-y', '-ar', String(rate), '-ac', '2', '-f', 's16le', '-i', 'pcm', 'impulses.wav'], { cwd: folder });
    const path = 'impulses.wav';
    const single = await invoke('audio_listen', { path, sample: rate });
    assert.deepEqual(single.value.data[0].values, [.5, -.25]);
    const left = await invoke('audio_listen', { path, unit: 'sample', start: rate - 1, end: rate, channel: 0, mode: 'samples' });
    const right = await invoke('audio_listen', { path, start: 1, duration: .01, channel: 0, mode: 'samples' });
    assert.equal(left.value.end, right.value.start);
    assert.equal(right.value.data.length, rate / 100);
    assert.equal(right.value.data[0].values[0], .5);
    const points = await invoke('audio_listen', { path, samples: [0, rate, 2 * rate - 1], channel: 1 });
    assert.deepEqual(points.value.data.map(d => d.values), [[0], [-.25], [0]]);
    const peaks = await invoke('audio_listen', { path, mode: 'analysis' });
    assert.deepEqual(peaks.value.data[0].channels.map(c => c.peakSample), [rate, rate]);
    const clips = await invoke('audio_listen', { path, every: 1, segment: .01 });
    assert.equal(clips.value.segments[1].start, rate);
    assert.equal((await bytes(clips.resources[1])).readInt16LE(44), 16384);
  }
  await send('listen', [{ kind: 'file', path: join(folder, 'impulses.wav') }]);
  assert.ok(!JSON.stringify(requests[0].messages).includes('input_audio'));
  const part = requests[1].messages.at(-1).content[1];
  const wav = Buffer.from(part.input_audio.data, 'base64');
  assert.equal(wav.length, 44 + 4800 * 2);
  assert.equal(wav.readInt16LE(44), 16384);
  const path = 'flash.mp4';
  await run(ffmpeg, ['-v', 'error', '-f', 'lavfi', '-i', 'color=black:s=64x36:r=10:d=1', '-i', 'impulses.wav',
    '-vf', "drawbox=color=white:t=fill:enable='eq(n,4)',setpts='if(gte(N,5),PTS+2,PTS)'", '-fps_mode', 'vfr',
    '-c:v', 'libx264', '-bf', '2', '-c:a', 'aac', path], { cwd: folder });
  const info = await invoke('media_inspect', { path, index: true });
  assert.equal(info.value.index.variable, true);
  assert.equal(info.value.index.count, 10);
  const analysis = await invoke('video_watch', { path, mode: 'analysis' });
  assert.equal(analysis.value.scanned, 10);
  assert.equal(analysis.value.largestChanges[0].frame, 4);
  const frames = await invoke('video_watch', { path, frames: [0, 4, 5, 9] });
  assert.deepEqual(frames.value.frames.map(f => f.pts), [0, .4, .7, 1.1]);
  const sound = await invoke('audio_listen', { path, videoFrame: 4, mode: 'analysis' });
  assert.deepEqual([sound.value.start, sound.value.end], [19200, 33600]);
  const still = await invoke('video_watch', { path, at: .6 });
  assert.equal(still.value.frames[0].ordinal, 5);
  assert.deepEqual(await bytes(still.resources[0]), await bytes(frames.resources[1]));
  const thumb = await invoke('image_view', { resource: still.resources[0], width: 16 });
  assert.equal((await bytes(thumb.resources[0])).readUInt32BE(16), 16);
  const range = await invoke('video_watch', { path, start: 3, end: 6, unit: 'frame', mode: 'frames' });
  assert.deepEqual(range.value.frames.map(f => f.frame), [3, 4, 5]);
  const paced = await invoke('video_watch', { path, every: 3, unit: 'frame' });
  assert.deepEqual(paced.value.frames.map(f => f.frame), [0, 3, 6, 9]);
  for (const includeAudio of [false, true]) {
    const clip = await invoke('video_watch', { path, start: 2, end: 6, unit: 'frame', includeAudio });
    const decoded = await invoke('media_inspect', { resource: clip.resources[0], index: true });
    assert.equal(decoded.value.index.count, 4);
    assert.equal(decoded.value.index.lastPts, .5);
    assert.equal(decoded.value.tracks.find(item => item.type === 'video').duration, .6);
    assert.equal(decoded.value.tracks.some(item => item.type === 'audio'), includeAudio);
  }
});

test('media interruption retains committed images, drops incomplete audio and does not rebill', async t => {
  const { runtime, id, requests, bytes } = await mediaFixture(t, () => response => {
    response.setHeader('content-type', 'text/event-stream');
    const delta = { images: [{ id: 'one', image_url: { url: 'data:image/png;base64,' + mediaPng } }], audio: { data: 'AQA=' } };
    response.end('data: ' + JSON.stringify({ choices: [{ delta }] }) + '\n\n');
  });
  const { requestId } = await runtime.dispatch('message.send', { session: id, text: 'image and audio' });
  const { turn } = await runtime.dispatch('message.wait', { requestId });
  assert.equal(turn.status, 'failed');
  assert.equal(requests.length, 1);
  assert.deepEqual(turn.steps.flatMap(step => step.content?.map(b => b.type) ?? []), ['image']);
  assert.equal((await bytes(turn.steps[0].content[0].resource)).toString('base64'), mediaPng);
  assert.doesNotMatch(JSON.stringify(turn), /base64|receivedMedia|pendingMedia/);
});

test('media dedicated selection only routes explicit generation, never a private conversation', async t => {
  const received = [];
  const url = await fakeProvider(t, (body, req) => {
    received.push({ body, path: req.url });
    return response => response.end(JSON.stringify({ data: [{ b64_json: mediaPng }] }));
  });
  const { runtime, send, requests } = await mediaFixture(t, (_, n) => n === 1 ? called('image_generate', { prompt: 'tree' }) : text('done'));
  await runtime.dispatch('provider.set', { id: 'artist', name: 'Artist', url, protocol: 'openai-chat',
    customModels: [{ id: 'draw', media: { tools: false, imageOutput: true, imageApi: 'images' } }] });
  await runtime.dispatch('model.media', { providerId: 'artist', modelId: 'draw',
    media: { tools: false, imageOutput: true, imageApi: 'images' }, imageDefault: true });
  await runtime.dispatch('provider.use', { id: 'local' });
  const turn = await send('private details');
  assert.deepEqual(received, [{ path: '/v1/images/generations', body: { model: 'draw', prompt: 'tree', n: 1 } }]);
  assert.equal(turn.steps[0].content[0].type, 'image');
  assert.equal(requests.length, 2);
  assert.equal(requests[0].tools.some(t => t.function.name === 'audio_generate'), false);
  assert.ok(!JSON.stringify(requests[1]).includes(mediaPng));
});

test('media input honors capability and byte limits, leaves numeric evidence and denies another session', async t => {
  const ffmpeg = await mediaTools(t);
  if (!ffmpeg) return;
  const { requests, runtime, folder, send, invoke, id } = await mediaFixture(t, (_, n) =>
    n % 2 === 1 ? called('audio_listen', { path: 'tone.wav', duration: .05 }) : text('ok'));
  await run(ffmpeg, ['-v', 'error', '-f', 'lavfi', '-i', 'sine=frequency=1500:sample_rate=48000:duration=1', 'tone.wav'], { cwd: folder });
  const turn = await send('listen');
  assert.match(requests[1].messages.at(-1).content, /未发送/);
  assert.doesNotMatch(JSON.stringify(requests[1].messages), /input_audio/);
  await runtime.dispatch('model.media', { providerId: 'local', modelId: 'fixture', media: { audioInput: true, maxInputBytes: 256 } });
  await send('again');
  assert.match(requests[3].messages.at(-1).content, /大小上限/);
  assert.doesNotMatch(JSON.stringify(requests[3].messages), /input_audio/);
  const spectrum = await invoke('audio_listen', { path: 'tone.wav', mode: 'spectrum', unit: 'sample', end: 2048 });
  assert.equal(spectrum.value.data[0].channels[0].frequencies[0].hz, 1500);
  const resource = turn.steps[0].tools[0].result.resources[0];
  const other = await runtime.dispatch('session.new', { name: 'not shared' });
  assert.notEqual(id, other.id);
  await assert.rejects(runtime.dispatch('tool.invoke', { session: other.id, name: 'media_inspect', input: { resource } }), /访问范围/);
});

test('media restart resumes a pending provider job without submitting a second generation', async t => {
  const calls = [];
  const server = createServer((req, res) => {
    calls.push([req.method, req.url]);
    req.resume();
    if (req.method === 'POST') {
      res.writeHead(202, { location: '/v1/jobs/render-1', 'retry-after': '20' });
      res.end();
    } else {
      res.setHeader('content-type', 'application/json');
      res.end(JSON.stringify({ data: [{ b64_json: mediaPng }] }));
    }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => { server.close(); server.closeAllConnections() });
  const { runtime, folder, id } = await mediaFixture(t, (_, n) => n === 1 ? called('image_generate', { prompt: 'tree' }) : text('ready'));
  await runtime.dispatch('provider.set', { id: 'artist', name: 'Artist', url: 'http://127.0.0.1:' + server.address().port + '/v1',
    protocol: 'openai-chat', customModels: [{ id: 'draw' }] });
  await runtime.dispatch('model.media', { providerId: 'artist', modelId: 'draw',
    media: { tools: false, imageOutput: true, imageApi: 'images' }, imageDefault: true });
  await runtime.dispatch('provider.use', { id: 'local' });
  const { requestId } = await runtime.dispatch('message.send', { session: id, text: 'deliver image' });
  const signal = AbortSignal.timeout(15000);
  while (!runtime.store.read().sessions.find(s => s.id === id).turns[0]?.steps[0]?.tools[0]?.mediaJob) {
    await delay(20, undefined, { signal });
  }
  await runtime.close();
  const restarted = new RunningTree(join(folder, 'data'));
  try {
    await restarted.prepare();
    const { turn } = await restarted.dispatch('message.wait', { requestId });
    assert.equal(turn.status, 'complete');
    assert.equal(turn.steps[0].content[0].type, 'image');
    assert.equal(turn.steps[0].tools[0].mediaJob, undefined);
    assert.deepEqual(calls, [['POST', '/v1/images/generations'], ['GET', '/v1/jobs/render-1']]);
  } finally { await restarted.close() }
});
