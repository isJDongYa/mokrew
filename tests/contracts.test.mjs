import assert from 'node:assert/strict';
import { test } from 'node:test';
import iconv from 'iconv-lite';
import { appearancePatch, defaultAppearance, readAppearance } from '../dist/tree/node_modules/@mokrew/contracts/dist/appearance.js';
import { fileKind } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-format.js';
import { decoded, encoded } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-text.js';
import { complete, requestBudget, requestFor } from '../dist/tree/node_modules/@mokrew/growth.models.providers/dist/model-wire.js';
import { catalogModels, modelRequestPath, providerCatalog } from '../dist/tree/node_modules/@mokrew/growth.models.providers/dist/catalog.js';
import { validateSelection } from '../dist/tree/node_modules/@mokrew/growth.models.providers/dist/providers.js';
import { DiagnosticError } from '../dist/tree/node_modules/@mokrew/contracts/dist/diagnostics.js';
import { ModelLimitError } from '../dist/tree/node_modules/@mokrew/contracts/dist/model-providers.js';
import { pendingMessages } from '../dist/tree/node_modules/@mokrew/contracts/dist/pending.js';
import { canSteer, editQueuedDraft, keepQueueEdit, staleQueueEdit, composerButtons, confirmSubmission, goalStateLabel, prepareSubmission, readSystemPrompt, selectedSystemPrompt,
  SessionDiagnosticView, submittingDraft, systemPromptOption } from '../dist/tree/node_modules/@mokrew/workbench/dist/session-ui.js';
import { archivedSessionTreeRows, changeLayout, extent, followEvents, initialLayout, menuRect, sessionTreeRows, showSession, syncSessionTabs, tabKey, validLayout, visibleDocks, withDefaultDocks } from '../dist/tree/node_modules/@mokrew/workbench/dist/workbench.js';
import { changeWindowLayout, displayedDocks, dockNumbers, importWindowLayout, initialWindowLayout,
  occupiedDocks, upgradeWindowLayout, validWindowLayout } from '../dist/tree/node_modules/@mokrew/workbench/dist/window-layout.js';

const budgetEndpoint = { url: 'http://localhost/v1', protocol: 'openai-chat' };
const contextTarget = model => ({ model, budget: output => requestBudget(budgetEndpoint, model, undefined, output) });
const fixtureSystemPrompt = session => session.systemPrompt + '\n\n运行端说明';

test('a lost snapshot after an event is retried without requiring another event', { timeout: 4000 }, async () => {
  const controller = new AbortController();
  const initial = { tree: 'test', boot: 'one', sequence: 1 };
  const update = { ...initial, sequence: 2 };
  let current;
  let reads = 0;
  let disconnects = 0;
  let subscriptions = 0;
  await followEvents({
    signal: controller.signal, current: () => current,
    async refresh() {
      reads++;
      if (reads === 2) throw new Error('lost snapshot');
      current = reads === 1 ? initial : update;
    },
    async subscribe(changed, signal) {
      subscriptions++;
      if (subscriptions === 2) { controller.abort(); return }
      changed(initial);
      changed(update);
      await new Promise(resolve => signal.addEventListener('abort', resolve, { once: true }));
    },
    disconnected() { disconnects++ },
  });
  assert.equal(current, update);
  assert.deepEqual([reads, disconnects, subscriptions], [3, 1, 2]);
});

test('a new event during snapshot loading is coalesced without losing the newest revision', { timeout: 2000 }, async () => {
  const controller = new AbortController();
  const cursor = sequence => ({ tree: 'test', boot: 'one', sequence });
  let reads = 0;
  let changed;
  await followEvents({
    signal: controller.signal, current: () => cursor(reads),
    async refresh() {
      reads++;
      if (reads === 2) { changed(cursor(3)); changed(cursor(3)) }
      if (reads === 3) controller.abort();
    },
    async subscribe(onChange, signal) {
      changed = onChange;
      changed(cursor(1));
      changed(cursor(2));
      await new Promise(resolve => signal.addEventListener('abort', resolve, { once: true }));
    },
    disconnected() { assert.fail('no disconnection was expected') },
  });
  assert.equal(reads, 3);
});

test('the composer keeps a queue edit isolated and rejects a stale target without losing references', () => {
  const reference = { kind: 'file', path: 'a.txt', name: 'a.txt', workspaceId: 'local' };
  const draft = { text: 'before', references: [reference] };
  const make = (requestId, values = {}) => ({ requestId, text: 'item', references: [reference], source: { kind: 'user' }, ...values });
  const session = { activeTurnId: 'running', turns: [{ id: 'running', status: 'running',
    supplements: [make('S1'), make('question', { questionId: 'q' })], cancelledSupplements: [make('S2'), make('S3', { recoveredAs: 'Q1' })] }],
    queue: [make('goal', { directive: 'goal' }), make('Q1'), make('agent', { source: { kind: 'session' } }), make('Q2')] };
  const pending = pendingMessages(session);
  assert.deepEqual(pending.map(item => item.kind), ['supplement', 'peer', 'goal', 'queued', 'peer', 'queued', 'undelivered']);
  assert.deepEqual(pending.flatMap(item => item.position ?? []), [1, 2]);
  assert.equal(canSteer(session, draft), true);
  const empty = composerButtons({ text: '', references: [] }, session, true);
  assert.equal(empty.action, 'stop');
  assert.equal(empty.disabled, false);
  assert.deepEqual(empty.menu, []);
  assert.equal(editQueuedDraft(draft, pending[1]), undefined);
  const edit = editQueuedDraft(draft, pending[3]);
  assert.equal(canSteer(session, edit), false);
  assert.equal(composerButtons(edit, session, false).action, 'saveQueue');
  assert.deepEqual(composerButtons(edit, session, false).menu, ['stop']);
  assert.equal(staleQueueEdit(session, edit), false);
  edit.text = 'after';
  session.queue[1].pendingVersion = 1;
  assert.equal(composerButtons(edit, session, true).disabled, true);
  assert.deepEqual(keepQueueEdit(edit), { text: 'before\nafter', references: [reference] });
  assert.equal(draft.text, 'before');
  assert.equal(session.queue[1].text, 'item');
});

test('one composer control follows the live turn, sendable content and selected mode', () => {
  const session = { activeTurnId: 'T1', turns: [{ id: 'T1', status: 'running' }], queue: [] };
  const blank = { text: '  ', references: [] };
  const text = { ...blank, text: 'new constraint' };
  const ref = { ...blank, references: [{ kind: 'file', path: 'plan.txt' }] };
  const selected = (draft, live = session) => composerButtons(draft, live, true, undefined, false, 'T1');
  assert.equal(composerButtons(blank, undefined, true).disabled, true);
  assert.equal(composerButtons(text, undefined, true).action, 'send');
  assert.equal(selected(blank).action, 'stop');
  assert.equal(selected(blank).canSend, false);
  assert.equal(composerButtons(blank, session, false, undefined, true).disabled, false);
  for (const draft of [text, ref]) {
    const state = composerButtons(draft, session, true);
    assert.equal(state.action, 'queue');
    assert.deepEqual(state.menu, ['queue', 'steer', 'stop']);
    assert.equal(selected(draft).action, 'steer');
    assert.equal(selected(draft, { activeTurnId: 'T2', turns: [{ id: 'T2', status: 'running' }] }).action, 'queue');
    assert.equal(selected(draft, { turns: [] }).action, 'send');
  }
  assert.equal(composerButtons(text, session, false).disabled, true);
  assert.equal(composerButtons(text, session, true, undefined, true).disabled, true);
  assert.equal(selected(text, { turns: [], queuePaused: true }).action, 'queue');
  assert.equal(selected(blank, { turns: [], goal: { checkingTurnId: 'check' } }).action, 'stop');
  assert.deepEqual(selected({ ...text, replace: {} }).menu, ['stop']);
  assert.equal(selected({ ...text, submission: {} }).action, 'retry');
  assert.deepEqual(selected({ ...text, submission: {} }).menu, ['stop']);
  for (const phase of ['sending', 'stopping']) {
    const state = composerButtons(text, session, true, phase);
    assert.equal(state.action, phase);
    assert.equal(state.disabled, true);
    assert.deepEqual(state.menu, []);
  }
  session.turns[0].status = 'waiting';
  assert.equal(selected(text).action, 'stop');
  session.turns[0].status = 'stopping';
  assert.equal(selected(text).disabled, true);
  assert.deepEqual(selected(text).menu, []);
});

test('an empty goal input cannot stop a running turn and a pending goal has its own status', () => {
  const session = { activeTurnId: 'busy', turns: [{ id: 'busy', status: 'running' }] };
  const draft = { directive: 'goal', text: '', references: [{ kind: 'file', path: 'file.md' }] };
  const empty = composerButtons(draft, session, true);
  assert.equal(empty.action, 'send');
  assert.equal(empty.disabled, true);
  const ready = composerButtons({ ...draft, text: 'Finish' }, session, true);
  assert.equal(ready.action, 'queue');
  assert.deepEqual(ready.menu, ['stop']);
  session.goal = { status: 'active', pendingRequestId: 'pending' };
  assert.equal(goalStateLabel(session), 'goalQueued');
  session.goal.status = 'paused';
  assert.equal(goalStateLabel(session), 'goalPaused');
});

test('receipt confirmation preserves a revised draft and never resends on a successful lookup', async () => {
  const receipt = { sessionId: 'chat', requestId: 'request', submissionId: 'accepted-revision', state: 'active' };
  let sends = 0;
  const confirmed = await confirmSubmission(async signal => {
    assert.equal(signal.aborted, false);
    sends++;
    throw new TypeError('The response was lost');
  }, async () => receipt);
  assert.equal(confirmed, receipt);
  assert.equal(sends, 1);
  const prior = { text: 'Original draft', references: [], submission: { ...receipt, mode: 'send' } };
  const next = prepareSubmission(prior, 'steer', () => 'new-revision', undefined, undefined, 'turn');
  const revised = submittingDraft(prior, next);
  assert.equal(next.requestId, receipt.requestId);
  assert.equal(revised.pendingRequestId, receipt.requestId);
  assert.notEqual(next.submissionId, receipt.submissionId);
  await confirmSubmission(async () => { assert.fail('An accepted request must not be sent again') },
    async () => receipt, { reconcile: true });
});

test('a diagnostic view shows new live notices only on the same runtime and session', () => {
  const view = new SessionDiagnosticView();
  const source = (boot, sequence) => {
    const observedAt = Date.now() - 600_000;
    return { cursor: { tree: 'runtime', boot, sequence }, diagnostics: { observedAt, sequence,
      notices: [{ code: 'fixture', level: 'error', message: 'Live notice', scope: { sessionId: 'chat' },
        sequence, expiresAt: observedAt + 15_000 }] } };
  };
  const initial = source('boot-1', 1);
  const next = source('boot-1', 2);
  view.open('chat', initial);
  assert.equal(view.recent('chat', initial), undefined);
  assert.equal(view.recent('chat', next).sequence, 2);
  view.dismiss(2);
  assert.equal(view.recent('chat', next), undefined);
  view.open(undefined, next);
  assert.equal(view.recent('chat', next), undefined);
  view.open('chat', next, initial);
  assert.equal(view.recent('chat', next).sequence, 2);
  const restarted = source('boot-2', 1);
  view.open('chat', restarted, initial);
  assert.equal(view.recent('chat', restarted), undefined);
});

test('conversation diagnostics retain failures by turn until recovery or reopening', () => {
  const view = new SessionDiagnosticView();
  const source = (sequence, notices = []) => ({
    cursor: { tree: 'runtime', boot: 'boot-1', sequence },
    diagnostics: { observedAt: Date.now(), sequence, notices },
  });
  const notice = (sequence, message, { level = 'error', code = 'round-failed', turnId = 'first', requestId = 'request' } = {}) => ({
    level, code, message, scope: { sessionId: 'chat', turnId, requestId }, sequence, expiresAt: Date.now() + 15_000,
  });
  const first = { id: 'first', status: 'failed', input: { requestId: 'request' } };
  const second = { id: 'second', status: 'running', input: { requestId: 'second-request' } };
  const session = { id: 'chat', turns: [first, second] };
  const firstError = notice(1, 'First failure');
  const retrying = notice(2, 'Retry in progress', { level: 'info', code: 'model-retrying', turnId: 'second', requestId: 'second-request' });
  view.open('chat', source(0));
  const active = view.forTurns(session, source(2, [firstError, retrying]));
  assert.equal(active.get('first')[0].message, 'First failure');
  assert.equal(active.get('second')[0].message, 'Retry in progress');
  const expired = view.forTurns(session, source(2));
  assert.equal(expired.get('first')[0].message, 'First failure');
  assert.equal(expired.has('second'), false);

  const report = view.retryFeedback('first');
  report(new Error('Retry request could not be sent'));
  assert.equal(view.forTurns(session, source(2)).get('first')[0].message, 'Retry request could not be sent');
  first.retryRequestId = 'retry';
  const retryError = notice(3, 'Retry failed with a new cause', { requestId: 'retry' });
  assert.equal(view.forTurns(session, source(3, [retryError])).get('first')[0].message, 'Retry failed with a new cause');
  first.status = 'complete';
  assert.equal(view.forTurns(session, source(3, [retryError])).has('first'), false);

  first.status = 'failed';
  const reopened = source(4, [notice(4, 'Failure before reopening', { requestId: 'retry' })]);
  assert.equal(view.forTurns(session, reopened).get('first')[0].message, 'Failure before reopening');
  view.open(undefined, reopened);
  report(new Error('Late response from the previous view'));
  assert.equal(view.forTurns(session, reopened).has('first'), false);
});

test('an operation notice stays live until its request clears it', async t => {
  const { start, release } = await import('../dist/tree/node_modules/@mokrew/growth.diagnostics/dist/index.js');
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const diagnostics = start();
  try {
    const scope = { sessionId: 'chat', turnId: 'turn', requestId: 'request' };
    diagnostics.publish({ scope, code: 'model-retrying', level: 'info', message: 'Retrying', untilCleared: true });
    diagnostics.publish({ scope, code: 'warning', level: 'warning', message: 'Temporary warning' });
    now += 30_000;
    assert.deepEqual(diagnostics.snapshot().notices.map(notice => notice.code), ['model-retrying']);
    assert.equal(diagnostics.forRequest('request')?.code, 'model-retrying');
    diagnostics.clear(scope, 'model-retrying');
    assert.deepEqual(diagnostics.snapshot().notices, []);
  } finally { release(diagnostics) }
});

test('model attempts bound first response, idle output and total time and follow user cancellation', async () => {
  const { requestModelAttempt } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/model-attempt.js');
  const signal = new AbortController().signal;
  const options = { signal };
  const policy = { firstResponse: 12, streamIdle: 12, total: 100, retryDelay: 0, maximumRetryWait: 15 };
  const untilAbort = signal => new Promise((_resolve, reject) => signal.addEventListener('abort', () => reject(signal.reason), { once: true }));
  let tries = 0;
  await assert.rejects(requestModelAttempt(({ signal }) => { tries++; return untilAbort(signal) }, options, undefined, policy),
    error => error.code === 'model-timeout' && error.message.includes('首次响应'));
  assert.equal(tries, 2);
  tries = 0;
  await assert.rejects(requestModelAttempt(({ onModelProgress, signal }) => {
    tries++;
    onModelProgress(true);
    return untilAbort(signal);
  }, options, undefined, policy), /长时间没有进展/u);
  assert.equal(tries, 1);
  await assert.rejects(requestModelAttempt(({ onModelProgress, signal }) => {
    onModelProgress(true);
    return untilAbort(signal);
  }, options, undefined, { ...policy, streamIdle: 100, total: 8 }), /单次模型请求已超时/u);
  await assert.rejects(requestModelAttempt(async () => {
    throw new DiagnosticError('model-rate-limit', 'Wait for the rate limit', true, 5_000);
  }, options, () => assert.fail('Retry-After exceeds the automatic wait limit'), policy), /rate limit/u);
  const cancel = new AbortController();
  const cancelled = requestModelAttempt(({ signal }) => untilAbort(signal), { signal: cancel.signal }, undefined, policy);
  cancel.abort(new Error('Canceled by user'));
  await assert.rejects(cancelled, /Canceled by user/u);
});

test('an OpenAI-compatible stream can finish with its DONE marker', async () => {
  const select = { providerId: 'fixture', modelId: 'chat' };
  const model = { id: 'chat', label: 'Chat', thinking: {} };
  const signal = new AbortController().signal;
  const reply = await complete(budgetEndpoint, undefined, model, { select, system: '', messages: [], tools: [], signal },
    async () => new Response('data: {"choices":[{"delta":{"content":"Reply"}}]}\n\ndata: [DONE]\n\n',
      { headers: { 'content-type': 'text/event-stream' } }));
  assert.equal(reply.text, 'Reply');
});

test('appearance keeps a saved conversation size and validates each typography preference independently', () => {
  const prior = { language: 'en', theme: 'light', conversationSize: 17 };
  assert.deepEqual(readAppearance({ runtime: { appearance: prior } }), { ...defaultAppearance, ...prior });
  const patch = appearancePatch({ uiSize: 16, editorSize: 21, terminalSize: 18, editorFont: 'sarasa', editorLigatures: false });
  assert.deepEqual(readAppearance({ runtime: { appearance: { ...prior, ...patch } } }), { ...defaultAppearance, ...prior, ...patch });
  assert.deepEqual(appearancePatch({ terminalSize: 19 }), { terminalSize: 19 });
  for (const bad of [{ uiSize: 99 }, { conversationSize: 11 }, { editorSize: 12.5 }, { terminalSize: '18' },
    { editorFont: 'missing' }, { editorLigatures: 'false' }]) assert.throws(() => appearancePatch(bad));
});

test('home prompts use language fallbacks while bound prompts require their original ID and language', async () => {
  const entry = { id: 'review', name: 'Reviewer', variants: [{ language: 'en' }, { language: 'zh' }] };
  const state = { templates: [entry] };
  assert.equal(systemPromptOption(entry, 'zh-CN').language, 'zh');
  assert.equal(selectedSystemPrompt(state, undefined, entry.id, 'en-US').language, 'en');
  assert.equal(systemPromptOption(entry, 'fr').language, 'en');
  assert.equal(systemPromptOption({ ...entry, variants: [] }).available, false);
  const session = { template: { id: entry.id, name: entry.name, language: 'zh-CN' }, promptLanguage: 'en-US' };
  const missing = selectedSystemPrompt(state, session, 'another');
  assert.equal(missing.id, entry.id);
  assert.equal(missing.available, false);
  assert.equal(await readSystemPrompt(missing, 'en-US', () => assert.fail('No fallback for a missing bound language')), undefined);
  entry.variants.push({ language: 'zh-CN' });
  const chosen = selectedSystemPrompt(state, session);
  assert.equal(chosen.available, true);
  assert.equal(await readSystemPrompt(chosen, 'en-US', async args => ({ ...args, language: 'en' })), undefined);
  assert.equal(await readSystemPrompt(chosen, 'en-US', async args => ({ ...args, id: 'same-name' })), undefined);
  assert.deepEqual(await readSystemPrompt(chosen, 'en-US', async args => args), { id: 'review', language: 'zh-CN' });
});

test('prompt templates render named variables and nested conditionals with local syntax errors', async () => {
  const { compilePrompt, promptVariables } = await import('../dist/tree/node_modules/@mokrew/growth.templates/dist/prompt-template.js');
  const template = compilePrompt('\\{{ literal }} {{ workspace.name }} {{#if workspace.virtual}}virtual{{else}}'
    + '{{#if workspace.path}}{{ workspace.path }}{{else}}none{{/if}}{{/if}} [{{ session.id }}]');
  const values = { 'workspace.name': 'test1', 'workspace.virtual': false, 'workspace.path': '/work/test1', 'session.id': 'sample' };
  assert.equal(template(values), '{{ literal }} test1 /work/test1 [sample]');
  assert.equal(template({ ...values, 'workspace.path': null }), '{{ literal }} test1 none [sample]');
  assert.equal(template({ ...values, 'workspace.virtual': true }), '{{ literal }} test1 virtual [sample]');
  assert.throws(() => compilePrompt('text\n{{ workspace }}'), /第 2 行 未知模板变量 workspace/u);
  assert.throws(() => compilePrompt('{{#if workspace.virtual}}virtual'), /if 分支缺少/u);
  assert.throws(() => compilePrompt('{{else}}'), /else 需要对应的 if 分支/u);
  assert.throws(() => compilePrompt('{{ workspace.name'), /模板标记缺少/u);
  assert.ok(promptVariables('en-US').some(variable => variable.name === 'workspace.virtual'
    && variable.type === 'boolean' && variable.description.includes('virtual')));
});

test('model request budgets apply the actual output cap and independent input limit', () => {
  const model = { id: 'fixture', label: 'Fixture', contextWindow: 128_000, inputLimit: 120_000, outputLimit: 32_000,
    thinking: { outputTokensByLevel: { high: 16_384 } } };
  assert.deepEqual(requestBudget(budgetEndpoint, model), { inputBudget: 92_400, outputBudget: 32_000 });
  assert.deepEqual(requestBudget(budgetEndpoint, model, { level: 'high' }), { inputBudget: 108_016, outputBudget: 16_384 });
  assert.deepEqual(requestBudget(budgetEndpoint, model, undefined, { outputTokens: 40_000 }),
    { inputBudget: 92_400, outputBudget: 32_000 });
  assert.deepEqual(requestBudget(budgetEndpoint, { ...model, contextWindow: undefined, inputLimit: 64_000 }, { level: 'high' }),
    { inputBudget: 62_080, outputBudget: 16_384 });
  assert.deepEqual(requestBudget(budgetEndpoint, { ...model, contextWindow: 8192, inputLimit: undefined }),
    { inputBudget: 5898, outputBudget: 2048 });
  assert.deepEqual(requestBudget(budgetEndpoint, { id: 'unknown', label: 'Unknown', thinking: {} }),
    { inputBudget: 23_592, outputBudget: 8192 });
  assert.deepEqual(requestBudget(budgetEndpoint, model, { level: 'high' }, { inputTokens: 115_000 }),
    { inputBudget: 115_000, outputBudget: 9400 });
  assert.throws(() => requestBudget(budgetEndpoint, model, undefined, { inputTokens: 117_000 }),
    { code: 'context-budget' });

  const anthropic = { url: 'https://api.anthropic.com/v1', protocol: 'anthropic-messages' };
  const thinking = { budget: 12_000 };
  const summary = requestBudget(anthropic, model, thinking, { summaryTokens: 512 });
  assert.deepEqual(summary, { inputBudget: 111_888, outputBudget: 12_512 });
  const { body } = requestFor(anthropic, model, { select: { thinking }, system: '', messages: [], tools: [], budget: summary.outputBudget });
  assert.equal(body.max_tokens, 12_512);
  assert.deepEqual(body.thinking, { type: 'enabled', budget_tokens: 12_000 });
  assert.deepEqual(requestBudget(anthropic, model, { ...thinking, mode: 'auto' }), { inputBudget: 92_400, outputBudget: 32_000 });
  assert.throws(() => requestBudget(anthropic, model, thinking, { outputTokens: 12_000 }), /无法容纳思考额度/);
});

test('DeepSeek reserves the documented generation allowance for the selected thinking setting', () => {
  const endpoint = providerCatalog.presets.find(preset => preset.id === 'deepseek');
  const flash = endpoint.models.find(model => model.id === 'deepseek-flash');
  assert.equal(flash.contextWindow, 1_048_576);
  assert.equal(flash.outputLimit, 393_216);
  for (const [thinking, outputBudget] of [[undefined, 65_536], [{ level: 'low' }, 65_536], [{ level: 'high' }, 65_536],
    [{ level: 'max' }, 131_072], [{ level: 'none' }, 8192], [{ mode: 'off' }, 8192]]) {
    const planned = requestBudget(endpoint, flash, thinking, { inputTokens: 26_000 });
    assert.deepEqual(planned, { inputBudget: flash.contextWindow - 16_000 - outputBudget, outputBudget });
    const { body } = requestFor(endpoint, flash, { ...base, select: { ...selection, thinking }, budget: planned.outputBudget });
    assert.equal(body.max_tokens, outputBudget);
    assert.equal(body.stream_options.include_usage, true);
  }
  assert.equal(requestBudget(endpoint, flash, undefined, { outputTokens: 400_000 }).outputBudget, 393_216);
  assert.equal(requestBudget(endpoint, flash, undefined, { summaryTokens: 512 }).outputBudget, 65_536);
  assert.equal(requestBudget(endpoint, flash, { level: 'none' }, { summaryTokens: 512 }).outputBudget, 512);
});

test('title budgets allow for adaptive or fixed reasoning and keep the visible allowance small', () => {
  const endpoint = providerCatalog.presets.find(preset => preset.id === 'deepseek');
  const flash = endpoint.models.find(model => model.id === 'deepseek-flash');
  const title = { summaryTokens: 64, adaptiveThinkingTokens: 1024 };
  assert.equal(requestBudget(endpoint, flash, undefined, title).outputBudget, 1088);
  assert.equal(requestBudget(endpoint, flash, { level: 'max' }, title).outputBudget, 1088);
  assert.equal(requestBudget(endpoint, flash, { level: 'none' }, title).outputBudget, 64);
  assert.equal(requestBudget(endpoint, flash, { mode: 'off' }, title).outputBudget, 64);
  const defaultOff = { ...flash, thinking: { ...flash.thinking, defaultLevel: 'none' } };
  assert.equal(requestBudget(endpoint, defaultOff, { mode: 'on' }, title).outputBudget, 1088);
  const separate = { ...flash, thinking: { ...flash.thinking, budgetOutsideOutput: true, budget: { max: 4096 } } };
  assert.equal(requestBudget(endpoint, separate, undefined, title).outputBudget, 64);
  const anthropic = { url: 'https://api.anthropic.com/v1', protocol: 'anthropic-messages' };
  assert.equal(requestBudget(anthropic, flash, { budget: 12_000 }, title).outputBudget, 12_064);
});

test('a reduced shared context window applies to conversation, compression and output recovery', () => {
  const endpoint = providerCatalog.presets.find(preset => preset.id === 'deepseek');
  const flash = endpoint.models.find(model => model.id === 'deepseek-flash');
  const windowLimit = 256_000;
  const defaultBudget = { inputBudget: 182_784, outputBudget: 65_536 };
  assert.deepEqual(requestBudget(endpoint, flash, undefined, { windowLimit }), defaultBudget);
  assert.deepEqual(requestBudget(endpoint, flash, undefined, { windowLimit, summaryTokens: 512 }), defaultBudget);
  assert.deepEqual(requestBudget(endpoint, flash, undefined, { windowLimit, inputTokens: 100_000, outputTokens: 200_000 }),
    { inputBudget: 100_000, outputBudget: 148_320 });
  assert.throws(() => requestBudget(endpoint, flash, undefined, { windowLimit, inputTokens: 250_000 }), { code: 'context-budget' });

  const qwen = providerCatalog.presets.find(preset => preset.id === 'qwen');
  const max = qwen.models.find(model => model.id === 'qwen4-max');
  assert.deepEqual(requestBudget(qwen, max, undefined, { windowLimit }), { inputBudget: 216_320, outputBudget: 32_000 });
  assert.equal(requestBudget(qwen, max).outputBudget, 262_144);
});

test('built-in model budgets use provider-specific limits and the supported request field', () => {
  const cases = [
    ['kimi', 'kimi-k3', 901_504, 131_072, body => body.max_completion_tokens],
    ['qwen', 'qwen3.8-max', 852_928, 131_072, body => body.max_completion_tokens],
    ['glm', 'glm-5.3-flash', 918_464, 65_536, body => body.max_tokens],
    ['minimax', 'MiniMax-M4', 952_000, 32_000, body => body.max_tokens],
    ['openai', 'gpt-5.4-mini', 263_840, 32_000, body => body.max_output_tokens],
    ['anthropic', 'claude-sonnet-5-5', 952_000, 32_000, body => body.max_tokens],
    ['gemini', 'gemini-3.5-flash-lite', 1_032_576, 65_536, body => body.generationConfig.maxOutputTokens],
    ['spark', 'generalv3.5', 7946, 4096, body => body.max_tokens],
    ['groq', 'openai/gpt-oss-120b', 95_139, 32_000, body => body.max_completion_tokens],
  ];
  for (const [id, modelId, inputBudget, outputBudget, outputField] of cases) {
    const endpoint = providerCatalog.presets.find(preset => preset.id === id);
    const model = endpoint.models.find(model => model.id === modelId);
    assert.deepEqual(requestBudget(endpoint, model), { inputBudget, outputBudget }, id);
    assert.equal(outputField(requestFor(endpoint, model, { ...base, budget: outputBudget }).body), outputBudget, id);
  }
  for (const [id, modelId, expected] of [
    ['groq', 'openai/gpt-oss-120b', 65_536], ['cerebras', 'gpt-oss-120b', 40_960],
  ]) {
    const endpoint = providerCatalog.presets.find(preset => preset.id === id);
    const model = endpoint.models.find(model => model.id === modelId);
    assert.equal(requestBudget(endpoint, model, undefined, { outputTokens: 100_000 }).outputBudget, expected);
  }
});

test('Qwen applies the selected mode ceiling and SiliconFlow reserves thinking separately from the answer', () => {
  for (const id of ['qwen', 'qwen-token-plan']) {
    const endpoint = providerCatalog.presets.find(preset => preset.id === id);
    const model = endpoint.models.find(model => model.id === 'qwen4-max');
    const thinking = { mode: 'off' };
    const disabled = requestBudget(endpoint, model, thinking, { outputTokens: 400_000 });
    assert.equal(requestBudget(endpoint, model).outputBudget, 262_144);
    assert.deepEqual(disabled, { inputBudget: 852_928, outputBudget: 131_072 });
    assert.equal(requestBudget(endpoint, { ...model, outputLimit: 16_000 }, thinking).outputBudget, 16_000);
    const { body } = requestFor(endpoint, model, { ...base, select: { ...selection, thinking }, budget: disabled.outputBudget });
    assert.equal(body.enable_thinking, false);
    assert.equal(body.max_completion_tokens, 131_072);
    assert.equal(body.max_tokens, undefined);
  }
  const endpoint = providerCatalog.presets.find(preset => preset.id === 'siliconflow');
  const model = endpoint.models[0];
  assert.deepEqual(requestBudget(endpoint, model), { inputBudget: 69_744, outputBudget: 24_558 });
  assert.deepEqual(requestBudget(endpoint, model, { mode: 'off' }), { inputBudget: 95_070, outputBudget: 32_000 });
  const thinking = { mode: 'on', budget: 4000 };
  const { inputBudget, outputBudget } = requestBudget(endpoint, model, thinking, { inputTokens: 120_000 });
  assert.deepEqual({ inputBudget, outputBudget }, { inputBudget: 120_000, outputBudget: 3070 });
  const { body } = requestFor(endpoint, model, { ...base, select: { ...selection, thinking }, budget: outputBudget });
  assert.equal(body.max_tokens, 3070);
  assert.equal(body.thinking_budget, 4000);
});

test('workspace files recognize image and PDF signatures and keep legacy text data when saving', () => {
  assert.deepEqual(fileKind('scan', Buffer.from('89504e470d0a1a0a', 'hex')), { kind: 'image', mime: 'image/png' });
  assert.deepEqual(fileKind('report', Buffer.from('%PDF-1.7')), { kind: 'document', format: 'pdf' });
  assert.deepEqual(fileKind('archive.ZIP', Buffer.from('504b0304', 'hex')), { kind: 'unsupported' });
  assert.deepEqual(fileKind('logo.svg', Buffer.from('<svg/>')), { kind: 'text' });
  for (const [body, charset] of [['中文样本\r\n', 'gbk'], ['中文測試\r\n', 'big5'],
    ['日本語の例\r\n', 'shift_jis'], ['안녕하세요\r\n', 'euc-kr'], ['Café coût € reçu\r\n', 'windows-1252']]) {
    const source = iconv.encode(body, charset);
    assert.equal(decoded(source).text, body);
    assert.deepEqual(encoded(body, source, charset), source);
  }
  const utf16 = Buffer.from('no byte order mark\r\n', 'utf16le');
  assert.equal(decoded(utf16).encoding, 'utf-16le');
  assert.deepEqual(encoded('changed\n', utf16), Buffer.from('changed\r\n', 'utf16le'));
  assert.throws(() => encoded('字\n', Buffer.from('sample\n'), 'windows-1252'), /无法用 Windows-1252 保存/u);
});

test('the eight graphical Docks show singleton windows and retain assignments when a window is hidden', () => {
  const show = (layout, window, dock) => changeWindowLayout(layout, { type: 'show', window, dock });
  let layout = initialWindowLayout();
  assert.deepEqual(layout.docks.map(dock => dock.id), dockNumbers);
  assert.equal(occupiedDocks(layout).length, 2);
  layout = show(layout, 'files');
  assert.equal(layout.docks[0].window, 'files');
  assert.equal(layout.assignments.sessions, 1);
  layout = show(layout, 'search', 8);
  assert.equal(layout.docks[7].window, 'search');
  assert.equal(layout.docks[0].window, 'files');
  layout = show(layout, 'search', 1);
  assert.equal(layout.docks[0].window, 'search');
  assert.equal(layout.docks[7].window, undefined);
  layout = changeWindowLayout(layout, { type: 'hide', docks: [1] });
  assert.equal(layout.docks[0].window, undefined);
  layout = show(layout, 'files');
  assert.equal(layout.docks[0].window, 'files');
  assert.deepEqual(displayedDocks(layout, true).map(dock => dock.window), ['files']);
  for (const [index, window] of ['sessions', 'session', 'editor', 'terminal', 'browser', 'files', 'search', 'archived'].entries()) {
    layout = show(layout, window, dockNumbers[index]);
  }
  assert.equal(occupiedDocks(layout).length, 8);
  const before = structuredClone(layout.docks.map(dock => dock.rect));
  layout = show(layout, 'growth', 2);
  assert.equal(layout.docks[1].window, 'growth');
  layout = show(layout, 'session');
  assert.deepEqual(occupiedDocks(layout).map(dock => dock.rect), before);
  layout = changeWindowLayout(layout, { type: 'resize', dock: 1, direction: 'right', delta: 500, minimum: 600 });
  assert.ok(validWindowLayout(layout));
  assert.equal(occupiedDocks(layout).length, 8);
});

test('restoring the graphical default layout resets resized Docks, window assignments and maximization', () => {
  const defaults = initialWindowLayout(1818);
  let layout = changeWindowLayout(defaults, { type: 'resize', dock: 1, direction: 'right', delta: 500, minimum: 600 });
  layout = changeWindowLayout(layout, { type: 'show', window: 'editor', dock: 8 });
  layout = changeWindowLayout(layout, { type: 'maximize', dock: 8 });
  assert.equal(layout.maximized, 8);
  assert.equal(layout.assignments.editor, 8);
  const restored = changeWindowLayout(layout, { type: 'reset', sideWidth: 1818 });
  assert.deepEqual(restored, defaults);
});

test('new left-pane windows are added to saved layouts without changing Dock geometry or assignments', () => {
  let saved = initialWindowLayout(1818);
  saved = changeWindowLayout(saved, { type: 'show', window: 'editor', dock: 8 });
  saved = changeWindowLayout(saved, { type: 'maximize', dock: 8 });
  delete saved.assignments.approvals;
  delete saved.assignments.skills;
  const upgraded = upgradeWindowLayout(JSON.parse(JSON.stringify(saved)));
  assert.deepEqual(upgraded, { ...saved, assignments: { ...saved.assignments, approvals: 1, skills: 1 } });
  assert.ok(validWindowLayout(upgraded));
  let layout = changeWindowLayout(upgraded, { type: 'show', window: 'approvals' });
  assert.equal(layout.docks[0].window, 'approvals');
  layout = changeWindowLayout(layout, { type: 'show', window: 'approvals', dock: 7 });
  assert.equal(occupiedDocks(layout).filter(dock => dock.window === 'approvals').length, 1);
  assert.equal(layout.docks[6].window, 'approvals');
  layout = changeWindowLayout(layout, { type: 'show', window: 'skills' });
  assert.equal(layout.docks[0].window, 'skills');
  layout = changeWindowLayout(layout, { type: 'show', window: 'skills', dock: 5 });
  assert.equal(occupiedDocks(layout).filter(dock => dock.window === 'skills').length, 1);
  assert.equal(layout.docks[4].window, 'skills');
  assert.equal(layout.docks.length, 8);
  const resaved = JSON.parse(JSON.stringify(layout));
  assert.deepEqual(upgradeWindowLayout(resaved), resaved);
});

test('the default right column stacks the editor above the terminal in either opening order and folds vacant Docks', () => {
  const show = (layout, window) => changeWindowLayout(layout, { type: 'show', window });
  const hide = (layout, dock) => changeWindowLayout(layout, { type: 'hide', docks: [dock] });
  const fresh = initialWindowLayout(1818);
  const terminalFirst = show(fresh, 'terminal');
  assert.equal(terminalFirst.docks[3].rect.height, extent);
  assert.ok(terminalFirst.docks[3].rect.x > terminalFirst.docks[1].rect.x);
  const layout = show(terminalFirst, 'editor');
  assert.deepEqual(layout.docks, show(show(fresh, 'editor'), 'terminal').docks);
  const [center, editor, terminal] = layout.docks.slice(1, 4).map(dock => dock.rect);
  assert.equal(center.height, extent);
  assert.equal(editor.x, terminal.x);
  assert.equal(editor.width, terminal.width);
  assert.equal(editor.y + editor.height, terminal.y);
  assert.equal(terminal.y + terminal.height, extent);
  const onlyTerminal = hide(layout, 3);
  assert.equal(onlyTerminal.docks[3].rect.height, extent);
  assert.equal(occupiedDocks(onlyTerminal).length, 3);
  assert.deepEqual(show(onlyTerminal, 'editor').docks, layout.docks);
  const onlyEditor = hide(layout, 4);
  assert.equal(onlyEditor.docks[2].rect.height, extent);
  assert.deepEqual(show(onlyEditor, 'terminal').docks, layout.docks);
  assert.equal(occupiedDocks(hide(onlyEditor, 3)).length, 2);

  const legacy = structuredClone(layout);
  delete legacy.version;
  legacy.docks[1].rect.height = 7000;
  legacy.docks[2].rect.height = extent;
  legacy.docks[3].rect = { ...legacy.docks[1].rect, y: 7000, height: 3000 };
  const migrated = upgradeWindowLayout(legacy);
  assert.ok(validWindowLayout(legacy) && validWindowLayout(migrated));
  assert.deepEqual(migrated.docks, layout.docks);
});

test('editor tab identity allows separate drafts of one file in two sessions', () => {
  const file = { type: 'editor', resource: '/fixture/shared.md', workspaceId: 'project', name: 'shared.md' };
  assert.notEqual(tabKey({ ...file, sessionId: 'first' }), tabKey({ ...file, sessionId: 'second' }));
  assert.equal(tabKey(file), JSON.stringify(['editor', '/fixture/shared.md', 'project']));
});

test('legacy graphical layouts merge two file panes into the one focused editor window', () => {
  const first = { type: 'editor', resource: '/fixture/a.md', name: 'a.md' };
  const second = { type: 'document', resource: 'doc-b', name: 'b.docx' };
  let old = initialLayout();
  old = changeLayout(old, { type: 'open', tab: { type: 'search', name: 'Search' }, placement: 'default' });
  old = changeLayout(old, { type: 'open', tab: first, placement: 'default' });
  old = changeLayout(old, { type: 'open', tab: second, placement: 'default' });
  old = changeLayout(old, { type: 'split', target: old.focus, direction: 'right', tab: second });
  const migrated = importWindowLayout(old);
  assert.ok(validWindowLayout(migrated));
  assert.deepEqual(occupiedDocks(migrated).map(dock => dock.window), ['search', 'session', 'editor']);
  assert.equal(migrated.focus, migrated.assignments.editor);
  assert.equal(migrated.assignments.sessions, migrated.assignments.search);
});

test('moving the editor back out of the center restores the dimensions of the three graphical Docks', () => {
  const show = (layout, window, dock) => changeWindowLayout(layout, { type: 'show', window, dock });
  const original = show(initialWindowLayout(1818), 'editor');
  let layout = show(original, 'editor', 2);
  layout = show(layout, 'editor', 3);
  layout = show(layout, 'session');
  assert.deepEqual(occupiedDocks(layout), occupiedDocks(original));
});

test('restoring a Dock places it without reducing a neighboring window to a sliver', () => {
  const layout = initialWindowLayout(1818);
  layout.docks[4].rect = { x: 1848, y: 0, width: extent - 1848, height: extent };
  const restored = changeWindowLayout(layout, { type: 'show', window: 'editor', dock: 5 });
  assert.equal(occupiedDocks(restored).length, 3);
  assert.ok(occupiedDocks(restored).every(({ rect }) => Math.min(rect.width, rect.height) >= 600));
});

const selection = { providerId: 'fixture', modelId: 'fixture' };
const model = { id: 'fixture', label: 'fixture', thinking: { reasoning: true, levels: ['high'] } };
const base = { tools: [], system: 'fixture instructions', select: selection, budget: 1000,
  messages: [{ role: 'user', text: 'hello' }], signal: new AbortController().signal };
function provider(protocol, url = 'http://127.0.0.1:8080/v1') {
  return { id: 'fixture', name: 'fixture', url, protocol, models: [model], manualModels: [] };
}
function events(...frames) {
  return new Response(frames.map(event => 'data: ' + JSON.stringify(event) + '\n\n').join(''),
    { headers: { 'content-type': 'text/event-stream' } });
}

test('generation limits preserve final usage before discarding partial model steps across protocols', async () => {
  const cases = [
    ['openai-chat', 'length', [
      { choices: [{ finish_reason: 'length' }] },
      { choices: [], usage: { prompt_tokens: 2030, completion_tokens: 1000 } },
    ]],
    ['openai-responses', 'length', [
      { type: 'response.incomplete', response: { incomplete_details: { reason: 'max_output_tokens' },
        usage: { input_tokens: 2030, output_tokens: 1000 } } },
    ]],
    ['anthropic-messages', 'output', [
      { type: 'message_start', message: { usage: { input_tokens: 30, cache_read_input_tokens: 2000 } } },
      { type: 'content_block_start', index: 0, content_block: { type: 'tool_use', id: 'partial', name: 'file_write', input: {} } },
      { type: 'content_block_delta', index: 0, delta: { type: 'input_json_delta', partial_json: '{"path":' } },
      { type: 'content_block_stop', index: 0 },
      { type: 'message_delta', delta: { stop_reason: 'max_tokens' }, usage: { output_tokens: 1000 } },
    ]],
    ['gemini-generate', 'output', [
      { candidates: [{ finishReason: 'MAX_TOKENS' }],
        usageMetadata: { promptTokenCount: 2030, candidatesTokenCount: 200, thoughtsTokenCount: 800 } },
    ]],
  ];
  for (const [protocol, limit, frames] of cases) {
    await assert.rejects(complete(provider(protocol), undefined, model, base, async () => events(...frames)),
      error => error instanceof ModelLimitError && error.limit === limit && error.usage.input === 2030 && error.usage.output === 1000);
  }
});

const protocols = [
  {
    protocol: 'openai-chat', path: '/v1/chat/completions', key: 'authorization',
    call: [
      { choices: [{ delta: { tool_calls: [{ id: 'fixture-call', index: 0, function: { name: 'fixture_tool', arguments: '{"page":' } }] } }] },
      { choices: [{ delta: { tool_calls: [{ index: 0, function: { arguments: '1}' } }] }, finish_reason: 'tool_calls' }] },
    ],
    reply: [
      { choices: [{ delta: { reasoning_content: 'First ' } }] },
      { choices: [{ delta: { reasoning_content: 'check details.' } }] },
      { choices: [{ delta: { content: 'a' } }] },
      { choices: [{ delta: { content: 'b' }, finish_reason: 'stop' }], usage: { total_tokens: 42 } },
    ],
    thoughts: ['First ', 'First check details.'],
    paired: body => body.messages.at(-1).tool_call_id,
  },
  {
    protocol: 'openai-responses', path: '/v1/responses', key: 'authorization',
    call: [{ type: 'response.completed', response: { output: [{ type: 'function_call', call_id: 'fixture-call', name: 'fixture_tool', arguments: '{"page":1}' }] } }],
    reply: [
      { type: 'response.reasoning_summary_text.delta', output_index: 0, summary_index: 0, delta: 'First ' },
      { type: 'response.reasoning_summary_text.done', output_index: 0, summary_index: 0, text: 'First check details.' },
      { type: 'response.reasoning_summary_text.delta', output_index: 0, summary_index: 1, delta: 'Second item.' },
      { type: 'response.reasoning_summary_text.done', output_index: 0, summary_index: 1, text: 'Second item.' },
      { type: 'response.output_text.delta', delta: 'a' }, { type: 'response.output_text.delta', delta: 'b' },
      { type: 'response.completed', response: { output: [{ type: 'reasoning', encrypted_content: 'hidden', summary: [
        { type: 'summary_text', text: 'First check details.' }, { type: 'summary_text', text: 'Second item.' },
      ] }], usage: { total_tokens: 42 } } },
    ],
    thoughts: ['First ', 'First check details.', 'First check details.\n\nSecond item.'],
    paired: body => body.input.at(-1).call_id,
  },
  {
    protocol: 'anthropic-messages', path: '/v1/messages', key: 'x-api-key',
    call: [
      { type: 'content_block_start', index: 0, content_block: { type: 'tool_use', id: 'fixture-call', name: 'fixture_tool', input: {} } },
      { type: 'content_block_delta', index: 0, delta: { type: 'input_json_delta', partial_json: '{"page":1}' } },
      { type: 'content_block_stop', index: 0 }, { type: 'message_stop' },
    ],
    reply: [
      { type: 'content_block_start', index: 0, content_block: { type: 'thinking', thinking: 'First ' } },
      { type: 'content_block_delta', index: 0, delta: { type: 'thinking_delta', thinking: 'check details.' } },
      { type: 'content_block_delta', index: 0, delta: { type: 'signature_delta', signature: 'preserve signature' } },
      { type: 'content_block_start', index: 1, content_block: { type: 'redacted_thinking', data: 'preserve redacted' } },
      { type: 'content_block_start', index: 2, content_block: { type: 'text', text: '' } },
      { type: 'content_block_delta', index: 2, delta: { type: 'text_delta', text: 'a' } },
      { type: 'content_block_delta', index: 2, delta: { type: 'text_delta', text: 'b' } },
      { type: 'message_delta', usage: { total_tokens: 42 } }, { type: 'message_stop' },
    ],
    thoughts: ['First ', 'First check details.'],
    paired: body => body.messages.at(-1).content[0].tool_use_id,
  },
  {
    protocol: 'gemini-generate', path: '/v1/models/fixture:streamGenerateContent', key: 'x-goog-api-key',
    call: [{ candidates: [{ content: { parts: [{ functionCall: { id: 'fixture-call', name: 'fixture_tool', args: { page: 1 } }, thoughtSignature: 'preserve' }] }, finishReason: 'STOP' }] }],
    reply: [
      { candidates: [{ content: { parts: [{ text: 'First ', thought: true }] } }] },
      { candidates: [{ content: { parts: [{ text: 'check details.', thought: true, thoughtSignature: 'preserve' }] } }] },
      { candidates: [{ content: { parts: [{ text: 'a' }] } }] },
      { candidates: [{ content: { parts: [{ text: 'b' }] }, finishReason: 'STOP' }], usageMetadata: { totalTokenCount: 42 } },
    ],
    thoughts: ['First ', 'First check details.'],
    paired: body => {
      assert.equal(body.contents.at(-2).parts[0].thoughtSignature, 'preserve');
      return body.contents.at(-1).parts[0].functionResponse.id;
    },
  },
];

for (const spec of protocols) {
  test(spec.protocol + ' streams replies and reasoning separately and pairs native tool results', async () => {
    const config = provider(spec.protocol);
    const selected = await complete(config, 'fixture-token', model, base, async (url, request) => {
      assert.equal(url.pathname, spec.path);
      assert.match(request.headers.get(spec.key), /fixture-token/);
      for (const word of ['reasoning_effort', 'thinking', 'output_config']) assert.ok(!Object.hasOwn(JSON.parse(request.body), word));
      return events(...spec.call);
    });
    assert.deepEqual(selected.calls, [{ id: 'fixture-call', name: 'fixture_tool', input: { page: 1 } }]);
    assert.equal(selected.reasoning, undefined);
    const deltas = [];
    const thoughts = [];
    const answer = await complete(config, undefined, model, { ...base, onDelta: delta => deltas.push(delta),
      onReasoning: text => thoughts.push(text),
      messages: [...base.messages,
        { role: 'assistant', text: '', calls: selected.calls, continuation: selected.continuation },
        { role: 'tool', callId: 'fixture-call', name: 'fixture_tool', result: { ok: true, text: 'checked' } }],
    }, async (_url, init) => {
      assert.equal(init.headers.has(spec.key), false);
      assert.equal(spec.paired(JSON.parse(init.body)), 'fixture-call');
      return events(...spec.reply);
    });
    assert.equal(answer.text, 'ab');
    assert.equal(answer.usage.total, 42);
    assert.deepEqual(deltas, ['a', 'b']);
    assert.deepEqual(thoughts, spec.thoughts);
    assert.equal(answer.reasoning, spec.thoughts.at(-1));
  });
}

test('provider adapters accept the documented DeepSeek and MiniMax API roots', () => {
  const deepseek = provider('openai-chat', 'https://api.deepseek.com');
  const minimax = provider('anthropic-messages', 'https://api.minimaxi.com/anthropic');
  assert.equal(requestFor(deepseek, model, base).url.pathname, '/chat/completions');
  assert.equal(requestFor(minimax, model, base).url.pathname, '/anthropic/v1/messages');
});

test('one-shot reasoning stays separate from the reply and opaque continuation data', async () => {
  const response = await complete(provider('openai-responses'), undefined, model, base, async () => Response.json({ output: [
    { type: 'reasoning', summary: [], encrypted_content: 'hidden', content: [{ type: 'reasoning_text', text: 'Readable' }] },
    { type: 'message', content: [{ type: 'output_text', text: 'Answer' }] },
  ] }));
  assert.equal(response.reasoning, 'Readable');
  assert.equal(response.text, 'Answer');
  assert.equal(response.continuation.responsesItems[0].encrypted_content, 'hidden');
  const compatible = await complete(provider('openai-chat'), undefined, model, base, async () => Response.json({ choices: [
    { message: { content: 'Answer', reasoning: 'Readable' }, finish_reason: 'stop' },
  ] }));
  assert.equal(compatible.reasoning, 'Readable');
  assert.equal(compatible.text, 'Answer');
  assert.equal(compatible.continuation, undefined);
});

test('visible summaries are requested on supported native endpoints with thinking enabled', () => {
  const options = { ...base, onReasoning() {} };
  const openai = provider('openai-responses', 'https://api.openai.com/v1');
  const gemini = provider('gemini-generate', 'https://generativelanguage.googleapis.com/v1beta');
  const claude = provider('anthropic-messages', 'https://api.anthropic.com/v1');
  assert.deepEqual(requestFor(openai, model, options).body.reasoning, { summary: 'auto' });
  assert.equal(requestFor(openai, { ...model, thinking: { reasoning: false } }, options).body.reasoning, undefined);
  assert.equal(requestFor(provider('openai-responses'), model, options).body.reasoning, undefined);
  assert.deepEqual(requestFor(gemini, model, options).body.generationConfig.thinkingConfig, { includeThoughts: true });
  assert.deepEqual(requestFor(gemini, model, { ...options, select: { ...selection, thinking: { budget: 0 } } }).body.generationConfig.thinkingConfig,
    { thinkingBudget: 0 });
  assert.deepEqual(requestFor(claude, model, { ...options, select: { ...selection, thinking: { mode: 'auto' } } }).body.thinking,
    { type: 'adaptive', display: 'summarized' });
  assert.deepEqual(requestFor(claude, model, { ...options, select: { ...selection, thinking: { mode: 'off' } } }).body.thinking,
    { type: 'disabled' });
});

test('a native endpoint rejecting the optional reasoning summary still returns the answer', async () => {
  const openai = provider('openai-responses', 'https://api.openai.com/v1');
  const requests = [];
  const answer = await complete(openai, undefined, model, { ...base, onReasoning() {} }, async (_url, init) => {
    const body = JSON.parse(init.body);
    requests.push(body);
    if (body.reasoning?.summary) return Response.json({ error: { message: 'Organization verification is required to generate reasoning summaries.' } }, { status: 400 });
    return events({ type: 'response.output_text.delta', delta: 'Answer' }, { type: 'response.completed' });
  });
  assert.equal(answer.text, 'Answer');
  assert.equal(answer.reasoning, undefined);
  assert.equal(requests.length, 2);
  assert.deepEqual(requests[0].reasoning, { summary: 'auto' });
  assert.equal(requests[1].reasoning, undefined);
});

test('the built-in catalog defines provider endpoints, models and exact protocol options together', () => {
  const catalog = providerCatalog;
  assert.equal(new Set(catalog.presets.map(preset => preset.id)).size, catalog.presets.length);
  assert.ok(catalog.presets.every(preset => {
    const protocol = catalog.protocols.find(item => item.id === preset.protocol);
    return protocol?.requestPath.startsWith('/') && (preset.url || preset.urlExample)
      && new Set(preset.models.map(model => model.id)).size === preset.models.length
      && preset.models.every(model => model.id && model.thinking);
  }));

  const config = provider('openai-chat', 'https://api.deepseek.com');
  const models = catalogModels(config);
  assert.deepEqual(models.map(entry => entry.id), ['deepseek-flash', 'deepseek-v4-pro']);
  assert.deepEqual(models[0].thinking.levels, ['none', 'low', 'high', 'max']);
  assert.equal(catalogModels({ ...config, protocol: 'openai-responses' }).length, 0);
  assert.equal(catalogModels({ ...config, url: 'http://127.0.0.1:9000/v1', presetId: 'deepseek' })[0].id, 'deepseek-flash');
  assert.throws(() => validateSelection({ ...config, models }, { ...selection, modelId: 'deepseek-flash', thinking: { level: 'medium' } }), /deepseek-flash.*medium/);
  assert.equal(requestFor(config, model, { ...base, select: { ...selection, thinking: { level: 'high' } } }).body.reasoning_effort, 'high');
  assert.equal(modelRequestPath('gemini-generate', 'models/gemini-3.1-flash-lite'), '/models/gemini-3.1-flash-lite:streamGenerateContent');

  const router = provider('openai-chat', 'https://openrouter.ai/api/v1');
  const manual = { ...selection, modelId: 'custom/model', thinking: { level: 'high' } };
  const resolved = validateSelection(router, manual);
  assert.equal(resolved.thinking.levels, undefined);
  assert.deepEqual(requestFor(router, resolved, { ...base, select: manual }).body.reasoning, { effort: 'high' });
});

test('Dock presets preserve tabs, resize segmented edges, and fold and restore eight regions', () => {
  let state = initialLayout();
  const initialOrder = state.visible.flatMap(item => item.tabs).map(tabKey);
  assert.equal(state.visible[0].rect.width, extent / 4);
  for (let i = 0; i < 10; i++) state = changeLayout(state, { type: 'open', tab: { type: 'fixture', resource: String(i), name: String(i) } });
  const keys = state.visible.flatMap(item => item.tabs).map(tabKey).sort();
  for (const count of [1, 2, 4, 8]) {
    state = changeLayout(state, { type: 'preset', count });
    assert.equal(state.visible.length, count);
    assert.ok(validLayout(state));
    assert.deepEqual(state.visible.flatMap(item => item.tabs).map(tabKey).sort(), keys);
  }
  const first = state.visible[0];
  const below = state.visible[4];
  const resized = changeLayout(state, { type: 'resize', dock: first.id, direction: 'right', delta: 350, minimum: 700 });
  assert.equal(resized.visible[0].rect.width, first.rect.width + 350);
  assert.equal(resized.visible[4].rect.width, below.rect.width);
  const folded = changeLayout(resized, { type: 'fold', dock: first.id });
  assert.equal(folded.visible.length, 7);
  assert.equal(folded.folded[0].id, first.id);
  assert.deepEqual(folded.folded[0].tabs, first.tabs);
  const restored = changeLayout(folded, { type: 'restore', dock: first.id });
  assert.equal(restored.visible.length, 8);
  assert.equal(restored.focus, first.id);
  assert.equal(visibleDocks(restored, true).length, 1);
  assert.ok(initialOrder.every(key => keys.includes(key)));
  const popup = menuRect({ x: 97, y: 37, width: 0, height: 0 }, { width: 28, height: 10 },
    { x: 0, y: 0, width: 100, height: 40 }, { point: true });
  assert.ok(popup.x < 97 && popup.y < 37);
  assert.ok(popup.x + popup.width <= 100 && popup.y + popup.height <= 40);
});

test('the 14 graphical views open in their default regions with the same tiling in either opening order', () => {
  const groups = {
    left: ['sessions', 'files', 'search', 'skills', 'templates'],
    center: ['session', 'archived', 'settings'],
    right: ['editor', 'document', 'image', 'browser', 'webpage'],
    bottom: ['terminal'],
  };
  const rectangles = [];
  for (const prefs of [['left', 'center', 'right', 'bottom'], ['left', 'center', 'bottom', 'right']]) {
    let state = initialLayout();
    for (const position of prefs) for (const type of groups[position]) {
      const active = state.visible.find(dock => dock.id !== state.defaultDocks[position]);
      if (active) state = changeLayout(state, { type: 'focus', dock: active.id });
      state = changeLayout(state, { type: 'open', placement: 'default', tab: { type, name: type } });
      assert.equal(state.focus, state.defaultDocks[position], type);
      assert.ok(validLayout(state));
    }
    assert.equal(state.visible.length, 4);
    const byPosition = Object.fromEntries(Object.keys(groups).map(position =>
      [position, state.visible.find(dock => dock.id === state.defaultDocks[position]).rect]));
    assert.equal(byPosition.left.height, extent);
    assert.equal(byPosition.center.x, byPosition.left.width);
    assert.equal(byPosition.bottom.y, byPosition.center.height);
    assert.equal(byPosition.bottom.x, byPosition.center.x);
    assert.equal(byPosition.bottom.width, byPosition.center.width);
    assert.equal(byPosition.right.x, byPosition.center.x + byPosition.center.width);
    assert.equal(byPosition.right.height, extent);
    rectangles.push(byPosition);
  }
  assert.deepEqual(rectangles[0], rectangles[1]);
});

test('graphical tab placement preserves a moved tab and default Dock identities in saved layouts', () => {
  const doc = { type: 'document', resource: 'report', name: 'Report.docx', workspaceId: 'ws' };
  const other = { ...doc, resource: 'notes', name: 'Notes.docx' };
  const settings = { type: 'settings', name: 'Settings' };
  const open = (state, tab) => changeLayout(state, { type: 'open', placement: 'default', tab });
  let state = open(initialLayout(), doc);
  const { left, center, right } = state.defaultDocks;
  const { defaultDocks, ...oldLayout } = JSON.parse(JSON.stringify(state));
  const hydrated = withDefaultDocks(oldLayout);
  assert.deepEqual(hydrated.defaultDocks, defaultDocks);
  assert.deepEqual(hydrated.visible, oldLayout.visible);
  let customized = open(open(hydrated, { type: 'search', name: 'Search' }), settings);
  customized = changeLayout(customized, { type: 'move', source: left, target: right, tab: tabKey({ type: 'sessions' }) });
  customized = changeLayout(customized, { type: 'move', source: center, target: right, tab: tabKey({ type: 'session' }) });
  delete customized.defaultDocks;
  assert.deepEqual(withDefaultDocks(customized).defaultDocks, defaultDocks);
  state = open(hydrated, other);
  state = changeLayout(state, { type: 'move', source: right, target: left, tab: tabKey(doc) });
  state = open(state, settings);
  state = open(state, doc);
  assert.equal(state.focus, left);
  assert.equal(state.visible.find(dock => dock.id === left).active, tabKey(doc));
  state = changeLayout(state, { type: 'fold', dock: left });
  state = open(state, doc);
  assert.equal(state.focus, left);
  assert.equal(state.folded.length, 0);
  assert.ok(state.visible.find(dock => dock.id === left).tabs.some(tab => tab.type === 'sessions'));
  assert.equal(open(state, { ...doc, resource: 'new-doc' }).focus, right);
  state = showSession(state, { id: 'fresh', name: 'Fresh chat' }, 'default');
  assert.equal(state.focus, center);
  assert.ok(!state.visible.find(dock => dock.id === center).tabs.some(tab => tab.type === 'session' && !tab.resource));
  state = changeLayout(state, { type: 'close', dock: right, tab: tabKey(other) });
  assert.equal(state.defaultDocks.right, undefined);
  state = open(state, other);
  assert.notEqual(state.defaultDocks.right, right);
  assert.equal(state.focus, state.defaultDocks.right);
  state = changeLayout(state, { type: 'preset', count: 1 });
  assert.ok(validLayout(state));
  state = open(state, { ...doc, resource: 'after-preset' });
  assert.equal(state.visible.length, 1);
});

test('opening a default view at capacity uses a visible Dock until its region can be created', () => {
  let state = initialLayout();
  for (let i = 0; i < 6; i++) state = changeLayout(state, { type: 'open', tab: { type: 'fixture', resource: String(i), name: String(i) } });
  state = changeLayout(state, { type: 'preset', count: 8 });
  const tab = { type: 'document', resource: 'full', name: 'At capacity' };
  state = changeLayout(state, { type: 'open', placement: 'default', tab });
  assert.equal(state.visible.length, 8);
  assert.equal(state.focus, state.defaultDocks.center);
  assert.equal(state.defaultDocks.right, undefined);
  const spare = state.visible.find(dock => dock.tabs.every(tab => tab.type === 'fixture'));
  state = changeLayout(state, { type: 'close', dock: spare.id, tab: spare.active });
  state = changeLayout(state, { type: 'open', placement: 'default', tab: { ...tab, resource: 'another' } });
  assert.equal(state.visible.length, 8);
  assert.equal(state.focus, state.defaultDocks.right);
  assert.equal(state.visible.find(dock => dock.id === state.defaultDocks.center).active, tabKey(tab));
  assert.ok(validLayout(state));
});

test('Bedrock uses the configured deployment URL and model ID without a directory lookup', () => {
  const preset = providerCatalog.presets.find(item => item.id === 'bedrock');
  const native = provider(preset.protocol, preset.urlExample);
  assert.deepEqual(catalogModels({ ...native, presetId: 'bedrock' }), []);
  const configured = { ...model, id: 'custom-profile-id' };
  const { url, body } = requestFor(native, configured, base);
  assert.equal(url.hostname, 'bedrock-runtime.us-east-1.amazonaws.com');
  assert.equal(url.pathname, '/openai/v1/chat/completions');
  assert.equal(body.model, 'custom-profile-id');
});

test('Dock closes or folds across a pinwheel gap and can open from an empty workbench', () => {
  const rectangles = [
    [0, 0, 7000, 3000], [7000, 0, 3000, 7000], [3000, 7000, 7000, 3000],
    [0, 3000, 3000, 7000], [3000, 3000, 4000, 4000],
  ];
  const docks = rectangles.map(([x, y, width, height], index) => {
    const tabs = [{ type: 'fixture', name: 'Dock ' + index, resource: String(index) }];
    return { id: String(index), rect: { x, y, width, height }, tabs, active: tabKey(tabs[0]) };
  });
  let layout = { visible: docks, folded: [], focus: docks[4].id };
  assert.ok(validLayout(layout));
  layout = changeLayout(layout, { type: 'fold', dock: '4' });
  assert.equal(layout.visible.length, 4);
  assert.ok(validLayout(layout));
  assert.deepEqual(layout.folded[0].rect, docks[4].rect);
  for (const dock of [...layout.visible]) layout = changeLayout(layout, { type: 'fold', dock: dock.id });
  assert.deepEqual(layout.visible, []);
  assert.equal(layout.folded.length, 5);
  const restored = changeLayout(layout, { type: 'restore', dock: '4' });
  assert.equal(restored.visible[0].rect.width, extent);
  assert.equal(restored.visible[0].rect.height, extent);
  const opened = changeLayout(layout, { type: 'open', tab: docks[0].tabs[0] });
  assert.equal(opened.visible[0].active, docks[0].active);
  assert.deepEqual(layout.visible, []);
});

test('Dock applies the eight-region limit after a move and preserves a relocated session tab', () => {
  const makeTab = index => ({ type: 'fixture', resource: 'r' + index, name: 'View ' + index });
  let state = initialLayout();
  for (let i = 0; i < 6; i++) state = changeLayout(state, { type: 'open', tab: makeTab(i) });
  state = changeLayout(state, { type: 'preset', count: 8 });
  const original = structuredClone(state);
  const [source, target] = state.visible;
  assert.throws(() => changeLayout(state, { type: 'split', target: target.id, direction: 'down', tab: makeTab(6) }), /最多八个/);
  assert.deepEqual(state, original);
  state = changeLayout(state, { type: 'split', target: target.id, direction: 'up', ratio: 0.3, tab: source.tabs[0] });
  assert.equal(state.visible.length, 8);
  assert.ok(validLayout(state));
  assert.ok(!state.visible.some(item => item.id === source.id));
  const selected = state.visible.find(item => item.id === state.focus);
  state = changeLayout(state, { type: 'open', tab: makeTab(7) });
  state = changeLayout(state, { type: 'move', source: selected.id, tab: tabKey(makeTab(7)), target: selected.id, index: 0 });
  assert.equal(state.visible.find(item => item.id === selected.id).tabs[0].resource, makeTab(7).resource);
  const folded = changeLayout(state, { type: 'fold', dock: selected.id });
  const reopened = changeLayout(folded, { type: 'open', tab: makeTab(7) });
  assert.equal(reopened.folded[0].id, selected.id);
  assert.equal(reopened.folded[0].tabs.length, 1);
  assert.ok(reopened.visible.some(item => item.active === tabKey(makeTab(7))));
  let session = { id: 'session-fixture', name: 'Session fixture', workspaceId: 'a' };
  let workbench = showSession(initialLayout(), session);
  const sessionDock = workbench.focus;
  session = { ...session, name: 'Renamed fixture', workspaceId: 'b' };
  workbench = syncSessionTabs(workbench, [session]);
  workbench = showSession(workbench, session);
  assert.equal(workbench.focus, sessionDock);
  assert.deepEqual(workbench.visible.find(item => item.id === sessionDock).tabs, [{
    type: 'session', resource: session.id, name: 'Renamed fixture', workspaceId: 'b',
  }]);
  const max = changeLayout(workbench, { type: 'maximize', dock: sessionDock });
  assert.equal(visibleDocks(max, false)[0].id, sessionDock);
  const alternate = changeLayout(max, { type: 'focus', dock: max.visible[0].id });
  assert.equal(visibleDocks(alternate, false)[0].id, max.visible[0].id);
  const unmax = changeLayout(alternate, { type: 'maximize', dock: alternate.focus });
  assert.deepEqual(unmax.visible, workbench.visible);
});

test('the session tree groups active sessions by their current workspace and folds each branch independently', () => {
  const workspaces = [{ id: 'real', name: 'Real', path: '/fixture' }, { id: 'virtual', name: 'Virtual' }];
  const sessions = [
    { id: 'root', workspaceId: 'real' },
    { id: 'child', workspaceId: 'real', parentId: 'root' },
    { id: 'archived', archive: { workspaceId: 'virtual' } },
    { id: 'restored-child', workspaceId: 'virtual', parentId: 'archived' },
    { id: 'unassigned-child', parentId: 'root' },
  ];
  const rows = folds => sessionTreeRows(workspaces, sessions, new Set(folds)).map(row => [row.key, row.depth]);
  assert.deepEqual(rows([]), [
    ['workspace:real', 0], ['root', 1], ['child', 2], ['workspace:virtual', 0], ['restored-child', 1],
    ['workspace:', 0], ['unassigned-child', 1],
  ]);
  assert.deepEqual(rows(['root', 'workspace:virtual']), [
    ['workspace:real', 0], ['root', 1], ['workspace:virtual', 0], ['workspace:', 0], ['unassigned-child', 1],
  ]);
});

test('the archive tree keeps saved workspace groups and nests only archived children within a group', () => {
  const workspaces = [{ id: 'real', name: 'Renamed' }, { id: 'unused', name: 'Unused' }];
  const sessions = [
    { id: 'active', workspaceId: 'real' },
    { id: 'root', archive: { workspaceId: 'real', workspaceName: 'Old name' } },
    { id: 'child', parentId: 'root', archive: { workspaceId: 'real', workspaceName: 'Old name' } },
    { id: 'detached', parentId: 'active', archive: { workspaceId: 'real' } },
    { id: 'orphan', parentId: 'root', archive: { workspaceId: 'removed', workspaceName: 'Removed workspace' } },
    { id: 'unassigned', archive: {} },
  ];
  const rows = folds => archivedSessionTreeRows(workspaces, sessions, new Set(folds)).map(row => [row.key, row.depth, row.workspace?.name]);
  assert.deepEqual(rows([]), [
    ['workspace:real', 0, 'Renamed'], ['root', 1, undefined], ['child', 2, undefined], ['detached', 1, undefined],
    ['workspace:removed', 0, 'Removed workspace'], ['orphan', 1, undefined],
    ['workspace:', 0, undefined], ['unassigned', 1, undefined],
  ]);
  assert.deepEqual(rows(['root', 'workspace:removed']).map(([key]) => key),
    ['workspace:real', 'root', 'detached', 'workspace:removed', 'workspace:', 'unassigned']);
  assert.deepEqual(archivedSessionTreeRows(workspaces, [], new Set()), []);
});

test('history plans past the 88% waterline and uses one raw or mixed request to reach 25%', async () => {
  const { Agent } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/agent.js');
  const { ContextBuilder, estimate } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js');
  const { compressionSystemPrompt } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/history-compression.js');
  const builder = new ContextBuilder({}, fixtureSystemPrompt);
  const selected = { providerId: 'fixture', modelId: 'small' };
  const model = { id: 'small', label: 'Small', contextWindow: 4433, outputLimit: 850, thinking: {} };
  const turn = (index, active = false, size = active ? 80 : 880) => ({
    id: 'turn-' + index, status: active ? 'running' : 'complete', stage: 'model', model: selected,
    error: index === 0 ? 'legacy-notice-never-in-compression' : undefined,
    input: { source: { kind: 'user' }, text: 'marker-' + index, prompt: 'marker-' + index + ' ' + 'x'.repeat(size), references: [] },
    steps: [], children: [], supplements: [],
  });
  const sessionOf = (count, summaries) => ({ systemPrompt: 'Frozen Tasker prompt', summaries,
    turns: Array.from({ length: count }, (_value, index) => turn(index, index === count - 1)), activeTurnId: 'turn-' + (count - 1) });
  const signal = new AbortController().signal;
  const requests = [];
  const summarize = async request => {
    requests.push(request);
    assert.equal(request.system, compressionSystemPrompt);
    assert.doesNotMatch(JSON.stringify(request.messages), /legacy-notice-never-in-compression/u);
    assert.deepEqual(request.tools, []);
    assert.ok(estimate(request.system, request.messages, []) + request.budget <= model.contextWindow);
    return { text: JSON.stringify({ points: ['Decisions and verified outcomes'], summary: 'Carry this result forward.' }), calls: [] };
  };
  const session = sessionOf(11);
  const initial = await builder.build(session, selected, contextTarget({ ...model, contextWindow: 10000 }), [], signal, summarize);
  const boundary = Math.ceil(initial.estimate / .88);
  const boundaryTarget = contextTarget({ ...model, contextWindow: 10000, inputLimit: Math.ceil(boundary / .97) });
  const atBoundary = await builder.build(session, selected, boundaryTarget, [], signal, summarize);
  assert.equal(atBoundary.estimate, Math.floor(atBoundary.inputBudget * .88));
  assert.deepEqual(requests, []);
  const target = contextTarget(model);
  const first = await builder.build(session, selected, target, [], signal, summarize);
  assert.equal(first.system, session.systemPrompt + '\n\n运行端说明');
  assert.equal(first.inputBudget, 3450);
  assert.ok(first.estimate < first.inputBudget * .25);
  assert.equal(requests.length, 1);
  assert.match(requests[0].messages[0].text, /\[RAW HISTORY\]/);
  assert.ok(first.messages[0].text.startsWith('[HISTORY SUMMARY'));
  assert.deepEqual(first.messages.slice(-3).map(message => message.text.split(' ')[0]), ['marker-8', 'marker-9', 'marker-10']);
  const expanded = sessionOf(21, first.summaries);
  const second = await builder.build(expanded, selected, target, [], signal, summarize);
  assert.equal(requests.length, 2);
  const mixed = requests[1].messages[0].text;
  assert.match(mixed, /\[SOURCE SUMMARIES AND HISTORY\][\s\S]*Carry this result forward[\s\S]*marker-10/);
  assert.doesNotMatch(mixed, /marker-0/);
  assert.ok(second.estimate < second.inputBudget * .25);
  assert.deepEqual(second.summaries[1].sourceSummaries, [first.summaries[0].sourceVersion]);
  assert.deepEqual(second.summaries[0], first.summaries[0]);
  const repeated = await builder.build({ ...expanded, summaries: second.summaries }, selected, target, [], signal, summarize);
  assert.equal(requests.length, 2);
  assert.deepEqual(repeated.messages, second.messages);
  const wider = { ...model, contextWindow: 6805, outputLimit: 3150 };
  const rawAgain = [];
  const rebuilt = await builder.build(expanded, selected, contextTarget(wider), [], signal, async request => {
    rawAgain.push(request.messages[0].text);
    assert.ok(estimate(request.system, request.messages, []) + request.budget <= wider.contextWindow);
    return { text: JSON.stringify({ points: ['Rebuilt from original evidence'], summary: 'Keep the original facts.' }), calls: [] };
  }, undefined, wider.outputLimit);
  assert.equal(rebuilt.inputBudget, second.inputBudget);
  assert.equal(rawAgain.length, 1);
  assert.match(rawAgain[0], /\[RAW HISTORY\][\s\S]*marker-0/);
  assert.deepEqual(rebuilt.summaries.at(-1).sourceSummaries, []);
  const large = turn(0, true, 12000);
  const narrow = await builder.build({ ...session, turns: [large], activeTurnId: 'turn-0' }, selected, target, [], signal, summarize);
  assert.ok(narrow.outputBudget < model.outputLimit);
  assert.equal(narrow.estimate + narrow.outputBudget + Math.ceil(model.contextWindow * .03), model.contextWindow);
  const tooLarge = turn(0, true, 15000);
  await assert.rejects(builder.build({ ...session, turns: [tooLarge], activeTurnId: 'turn-0' }, selected, target, [], signal, summarize), /超出模型输入预算/);
  const recovered = await builder.build(sessionOf(15), selected, target, [], signal, async () => ({ text: 'invalid output', calls: [] }));
  assert.ok(recovered.estimate <= recovered.inputBudget);
  assert.equal(recovered.warnings[0].level, 'info');
  assert.ok(recovered.summaries.some(item => item.method === 'local'));
  assert.match(recovered.messages.at(-1).text, /^marker-14/);
  assert.equal(session.turns[0].input.text, 'marker-0');

  let live = session;
  const modes = [];
  const agent = new Agent(builder, {
    prepareRequest: () => ({ ...target, request: async options => {
      if (options.system === compressionSystemPrompt) {
        live = { ...live, permissionMode: 'approval' };
        return summarize(options);
      }
      assert.equal(options.system, first.system);
      assert.match(options.messages.at(-1).text, /\[CURRENT PERMISSION MODE\]\napproval\n\[\/CURRENT PERMISSION MODE\]$/);
      assert.deepEqual(options.tools.map(tool => tool.name), ['file_write']);
      return { text: 'ok', calls: [] };
    } }),
  }, {}, { requestCatalogue: async ({ mode }) => {
    modes.push(mode);
    const tools = mode === 'approval' ? [{ name: 'file_write', description: 'Write a file', parameters: {} }] : [];
    return { tools, bindings: new Map() };
  } });
  assert.equal((await agent.request(() => live, selected, signal, () => {}, {})).text, 'ok');
  assert.deepEqual(modes, ['read-only', 'approval']);
});

test('small context compacts recent turns and closed active blocks while keeping the current call paired', async () => {
  const { ContextBuilder, estimate } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js');
  const builder = new ContextBuilder({}, fixtureSystemPrompt);
  const selected = { providerId: 'fixture', modelId: 'small' };
  const model = { id: 'small', label: 'Small', contextWindow: 3500, outputLimit: 500, thinking: {} };
  const input = text => ({ source: { kind: 'user' }, text, prompt: text, references: [] });
  const step = (id, size) => ({ kind: 'assistant', text: '', tools: [{ id, name: 'file_read', state: 'done',
    input: { path: 'notes.txt' }, result: { ok: true, text: id + ' ' + 'x'.repeat(size) } }] });
  const session = { systemPrompt: 'Task', activeTurnId: 'active', turns: [
    { id: 'recent', status: 'complete', input: input('Recent request ' + 'x'.repeat(2100)), steps: [] },
    { id: 'active', status: 'running', input: input('Current request'),
      steps: [step('closed-one', 3800), step('closed-two', 3800), step('latest', 50)] },
  ] };
  const requests = [];
  const summarize = async request => {
    requests.push(request);
    assert.ok(estimate(request.system, request.messages, []) + request.budget <= model.contextWindow);
    return { text: JSON.stringify({ points: ['Verified finding'], summary: 'Keep the finding.' }), calls: [] };
  };
  const signal = new AbortController().signal;
  const target = contextTarget(model);
  const context = await builder.build(session, selected, target, [], signal, summarize);
  assert.equal(requests.length, 2);
  assert.ok(context.estimate < context.inputBudget * .25);
  assert.deepEqual(context.summaries.map(({ turnIds, blocks }) => [turnIds, blocks]), [
    [['recent'], { first: 0, last: 0 }], [['active'], { first: 1, last: 2 }],
  ]);
  assert.match(context.messages[1].text, /^Current request\n\n\[CURRENT PERMISSION MODE\]/);
  assert.deepEqual(context.messages.at(-2).calls.map(call => call.id), ['latest']);
  assert.equal(context.messages.at(-1).callId, 'latest');
  assert.equal(session.turns[1].steps[0].tools[0].result.text.length, 3811);

  const follow = { ...session, summaries: context.summaries, turns: [session.turns[0],
    { ...session.turns[1], steps: [...session.turns[1].steps, step('follow-up', 50)] }] };
  const replay = await builder.build(follow, selected, target, [], signal, summarize);
  assert.equal(requests.length, 2);
  assert.deepEqual(replay.summaries, context.summaries);
  assert.equal(replay.messages.at(-1).callId, 'follow-up');
});

test('an oversized history batch plans nested summaries that fit the compression window', async () => {
  const { ContextBuilder, estimate } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js');
  const builder = new ContextBuilder({}, fixtureSystemPrompt);
  const selected = { providerId: 'fixture', modelId: 'small' };
  const model = { id: 'small', label: 'Small', contextWindow: 1850, outputLimit: 400, thinking: {} };
  const turns = Array.from({ length: 21 }, (_, index) => ({
    id: 't-' + index, status: index === 20 ? 'running' : 'complete', steps: [],
    input: { prompt: 'record ' + index + ' ' + 'z'.repeat(index === 20 ? 20 : 2000), source: { kind: 'user' }, references: [] },
  }));
  const requests = new Set();
  const result = await builder.build({ systemPrompt: 'Task', activeTurnId: 't-20', turns }, selected, contextTarget(model), [],
    new AbortController().signal, async request => {
      const range = request.messages[0].text.split('\n')[1];
      assert.ok(!requests.has(range), range);
      requests.add(range);
      assert.ok(estimate(request.system, request.messages, []) + request.budget <= model.contextWindow);
      return { text: JSON.stringify({ points: ['Findings verified'], summary: 'Retain the decision.' }), calls: [] };
    });
  assert.ok(result.estimate < result.inputBudget * .25);
  assert.ok(result.summaries.some(node => node.sourceSummaries.some(version =>
    result.summaries.some(child => child.sourceVersion === version && child.sourceSummaries.length))));
  assert.match(result.messages.at(-1).text, /\[CURRENT PERMISSION MODE\]/);
});

test('provider input usage calibrates the conversation and compression budgets independently', async () => {
  const { Agent } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/agent.js');
  const { ContextBuilder, estimate } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js');
  const { compressionSystemPrompt } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/history-compression.js');
  const builder = new ContextBuilder({}, fixtureSystemPrompt);
  const selected = { providerId: 'fixture', modelId: 'small' };
  const model = { id: 'small', label: 'Small', contextWindow: 4300, outputLimit: 850, thinking: {} };
  const turns = Array.from({ length: 11 }, (_, index) => ({ id: 'turn-' + index,
    status: index === 10 ? 'running' : 'complete', steps: [],
    input: { prompt: 'Evidence ' + 'x'.repeat(index === 10 ? 80 : 880), source: { kind: 'user' }, references: [] },
  }));
  let session = { systemPrompt: 'Task', activeTurnId: 'turn-10', turns };
  const factors = [];
  const agent = new Agent({ build: (...args) => {
    factors.push(args[6]);
    return builder.build(...args);
  } }, { prepareRequest: () => ({ ...contextTarget(model), request: async request => {
    const tokens = estimate(request.system, request.messages, request.tools);
    if (request.system === compressionSystemPrompt) return {
      text: JSON.stringify({ points: ['Evidence summarized'], summary: 'Retain the decision.' }), calls: [], usage: { input: tokens * 3 },
    };
    return { text: 'ok', calls: [], usage: { input: tokens * 2 } };
  } }) }, {}, { requestCatalogue: async () => ({ tools: [], bindings: new Map() }) });
  const values = [];
  const ready = context => { session = { ...session, summaries: context.summaries }; values.push(context.estimate) };
  const signal = new AbortController().signal;
  await agent.request(() => session, selected, signal, ready, {});
  await agent.request(() => session, selected, signal, ready, {});
  assert.deepEqual(factors, [{ conversation: 1, compression: 1 }, { conversation: 2, compression: 3 }]);
  assert.equal(values[1], values[0] * 2);
});

test('a provider context overflow replans the input once with the existing history compressor', async () => {
  const { Agent } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/agent.js');
  const { ContextBuilder } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js');
  const { compressionSystemPrompt } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/history-compression.js');
  const smallWindow = { ...model, contextWindow: 7000, outputLimit: 1200 };
  const turns = Array.from({ length: 9 }, (_, index) => ({ id: 'turn-' + index, status: index === 8 ? 'running' : 'complete',
    steps: [], input: { prompt: 'Evidence ' + 'x'.repeat(index === 8 ? 100 : 1000), source: { kind: 'user' }, references: [] } }));
  const session = { systemPrompt: 'Task', activeTurnId: 'turn-8', turns };
  const requests = [];
  let summaries = 0;
  const agent = new Agent(new ContextBuilder({}, fixtureSystemPrompt), { prepareRequest: () => ({
    ...contextTarget(smallWindow),
    request: async options => complete(budgetEndpoint, undefined, smallWindow, options, async (_url, request) => {
      const body = JSON.parse(request.body);
      if (body.messages[0].content === compressionSystemPrompt) {
        summaries++;
        return events({ choices: [{ finish_reason: 'stop', message: { content: '{"points":["Evidence verified"],"summary":"Keep the result."}' } }] });
      }
      requests.push(body);
      if (requests.length === 1) return Response.json({ error: { code: 'context_length_exceeded', message: 'Request exceeds context' } }, { status: 400 });
      return events({ choices: [{ finish_reason: 'stop', message: { content: 'Completed with a smaller input.' } }] });
    }),
  }) }, {}, { requestCatalogue: async () => ({ tools: [], bindings: new Map() }) });
  const result = await agent.request(() => session, selection, base.signal, () => {}, {});
  assert.equal(result.text, 'Completed with a smaller input.');
  assert.equal(requests.length, 2);
  assert.equal(requests[1].max_completion_tokens, requests[0].max_completion_tokens);
  assert.ok(JSON.stringify(requests[1].messages).length < JSON.stringify(requests[0].messages).length);
  assert.ok(summaries > 0);
});

test('a failed Growth start releases its newly created dependencies in reverse order', async () => {
  const { trait } = await import('../dist/tree/node_modules/@mokrew/trait/dist/index.js');
  const { fixtureTree } = await import('./tree-fixture.mjs');
  const { Soil } = await import('../dist/tree/node_modules/@mokrew/soil/dist/index.js');
  const base = { version: '1.0.0', entry: './fixture', provides: [], needs: [], environment: [], dependencies: [], optionalDependencies: [] };
  const tree = fixtureTree({ id: 'fixture-tree', evidence: 'fixture-evidence', soil: new Soil([]) });
  const state = [];
  const capability = trait('test.capability', 'call', 'read');
  tree.register({
    declaration: { ...base, id: 'test.provider', provides: [capability] },
    start: () => ({ read: () => 'active' }), release: () => { state.push('provider') },
  });
  const bad = tree.register({
    declaration: { ...base, id: 'test.broken', needs: [{ trait: capability }] },
    start: wiring => wiring.use(capability),
    healthy: () => false,
    release: async endpoint => {
      assert.equal(endpoint.read(), 'active');
      await Promise.resolve();
      state.push('broken');
    },
  });
  assert.throws(() => tree.start(bad), /健康检查失败/);
  await tree.close();
  assert.deepEqual(state, ['broken', 'provider']);
  assert.ok(tree.seed.facts().every(item => item.revoked));
});

test('locale registration falls back by stable ID and validates named parameters', async () => {
  const { registerLanguage, say } = await import('../dist/tree/node_modules/@mokrew/workbench/dist/workbench-ui.js');
  assert.equal(say('fr-FR', 'session'), 'Chat');
  assert.throws(() => registerLanguage('fr-FR', 'Français', { estimate: 'Environ {wrong}' }), /参数/);
  registerLanguage('fr-FR', 'Français', { estimate: 'Environ {count}' });
  assert.equal(say('fr-FR', 'estimate', { count: 73 }), 'Environ 73');
  assert.equal(say('fr-FR', 'session'), 'Chat');
});

test('TUI command candidates keep the selected resource identity and dispatch workbench actions', async () => {
  const { paletteCandidates, runPalette, tokens, viewTab, views } = await import('../dist/tree/node_modules/@mokrew/workbench/dist/workbench-ui.js');
  const state = {
    selectedWorkspaceId: 'ws-a',
    activeProviderId: 'native',
    workspaces: [{ id: 'ws-a', name: 'Same name' }, { id: 'ws-b', name: 'Same name' }],
    sessions: [{ id: 'ss-a', name: 'Same name', workspaceId: 'ws-a' }],
    providers: [
      { id: 'native', name: 'Native provider', models: [{ ...model, id: 'my custom/model', label: 'Model Name' }], manualModels: [] },
      { id: 'other', name: 'Other provider', models: [{ ...model, id: 'other-model', label: 'Other Name' }], manualModels: [] },
    ],
  };
  const verified = [];
  const surface = {
    snapshot: () => state, language: () => 'en-US', currentSession: () => 'ss-a',
    call: async (action, args) => {
      verified.push({ action, args });
      return action === 'session.list' ? state.sessions : { id: args?.id ?? 'ss-new' };
    },
    session: async id => { verified.push({ action: 'focus', args: { id } }) },
    newSession: () => verified.push({ action: 'chat-home' }),
    open: tab => verified.push({ action: 'open', args: tab }),
    split: direction => verified.push({ action: 'split', args: direction }),
    restore: () => verified.push({ action: 'restore' }),
  };
  assert.deepEqual(paletteCandidates('ses', surface).map(item => item.value), ['session']);
  assert.deepEqual(paletteCandidates('session ', surface).map(item => item.value), ['new', 'open', 'list']);
  assert.deepEqual(paletteCandidates('view open ', surface).map(item => item.label),
    views.map(view => viewTab(view.id, 'en-US').name));
  assert.deepEqual(paletteCandidates('workspace select same', surface).map(item => item.value), ['ws-a', 'ws-b']);
  const [candidate] = paletteCandidates('model select name', surface);
  assert.equal(paletteCandidates('model select name', surface).length, 1);
  assert.deepEqual(tokens(candidate.insert), ['model', 'select', 'native/my custom/model']);
  await runPalette(candidate.insert, surface);
  assert.deepEqual(verified.at(-1), {
    action: 'model.use', args: { session: 'ss-a', modelId: 'my custom/model', provider: 'native' },
  });
  await runPalette('workspace select ws-b', surface);
  assert.deepEqual(verified.at(-1), { action: 'workspace.select', args: { id: 'ws-b' } });
  await runPalette('dock split left', surface);
  assert.deepEqual(verified.at(-1), { action: 'split', args: 'left' });
  await runPalette('dock restore', surface);
  assert.deepEqual(verified.at(-1), { action: 'restore' });
  const before = verified.length;
  await runPalette('session new', surface);
  assert.deepEqual(verified.slice(before), [{ action: 'chat-home' }]);
  await runPalette('session open ss-a', surface);
  assert.deepEqual(verified.at(-1), { action: 'focus', args: { id: 'ss-a' } });
  assert.deepEqual(await runPalette('session list', surface), ['Same name  ss-a']);
  await assert.rejects(runPalette('session open', surface), /argument is required/);
});

test('the thinking picker reads model-specific catalog options and shows a sole default when appropriate', async () => {
  const { thinkingChoices } = await import('../dist/tree/node_modules/@mokrew/workbench/dist/workbench-ui.js');
  const deepseek = providerCatalog.presets.find(item => item.id === 'deepseek').models;
  assert.deepEqual(thinkingChoices(deepseek[0].thinking).map(option => option.label), ['default', 'none', 'low', 'high', 'max']);
  const openAI = providerCatalog.presets.find(item => item.id === 'openai').models;
  const options = id => thinkingChoices(openAI.find(model => model.id === id).thinking).map(option => option.label);
  assert.deepEqual(options('gpt-5.5'), ['default', 'none', 'low', 'medium', 'high', 'xhigh']);
  assert.deepEqual(options('gpt-6.2-sol'), ['default', 'low', 'medium', 'high', 'xhigh', 'max']);
  assert.deepEqual(options('gpt-4.1-mini'), ['default']);
  assert.deepEqual(thinkingChoices({}), [{ label: 'default' }]);
});

test('media inputs stay native on Gemini and compatible Chat, unsupported protocols fail explicitly', () => {
  const capable = { ...model, media: { audioInput: true, videoInput: true, videoAudio: true } };
  const media = [{ type: 'audio', mime: 'audio/wav', data: 'YWJj' }, { type: 'video', mime: 'video/mp4', data: 'ZGVm' }];
  const options = { ...base, messages: [{ role: 'user', text: 'clip', media }] };
  const chat = requestFor(provider('openai-chat'), capable, options).body;
  assert.deepEqual(chat.messages.at(-1).content.slice(1), [
    { type: 'input_audio', input_audio: { data: 'YWJj', format: 'wav' } },
    { type: 'video_url', video_url: { url: 'data:video/mp4;base64,ZGVm' } },
  ]);
  assert.equal(chat.modalities, undefined);
  const gemini = requestFor(provider('gemini-generate'), capable, options).body;
  assert.deepEqual(gemini.contents.at(-1).parts.slice(1), media.map(p => ({ inlineData: { mimeType: p.mime, data: p.data } })));
  assert.throws(() => requestFor(provider('anthropic-messages'), capable, options), /不支持/);
  assert.throws(() => requestFor(provider('openai-chat'), model, options), /不支持/);
});

test('media output preserves Gemini order and WAV parameters, excludes inline bytes from continuation', async () => {
  const candidate = (...parts) => ({ candidates: [{ content: { parts }, finishReason: 'STOP' }] });
  const answer = await complete(provider('gemini-generate'), undefined, model, base, async () => events(candidate(
    { text: 'A' }, { inlineData: { mimeType: 'image/png', data: 'YWJjZA==' } }, { text: 'B' },
    { inlineData: { mimeType: 'image/jpeg', data: 'YWJjZQ==' } },
    { inlineData: { mimeType: 'audio/L16;codec=pcm;rate=48000;channels=2', data: 'AQIDBA==' } },
  )));
  assert.deepEqual(answer.content.map(b => b.type), ['text', 'image', 'text', 'image', 'audio']);
  assert.equal(answer.text, 'AB');
  const wav = Buffer.from(answer.content.at(-1).data, 'base64');
  assert.equal(wav.readUInt16LE(22), 2);
  assert.equal(wav.readUInt32LE(24), 48000);
  assert.deepEqual([...wav.subarray(44)], [1, 2, 3, 4]);
  assert.doesNotMatch(JSON.stringify(answer.continuation), /inlineData|YWJjZA==/);
  assert.deepEqual(requestFor(provider('gemini-generate'), model, { ...base, generate: { type: 'audio' } })
    .body.generationConfig.responseModalities, ['AUDIO']);
});

test('media response previews are ephemeral and duplicate final images are delivered only once', async () => {
  const updates = [];
  const item = { type: 'image_generation_call', id: 'img_1', result: 'YWJjZA==' };
  const answer = await complete(provider('openai-responses'), undefined, { ...model, media: { imageOutput: true } },
    { ...base, onMedia: update => updates.push(update) }, async (url, init) => {
      assert.equal(JSON.parse(init.body).tools.at(-1).type, 'image_generation');
      return events({ type: 'response.image_generation_call.partial_image', partial_image_b64: 'dGVtcA==' },
        { type: 'response.output_item.done', output_index: 0, item },
        { type: 'response.completed', response: { output: [item, item, { type: 'message', content: [{ text: 'done' }] }] } });
    });
  assert.equal(updates[0].preview, 'dGVtcA==');
  assert.deepEqual(answer.content.map(b => b.type), ['image', 'text']);
  assert.doesNotMatch(JSON.stringify(answer.continuation), /YWJjZA==|dGVtcA==/);
});

test('media dedicated speech, linked results and partial failures do not resend a generation', async () => {
  const config = provider('openai-chat');
  const reply = await complete(config, undefined, { ...model, media: { audioOutput: true, audioApi: 'speech' } },
    { ...base, generate: { type: 'audio', voice: 'fixture' } }, async (url, init) => {
      assert.equal(url.pathname, '/v1/audio/speech');
      assert.deepEqual(JSON.parse(init.body), { model: 'fixture', voice: 'fixture', response_format: 'mp3', input: 'hello' });
      return new Response('ID3abc', { headers: { 'content-type': 'audio/mpeg' } });
    });
  assert.equal(reply.content[0].type, 'audio');
  let posts = 0, reads = 0;
  const result = await complete(config, 'key', { ...model, media: { imageOutput: true, imageApi: 'images' } },
    { ...base, generate: { type: 'image' } }, async (url, init) => {
      if (init.method === 'POST') {
        posts++;
        return Response.json({ data: [{ url: '/art/1' }, { url: 'https://unrelated.invalid/file?secret=foo' }] });
      }
      assert.equal(url.pathname, '/art/1');
      assert.equal(init.headers, undefined);
      if (!reads++) return new Response(null, { status: 503 });
      return new Response('abc');
    });
  assert.equal(posts, 1);
  assert.equal(reads, 2);
  assert.deepEqual(result.content.map(b => b.type), ['image', 'text']);
  assert.doesNotMatch(JSON.stringify(result), /secret=foo/);
});

test('media job restart polls the same accepted operation without another POST or persisted download credentials', async () => {
  const config = provider('openai-chat');
  const artist = { ...model, media: { imageOutput: true, imageApi: 'images' } };
  const abort = new AbortController();
  let saved;
  const calls = [];
  const request = async (url, init) => {
    calls.push([init.method, url.pathname]);
    if (init.method === 'POST') return new Response(null, { status: 202, headers: { location: '/v1/jobs/123' } });
    return Response.json({ data: [{ b64_json: 'YWJjZA==' }] });
  };
  const options = { ...base, generate: { type: 'image' } };
  await assert.rejects(complete(config, 'credential', artist, { ...options, signal: abort.signal,
    onMediaJob(job) { saved = job; abort.abort() } }, request));
  assert.equal(saved.path, '/v1/jobs/123');
  assert.doesNotMatch(JSON.stringify(saved), /credential|https?:/);
  await assert.rejects(complete({ ...config, url: 'https://another.invalid/' }, 'credential', artist, { ...options, mediaJob: saved }, request), /已变化/);
  const answer = await complete(config, 'credential', artist, { ...options, mediaJob: saved }, request);
  assert.equal(answer.content[0].type, 'image');
  assert.deepEqual(calls, [['POST', '/v1/images/generations'], ['GET', '/v1/jobs/123']]);
});
