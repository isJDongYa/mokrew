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
import { test } from 'node:test';
import { ContextBuilder, estimate } from '../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js';
import { condenseDraft, decodeSummary, digestBytes, excerpt } from '../dist/tree/node_modules/@mokrew/growth.agent/dist/history-digest.js';
import { requestBudget } from '../dist/tree/node_modules/@mokrew/growth.models.providers/dist/model-wire.js';
import { ModelLimitError } from '../dist/tree/node_modules/@mokrew/contracts/dist/model-providers.js';

const endpoint = { protocol: 'openai-chat', url: 'http://localhost/v1' };
const model = { contextWindow: 256000, outputLimit: 65536, defaultOutputTokens: 65536,
  thinking: { reasoning: true, defaultLevel: 'medium' } };
const target = { model, budget: options => requestBudget(endpoint, model, undefined, options) };
const builder = new ContextBuilder({ get: () => ({ mime: 'text/plain' }) }, session => session.systemPrompt);
const selected = { providerId: 'fixture', modelId: 'test' };
const input = text => ({ source: { kind: 'user' }, text, prompt: text, references: [] });
const step = (id, text, state = 'done') => ({ kind: 'assistant', text: '', tools: [{ id, name: 'file_read',
  state, input: { path: 'project.txt' }, result: { ok: true, text, resources: ['ref-' + id] } }] });
const history = () => ({ systemPrompt: 'System', activeTurnId: 'live', turns: [
  ...Array.from({ length: 10 }, (_, i) => ({ id: 'turn-' + i, status: 'complete', input: input('约束-' + i),
    steps: [step('source-' + i, '证据'.repeat(9500)), { kind: 'assistant', text: '结论-' + i, tools: [] }] })),
  { id: 'live', status: 'running', input: input('当前任务'), steps: [
    { kind: 'supplement', input: input('修正一') }, step('pending', '尚未完成', 'running'),
    { kind: 'supplement', input: input('修正二') }, step('latest', '最新工具结果'),
  ] },
] });
const build = (session, request, signal = new AbortController().signal, estimates, prepared = target) =>
  builder.build(session, selected, prepared, [], signal, request, estimates);
const reply = text => ({ text, calls: [] });
const prompt = request => request.messages[0].text;

function checkContext(context) {
  assert.ok(context.estimate <= context.inputBudget);
  const last = context.messages.slice(-7);
  assert.deepEqual(last.map(message => message.role), ['user', 'user', 'assistant', 'tool', 'user', 'assistant', 'tool']);
  assert.equal(last[0].text, '当前任务');
  assert.equal(last[1].text, '修正一');
  assert.match(last[4].text, /^修正二\n\n\[CURRENT PERMISSION MODE\]/);
  for (const index of [2, 5]) assert.equal(last[index].calls[0].id, last[index + 1].callId);
  assert.equal(last[6].result.text, '最新工具结果');
}

test('visible summary may exceed the soft target and thinking is reserved independently', async () => {
  const session = history();
  const snapshot = structuredClone(session);
  let calls = 0;
  const context = await build(session, async options => {
    calls++;
    const requested = Number(prompt(options).match(/Target output tokens: (\d+)/)[1]);
    assert.ok(requested > 1500 && requested <= 8192);
    assert.ok(options.budget > requested && options.budget < 65536);
    assert.ok(estimate(options.system, options.messages, []) + options.budget <= model.contextWindow);
    return { ...reply(JSON.stringify({ summary: '超'.repeat(requested + 4500) + '保留结尾' })),
      usage: { output: 30000, reasoning: 20000 } };
  });
  assert.equal(calls, 1);
  assert.equal(context.summaries[0].method, 'model');
  assert.ok(context.summaries[0].text.endsWith('保留结尾'));
  assert.ok(context.estimate > context.inputBudget * .25);
  assert.deepEqual(context.warnings, []);
  checkContext(context);
  assert.deepEqual(session, snapshot);
});

test('only the oversized draft is refined, once, and an unusable refinement keeps bounded excerpts', async () => {
  for (const result of ['ok', 'failure', 'oversized']) {
    const requests = [];
    const context = await build(history(), async options => {
      requests.push(prompt(options));
      if (requests.length === 1) return reply(JSON.stringify({ points: ['已保留的要点'], summary: '特'.repeat(95000) + '。应保留的后续修正。' }));
      if (result === 'failure') throw new Error('private failure details');
      return reply(JSON.stringify({ summary: result === 'ok' ? '精简后的摘要' : '另'.repeat(97000) }));
    });
    assert.equal(requests.length, 2);
    assert.match(requests[0], /约束-0/);
    assert.doesNotMatch(requests[1], /约束-0|source-0/);
    assert.match(requests[1], /已保留的要点/);
    assert.equal(context.summaries[0].method, result === 'ok' ? 'refined' : 'excerpt');
    assert.match(context.summaries[0].text, result === 'ok' ? /精简后的摘要/ : /已保留的要点[\s\S]*应保留的后续修正/);
    checkContext(context);
  }
});

test('the decoder accepts alternate formats and only complete fields of truncated JSON', () => {
  assert.equal(decodeSummary('\x60\x60\x60json\n{"points":["结论","结论",2]}\n\x60\x60\x60'), '- 结论');
  assert.equal(decodeSummary('{"summary":"仅一段"}'), '仅一段');
  assert.equal(decodeSummary('用户要求保留变更记录。'), '用户要求保留变更记录。');
  assert.equal(decodeSummary('{"points":["带\\"引号","完整","未闭'), '- 带"引号\n- 完整');
  assert.equal(decodeSummary('{"summary":"保留","points":["未闭'), '保留');
  for (const value of ['', '{}', 'invalid output', '抱歉，无法提供摘要', '{"error":{"summary":"不应保留"}',
    '{"summary":"切断', '{"points":[]}', '{"tool_calls":[{}],"summary":"禁止"}']) assert.equal(decodeSummary(value), '');
  const text = '😀\n\\"中文'.repeat(60);
  for (let budget = 0; budget < 240; budget++) {
    for (const cut of [excerpt(text, budget), condenseDraft(text, budget)]) {
      assert.ok(digestBytes(cut) <= budget && cut.isWellFormed());
    }
  }
});

test('provider output exhaustion salvages closed points without capturing unfinished text or reasoning', async () => {
  const context = await build(history(), async options => {
    options.onDelta('{"points":["保留本条"],');
    options.onDelta('"summary":"残缺的句子');
    throw new ModelLimitError('length', 'output limit');
  });
  checkContext(context);
  assert.equal(context.summaries[0].text, '- 保留本条');
});

test('local fallback handles bad output, tool calls, timeouts and unavailable compression budgets without replaying', async () => {
  for (const mode of ['invalid', 'calls', 'timeout', 'budget']) {
    const session = history();
    const original = structuredClone(session.turns);
    let calls = 0;
    const prepared = { model, budget: options => {
      if (mode === 'budget' && options.summaryTokens) throw new Error('unavailable');
      return target.budget(options);
    } };
    const fail = async () => {
      calls++;
      if (mode === 'invalid') return reply('{"points": [');
      if (mode === 'calls') return { calls: [{}], text: '{"summary":"ignored"}' };
      throw new Error('private failure details');
    };
    const estimates = { conversation: 1.3, compression: 1.2 };
    const context = await build(session, fail, undefined, estimates, prepared);
    assert.equal(calls, mode === 'budget' ? 0 : 1);
    checkContext(context);
    assert.equal(context.warnings[0].level, 'info');
    assert.equal(context.summaries[0].method, 'local');
    assert.match(context.summaries[0].text, /约束-0/);
    assert.match(context.summaries[0].text, /project\.txt ref-source-0/);
    assert.doesNotMatch(JSON.stringify(context), /private failure|ignored/);
    assert.deepEqual(session.turns, original);
    const replay = await build({ ...session, summaries: context.summaries }, fail, undefined, estimates, prepared);
    assert.equal(calls, mode === 'budget' ? 0 : 1);
    assert.deepEqual(replay.messages, context.messages);
    assert.deepEqual(replay.warnings, []);
    const modified = structuredClone(session);
    modified.turns[0].input = input('已更新的约束');
    const next = await build({ ...modified, summaries: context.summaries }, fail, undefined, estimates, prepared);
    assert.notEqual(next.summaries[0].sourceVersion, context.summaries[0].sourceVersion);
    assert.match(next.summaries[0].text, /已更新的约束/);
  }
});

test('cancellation and impossible required input still stop the request', async () => {
  const abort = new AbortController();
  await assert.rejects(build(history(), async () => {
    abort.abort(new Error('user stopped'));
    throw new Error('timeout');
  }, abort.signal), /user stopped/);
  const session = history();
  session.turns.at(-1).input = input('必'.repeat(260000));
  await assert.rejects(build(session, async () => reply('')), { code: 'context-budget' });
});

test('one shared compression deadline and transient errors fall back without retrying or cancelling the conversation', async t => {
  const { Agent } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/agent.js');
  const { DiagnosticError } = await import('../dist/tree/node_modules/@mokrew/contracts/dist/diagnostics.js');
  const { compressionSystemPrompt } = await import('../dist/tree/node_modules/@mokrew/growth.agent/dist/history-compression.js');
  const timeout = AbortSignal.timeout;
  t.mock.method(AbortSignal, 'timeout', ms => timeout(ms === 90_000 ? 25 : ms));
  for (const mode of ['stall', 'transient']) {
    const session = history();
    const calls = [];
    const signal = new AbortController().signal;
    const agent = new Agent(builder, { prepareRequest: () => ({ ...target, request: async options => {
      if (options.system !== compressionSystemPrompt) {
        calls.push('main');
        assert.ok(!options.signal.aborted);
        return reply('已继续');
      }
      calls.push('compression');
      if (mode === 'transient') throw new DiagnosticError('model-network', 'offline', true);
      return new Promise((_, reject) => options.signal.addEventListener('abort', () => reject(options.signal.reason), { once: true }));
    } }) }, {}, { requestCatalogue: async () => ({ tools: [], bindings: new Map() }) });
    let context;
    const result = await agent.request(() => session, selected, signal, value => { context = value }, {});
    assert.equal(signal.aborted, false);
    assert.deepEqual(calls, ['compression', 'main']);
    assert.equal(context.summaries[0].method, 'local');
    checkContext(context);
    assert.equal(result.text, '已继续');
  }
});

test('partial successes are retained when another history range fails', async () => {
  const session = history();
  session.turns = [session.turns[0], session.turns.at(-1)];
  session.turns[0].steps = [step('prior', '前'.repeat(3200))];
  session.turns.at(-1).steps.unshift(step('closed', '后'.repeat(3600)));
  const small = { contextWindow: 5700, outputLimit: 750, thinking: {} };
  const prepared = { model: small, budget: options => requestBudget(endpoint, small, undefined, options) };
  let calls = 0;
  const context = await build(session, async () => {
    if (++calls === 1) return reply('{"summary":"前段已有结论"}');
    throw new Error('connection interrupted');
  }, undefined, undefined, prepared);
  assert.equal(calls, 2);
  assert.equal(context.summaries[0].method, 'model');
  assert.match(context.messages[0].text, /前段已有结论/);
  assert.ok(context.estimate <= context.inputBudget);
  assert.ok(context.messages.some(m => m.text?.includes('当前任务')));
  assert.equal(context.messages.at(-1).callId, 'latest');
});

test('a full mandatory window omits optional history without discarding the session or splitting tool calls', async () => {
  const session = history();
  session.turns.at(-1).input = input('必'.repeat(180000));
  const original = structuredClone(session.turns);
  let calls = 0;
  const context = await build(session, async () => { calls++; return reply('') });
  assert.equal(calls, 0);
  assert.ok(context.estimate <= context.inputBudget);
  assert.ok(context.messages.some(message => message.text === original.at(-1).input.text));
  assert.equal(context.messages.at(-1).callId, 'latest');
  assert.deepEqual(session.turns, original);
});

test('protected reference excerpts, tool payloads and reasoning never enter summary evidence', async () => {
  const session = history();
  session.turns[0].input.references = [{ kind: 'document', transientPdf: true, excerpt: 'protected text' }];
  session.turns[0].input.prompt += 'protected text';
  const call = session.turns[0].steps[0].tools[0];
  call.input.path = 'protected path';
  call.result.transientPdf = true;
  call.result.text = 'protected result';
  session.turns[0].steps[0].reasoning = 'protected reasoning';
  let source;
  const context = await build(session, async request => {
    source = prompt(request);
    return reply('{}');
  });
  assert.match(source, /约束-0/);
  assert.doesNotMatch(source, /protected/);
  assert.doesNotMatch(JSON.stringify(context.summaries), /protected/);
  assert.equal(call.result.text, 'protected result');
});

test('later large batches reuse versioned evidence when the complete source could also fit', async () => {
  const session = history();
  session.turns.splice(5, 5);
  const small = { ...model, contextWindow: 115000, defaultOutputTokens: 18000 };
  const first = await build(session, async () => reply('{"summary":"第一份摘要已校验"}'), undefined, undefined,
    { model: small, budget: options => requestBudget(endpoint, small, undefined, options) });
  const extra = Array.from({ length: 8 }, (_, index) => ({
    id: 'extra-' + index, status: 'complete', input: input('追加的历史-' + index),
    steps: [step('extra-' + index, '新'.repeat(19000))],
  }));
  const next = { ...session, summaries: first.summaries, turns: [...session.turns.slice(0, -1), ...extra, session.turns.at(-1)] };
  const uncached = [];
  await build({ ...next, summaries: [] }, async request => {
    uncached.push(prompt(request));
    return reply('{"summary":"从完整原文生成"}');
  });
  assert.equal(uncached.length, 1);
  assert.match(uncached[0], /source-0/);
  const requests = [];
  const result = await build(next, async request => {
    requests.push(prompt(request));
    return reply('{"summary":"整合了前期决定和新证据"}');
  });
  assert.equal(requests.length, 1);
  assert.match(requests[0], /第一份摘要已校验/);
  assert.doesNotMatch(requests[0], /source-0/);
  assert.match(requests[0], /追加的历史/);
  assert.ok(result.summaries.some(summary => summary.sourceSummaries?.includes(first.summaries[0].sourceVersion)));
  checkContext(result);
});
