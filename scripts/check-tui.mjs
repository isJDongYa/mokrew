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
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { spawn } from 'node-pty';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { tuiScreen } from './tui-screen.mjs';

const root = mkdtempSync(join(tmpdir(), 'mokrew-tui-'));
const data = join(root, 'data');
const workspace = join(root, 'selected');
mkdirSync(workspace);
writeFileSync(join(workspace, 'tui-note.md'), 'Reference for queue edit');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
const lockProbe = createServer().listen(Number(process.env.MOKREW_TEST_RUNTIME_LOCK_PORT ?? 0), '127.0.0.1');
await once(lockProbe, 'listening');
process.env.MOKREW_TEST_RUNTIME_LOCK_PORT = String(lockProbe.address().port);
await new Promise(resolve => lockProbe.close(resolve));
const host = await Host.open(data);
const runtime = host.runtime;
const requestApproval = Promise.withResolvers();
const finishThinking = Promise.withResolvers();
const release = Promise.withResolvers();
const expandReply = Promise.withResolvers();
const finishReply = Promise.withResolvers();
const answer = 'Complete answer from the fixture.';
const prompts = [];
const provider = createServer(async (request, response) => {
  try {
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const body = JSON.parse(Buffer.concat(chunks).toString());
    const title = body.messages?.[0]?.content?.startsWith('根据第一条消息生成会话标题。');
    if (!title) prompts.push(body.messages.find(item => item.role === 'system')?.content);
    response.setHeader('content-type', 'text/event-stream');
    const frame = (delta, finish) => response.write('data: ' + JSON.stringify({ choices: [{ delta, finish_reason: finish }] }) + '\n\n');
    if (title) frame({ content: 'Terminal fixture' }, 'stop');
    else if (body.messages.some(message => message.content === 'Reply with OK.')) frame({ content: 'OK' }, 'stop');
    else if (body.messages.some(message => message.role === 'user' && message.content.startsWith('Hold for stop'))) {
      frame({ content: 'Ready to stop' });
      return;
    } else if (body.messages.some(message => message.role === 'user' && message.content.startsWith('Check the reading position'))) {
      frame({ content: 'Start of a long reply' });
      await expandReply.promise;
      frame({ content: '\nAnother line of the reply'.repeat(72) });
      await finishReply.promise;
      frame({ content: '\nEnd of the long reply' }, 'stop');
    } else if (body.messages.some(message => message.role === 'user' && message.content.startsWith('Queued follow-up'))) {
      frame({ content: 'Queue drained.' }, 'stop');
    } else if (body.messages.some(message => message.role === 'tool')) {
      frame({ content: 'Complete answer' });
      await release.promise;
      frame({ content: ' from the fixture.' }, 'stop');
    } else {
      frame({ reasoning_content: 'Hidden live thought' });
      await finishThinking.promise;
      frame({ content: 'Intermediate narration' });
      await requestApproval.promise;
      frame({ tool_calls: [{ index: 0, id: 'write-fixture', type: 'function',
        function: { name: 'file_write', arguments: JSON.stringify({ path: 'ok.txt', mode: 'create', content: 'Approved' }) } }] }, 'tool_calls');
    }
    response.end('data: [DONE]\n\n');
  } catch (error) { response.destroy(error) }
});
provider.listen(0, '127.0.0.1');
await once(provider, 'listening');

const env = { ...process.env, MOKREW_DATA_DIR: data, MOKREW_SURFACE_DIR: join(root, 'surface'),
  MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '', TERM_PROGRAM: '', COLORTERM: 'truecolor' };
let terminal;
let screen;
let exit;
let raw = '';
function start() {
  terminal = spawn(process.execPath, ['dist/tree/cli.js', 'tui'], { cols: 110, rows: 32, name: 'xterm-256color', env });
  screen = tuiScreen(terminal, 110, 32);
  raw = '';
  terminal.onData(data => { raw = (raw + data).slice(-30_000) });
  exit = new Promise(resolve => terminal.onExit(resolve));
}
const wait = (text, label = text) => screen.wait(frame => frame.includes(text), label, 16000);
const top = text => screen.wait(() => screen.lines()[0].includes(text), text, 16000);
function click(text, offset = 0) {
  const y = screen.lines().findIndex(line => line.includes(text));
  assert.ok(y >= 0, 'Missing control: ' + text);
  const line = screen.lines()[y];
  const prefix = line.slice(0, line.indexOf(text));
  let x = 1 + offset;
  for (const glyph of prefix) x += /[\u2e80-\uff60]/u.test(glyph) ? 2 : 1;
  terminal.write('\x1b[<0;' + x + ';' + (y + 1) + 'M');
}
async function focusRow(text) {
  for (let i = 0; i < 36; i++) {
    if (screen.lines().some(line => line.trimStart().startsWith('› ') && line.includes(text))) return;
    terminal.write('\t');
    await delay(65);
  }
  assert.fail('Could not focus row ' + text + '\n' + screen.text());
}
async function stop() {
  terminal.write('\x03');
  const result = await Promise.race([exit, delay(4000).then(() => { throw new Error('TUI exit timeout') })]);
  assert.equal(result.exitCode, 0);
  assert.match(raw, /\x1b\[\?1049l/u);
  screen.dispose();
  terminal = undefined;
  screen = undefined;
}

try {
  const project = await runtime.dispatch('workspace.add', { name: 'Selected workspace', path: workspace });
  const prompt = await runtime.dispatch('template.save', { id: 'tui-review', name: '校对助手', language: 'zh-CN',
    body: 'TUI review for {{ workspace.name }}.\n' + '自动换行'.repeat(25) + 'END-OF-LINE' });
  const french = await runtime.dispatch('template.save', { id: 'tui-fr', name: '法语助手', language: 'fr', body: 'En français.' });
  await runtime.dispatch('provider.set', { id: 'fixture', protocol: 'openai-chat',
    url: 'http://127.0.0.1:' + provider.address().port + '/v1', key: 'test-only',
    customModels: [{ id: 'fixture', levels: [] }, ...Array.from({ length: 18 }, (_, index) => ({
      id: 'lab/model-' + String(index + 1).padStart(2, '0'), levels: ['focused', 'deep'],
    }))],
  });
  await runtime.dispatch('model.use', { modelId: 'fixture' });
  const history = await runtime.dispatch('session.new', { name: 'Paged history', workspace: project.id });
  const date = new Date(0).toISOString();
  runtime.store.write(next => {
    next.sessions.find(item => item.id === history.id).turns = Array.from({ length: 40 }, (_, index) => ({
      id: 'old-' + index, status: 'complete', stage: 'model', startedAt: date, endedAt: date, supplements: [], cancelledSupplements: [], children: [],
      input: { requestId: 'request-' + index, source: { kind: 'user' }, at: date, prompt: '', references: [], text: 'Archived prompt ' + index },
      steps: [{ kind: 'assistant', tools: [], text: 'Historic reply ' + index + '\n```\n' + '0123456789'.repeat(27) + '\n```' }],
    }));
  });

  start();
  await top('会话树');
  const sessionsBefore = runtime.snapshot().sessions.length;

  terminal.write(':search\r');
  await wait('切换会话');
  terminal.write('Paged history\r');
  await top('Paged history');
  await screen.wait(frame => /结束于 \d{4}-\d\d-\d\d \d\d:\d\d/u.test(frame), 'Historical turns include their local end date');
  terminal.write(':copy\r');
  await wait('模型回复');
  terminal.write('\r');
  await screen.wait(() => raw.includes('\x1b]52;c;' + Buffer.from('Historic reply 39').toString('base64').slice(0, 16)), 'Explicit copy uses OSC 52');
  await runtime.dispatch('provider.set', { id: 'alternate', name: 'Alternate', protocol: 'openai-chat',
    url: 'http://127.0.0.1:' + provider.address().port + '/v1', key: 'test-only', customModels: [{ id: 'second-chat-model', levels: [] }] });
  await screen.wait(frame => /fixture ▾.*fixture ▾/u.test(frame), 'New provider arrived in the TUI snapshot');
  terminal.write(':provider\r');
  await wait('Alternate');
  terminal.write('alternate\r');
  await wait('second-chat-model ▾');
  assert.equal(runtime.snapshot().sessions.find(item => item.id === history.id).model.providerId, 'alternate');
  assert.equal(runtime.snapshot().defaultModel.providerId, 'fixture');
  terminal.write(':edit\r');
  await wait('Archived prompt 39');
  await wait('替换');
  terminal.write('\x1b');
  await delay(100);
  terminal.write(':edit\r');
  await screen.wait(frame => !frame.includes('替换'), 'Cancel editing without changing history');
  terminal.write('\x1b');
  await delay(100);
  terminal.write('\x1b');
  await top('会话树');
  terminal.write('\x1bOQ');
  await wait('✓ 会话树');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('✓ 会话树'), 'Page switcher closed');
  click('选择工作区');
  await wait('✓ ' + project.name);
  terminal.write('default\r');
  await screen.wait(frame => !frame.includes('✓ ' + project.name), 'Select default workspace in the tree');
  terminal.write('n');
  await top('会话首页');
  await wait('default ▾', 'New chat follows the workspace selected in the tree');
  click('default ▾');
  await wait('选择工作区');
  await wait(project.name);
  click(project.name);
  await wait(project.name + ' ▾');
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore, 'Choosing a workspace leaves the chat as a draft');
  click('默认系统提示词');
  await wait('✓ 默认系统提示词');
  await wait(prompt.name);
  await wait('当前语言不可用');
  click(french.name);
  await delay(100);
  assert.ok(screen.text().includes('✓ 默认系统提示词'), 'Unavailable prompts cannot replace the home selection');
  assert.equal(screen.text().match(/默认助手/gu)?.length, 1, 'The bundled default is listed once');
  assert.ok(!screen.text().includes('模板'));
  click(prompt.name);
  const selectedPrompt = '系统提示词 · ' + prompt.name;
  await wait(selectedPrompt + ' ▾');
  click(selectedPrompt);
  await wait('✓ ' + prompt.name);
  click('默认系统提示词');
  await wait('默认系统提示词 ▾');
  click('输入详情');
  await wait('系统提示词 · 默认助手 ›');
  terminal.write('\r');
  await wait('mokrew-default');
  await screen.wait(frame => /- 1\/\d+ \+/u.test(frame), 'A long prompt opens on the first page');
  terminal.write('+');
  await screen.wait(frame => /- 2\/\d+ \+/u.test(frame), 'The prompt source can be paged without editing it');
  terminal.write('\x1b');
  await wait('系统提示词 · 默认助手 ›');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('系统提示词 · 默认助手'), 'Returning from the preview preserves the default selection');
  click('默认系统提示词');
  await wait('✓ 默认系统提示词');
  terminal.write('tui-review\r');
  await wait(selectedPrompt + ' ▾', 'Filtering by ID selects the correct system prompt');
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore);

  terminal.write('\x1b[15~');
  await wait('完全');
  terminal.write('\x1b[B\r');
  await wait('授权 ▾');
  terminal.write('\x1b[14~');
  await wait('✓ fixture', 'The model selector highlights the active model');
  await wait('- 1/3 +', 'The long model list has three pages');
  const modelHeader = screen.lines().findIndex(line => line.includes('┌') && line.includes('- 1/3 +'));
  assert.ok(modelHeader >= 0 && screen.lines()[modelHeader + 1].includes('✓ fixture'), 'The model list starts directly below its border');
  assert.ok(!screen.text().includes('⌕'));
  terminal.write('\x1b[61;2u');
  await wait('- 2/3 +', 'Plus advances the model dropdown');
  await wait('lab/model-08');
  terminal.write('-');
  await wait('- 1/3 +', 'Minus returns to the selected model page');
  terminal.write('lab/model-18');
  await screen.wait(frame => frame.includes('lab/model-18') && !frame.includes('lab/model-01'), 'Typing a model ID filters the dropdown');
  assert.equal(runtime.snapshot().defaultModel.modelId, 'fixture');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('选择模型') && frame.includes('fixture ▾'), 'Esc leaves the original model selected');
  terminal.write('\x1b[14~');
  await wait('✓ fixture', 'Reopening starts on the current value');
  terminal.write('lab/model-18\r');
  await wait('lab/model-18 ▾', 'Enter applies the filtered model');
  assert.equal(runtime.snapshot().defaultModel.modelId, 'fixture', 'Choosing a model for the home draft preserves the default');
  click('focused ▾');
  await wait('✓ focused', 'The thinking dropdown marks the active effort');
  terminal.write('\x1b[B');
  await screen.wait(frame => frame.split('\n').some(line => line.includes('›') && line.includes('deep')) && frame.includes('✓ focused'),
    'Moving the highlight keeps the current effort marked');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('✓ focused'), 'The effort dropdown closes without saving');
  terminal.write('\x1b[14~');
  await wait('✓ lab/model-18');
  terminal.write('fixture\r');
  await wait('fixture ▾');
  terminal.write('\x1b[14~');
  await wait('✓ fixture');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('✓ fixture'), 'The model dropdown closes with Escape');
  terminal.write('iWrite a fixture +-\r');
  await wait('思考中', 'Current reasoning has only a live status');
  assert.doesNotMatch(screen.text(), /Hidden live thought|思考过程/u);
  const activity = () => screen.lines().filter(line => /… (思考中|正在生成回复)/u.test(line));
  const [firstPhase] = activity();
  assert.equal(activity().length, 1);
  await screen.wait(() => activity().length === 1 && activity()[0] !== firstPhase, 'Elapsed time advances on one line');
  // Hold a real streaming turn while editing a second request in the same terminal.
  const liveSession = () => runtime.snapshot().sessions.find(item => item.id !== history.id);
  const waitStopButton = () => screen.wait(() => screen.lines().some(line => line.trimEnd().endsWith('停止')),
    'The single button changes to stop');
  await waitStopButton();
  assert.equal(screen.text().match(/停止/g)?.length, 1);
  assert.doesNotMatch(screen.text(), /排队发送|补充发送/u);
  terminal.write('\x1bOR');
  await wait('停止本轮');
  assert.ok(!screen.text().includes('✓ 停止本轮'), 'Stop is a command, never a selected mode');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('停止本轮'), 'Dismiss turn actions without stopping');
  terminal.write('\r');
  terminal.write('@tui-note');
  await wait('tui-note.md');
  terminal.write('\r');
  await wait('@tui-note.md');
  await wait('排队发送 ▾', 'An attachment alone activates the queue action');
  terminal.write('inspect-next\r');
  await wait('1. inspect-next');
  assert.equal(liveSession().queue[0].references.length, 1);
  terminal.write('return-to-me');
  await wait('return-to-me');
  terminal.write('\x1b[20~');
  await wait('暂停队列');
  terminal.write('\r');
  await wait('补充本轮');
  await wait('撤回到草稿');
  terminal.write('\r');
  await wait('保存修改');
  terminal.write('-edited\r');
  await wait('1. inspect-next-edited');
  await wait('return-to-me');
  assert.equal(liveSession().queue[0].references.length, 1);
  await wait('排队发送 ▾');
  terminal.write('\x1b[13~');
  await wait('✓ 排队发送');
  await wait('停止本轮并暂停后续排队');
  terminal.write('\x1b[B\r');
  await wait('补充发送 ▾');
  assert.ok(screen.text().includes('return-to-me'));
  screen.resize(28, 16);
  await screen.wait(() => screen.lines().some(line => line.includes('补充发送 ▾') && !line.includes('fixture')),
    'The selected action remains legible in a narrow terminal');
  screen.resize(110, 32);
  await screen.wait(() => screen.lines().some(line => line.includes('补充发送 ▾') && line.includes('fixture')),
    'Resizing preserves the current mode');
  assert.equal(liveSession().turns[0].supplements?.length ?? 0, 0);
  assert.equal(liveSession().queue.length, 1);
  terminal.write('\r');
  await wait('待并入 1');
  await waitStopButton();
  assert.equal(liveSession().turns[0].supplements[0].text, 'return-to-me');
  terminal.write('\x1b[20~');
  await wait('暂停队列');
  terminal.write('\r');
  await wait('撤回到草稿');
  terminal.write('\r');
  await screen.wait(frame => !frame.includes('待并入 1') && frame.includes('return-to-me'), 'Withdraw the pending supplement to the input');
  await wait('排队发送 ▾', 'The next input starts in queue mode');
  terminal.write('\x1b[19~');
  await wait('待并入 1');
  terminal.write('\x1b[20~');
  await wait('清空排队');
  click('清空排队');
  await wait('确认清空普通排队消息');
  terminal.write('\x1b[B\r');
  await screen.wait(() => !liveSession().queue.length, 'Only the queued request was cleared');
  assert.equal(liveSession().turns[0].supplements.length, 1);
  await wait('暂停队列');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('暂停队列'), 'Return to the current turn');
  finishThinking.resolve();
  await wait('Intermediate narration');
  assert.equal(activity().length, 1);
  terminal.write('\x1b[15~');
  await wait('完全', 'The permission picker is available before the tool asks for approval');
  requestApproval.resolve();
  await wait('请求授权', 'Approval dialog opens automatically for the current session');
  await wait('ok.txt');
  await wait('允许创建「ok.txt」吗？');
  assert.doesNotMatch(screen.text(), /Approved|查看写入内容|查看操作参数/u);
  assert.ok(screen.text().includes('仅此文件 · 当前会话'));
  assert.ok(!screen.text().includes('所在目录'), 'scope choices start collapsed');
  click('仅此文件');
  await wait('所在目录');
  click('所在目录');
  await wait('所在目录 · 当前会话');
  click('工作区「');
  await wait('下的所有会话');
  assert.ok(screen.text().includes('允许并记住'));
  assert.equal(existsSync(join(workspace, 'ok.txt')), false);
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore + 1);
  const created = runtime.snapshot().sessions.find(item => item.id !== history.id);
  assert.equal(created.workspaceId, project.id);
  assert.equal(created.template.id, prompt.id);
  assert.ok(prompts[0].includes('TUI review for ' + project.name + '.'));
  assert.equal(created.permissionMode, 'approval');
  assert.ok(created.turns[0].input.text.endsWith('+-'));
  assert.doesNotMatch(screen.text(), /Hidden live thought|思考过程/u);
  const pending = () => runtime.snapshot().sessions.find(item => item.id === created.id).turns[0].steps
    .flatMap(step => step.tools ?? []).find(tool => tool.state === 'permission')?.authorization?.id;
  const original = pending();
  assert.ok(original);
  terminal.write('\x1b[<0;2;2M');
  await delay(120);
  assert.ok(screen.text().includes('下的所有会话'), 'A backdrop click does not dismiss or reset the review');
  terminal.write('\x1bOQ');
  await wait('✓ 会话');
  terminal.write('\x1b');
  await wait('允许并记住', 'Closing the page menu restores the active review');
  terminal.write('\x1b');
  await top('会话树');
  await wait('等待授权');
  click('Paged history');
  await wait('› 进入');
  terminal.write('\r');
  await top('Paged history');
  await wait('Historic reply');
  assert.ok(!screen.text().includes('允许并记住'));
  terminal.write('\x1b');
  await top('会话树');
  click('等待授权');
  await wait('› 进入');
  terminal.write('\r');
  await wait('允许并记住', 'Re-entering the session automatically restores the pending approval');
  assert.equal(pending(), original);
  assert.ok(!existsSync(join(workspace, 'ok.txt')));
  assert.ok(screen.text().includes('仅此文件 · 当前会话'), 'reopening defaults to a narrow grant');
  click('允许并记住');
  await wait('Complete answer', 'The reply is visible before the final event');
  assert.doesNotMatch(screen.text().split('Complete answer').at(-1), /结束于 \d/u);
  assert.equal(activity().length, 1);
  assert.doesNotMatch(screen.text(), /Hidden live thought|思考过程|ok\.txt/u);
  const streamed = screen.lines().findIndex(line => line.includes('Complete answer'));
  const streamCell = screen.cell(screen.lines()[streamed].indexOf('Complete answer'), streamed);
  assert.ok(!screen.text().includes(answer));
  const queued = await runtime.dispatch('message.send', { session: created.id, text: 'Queued follow-up' });
  assert.equal(queued.state, 'queued');
  assert.ok(liveSession().turns[0].steps.some(step => step.kind === 'supplement' && step.input.text === 'return-to-me'));
  await wait('排队消息 1');
  assert.ok(screen.text().includes('1. Queued follow-up'));
  release.resolve();
  await wait(answer, 'Full final reply');
  await wait('Queue drained.');
  await screen.wait(frame => /Queue drained\.[\s\S]*结束于 \d\d:\d\d/u.test(frame), 'Queued turn ends with a clock time');
  assert.ok(prompts.every(body => body.includes('TUI review for ' + project.name + '.')));
  assert.ok(!screen.text().includes(selectedPrompt + ' ▾'));
  click('输入详情');
  await wait(selectedPrompt + ' ›');
  click(selectedPrompt);
  await wait('TUI review for {{ workspace.name }}.');
  await wait('END-OF-LINE', 'The full source wraps long lines inside the read-only panel');
  screen.resize(52, 20);
  await screen.wait(frame => frame.includes('END-OF-LINE') && frame.split('\n').filter(line => line.includes('自动换行')).length >= 5,
    'The read-only prompt reflows in a narrow terminal');
  screen.resize(110, 32);
  await screen.wait(frame => frame.includes('END-OF-LINE') && frame.split('\n').filter(line => line.includes('自动换行')).length === 3,
    'Widening the terminal restores the larger line width');
  terminal.write('\x1b');
  await wait(selectedPrompt + ' ›');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes(selectedPrompt), 'Returning to a session leaves the selector hidden');
  assert.equal(runtime.snapshot().sessions.find(item => item.id === created.id).template.id, prompt.id);
  assert.ok(!screen.text().includes('排队消息 1'));
  assert.equal(readFileSync(join(workspace, 'ok.txt'), 'utf8'), 'Approved');
  assert.match(screen.lines()[1], /─{8,}/u);
  const startColumn = text => {
    const line = screen.lines().find(line => line.includes(text));
    assert.ok(line, 'Missing transcript text: ' + text);
    return line.indexOf(text);
  };
  const left = startColumn('─'.repeat(8));
  const right = left + screen.lines()[1].trim().length;
  assert.ok(screen.lines()[2].includes('Write a fixture +-'), 'The transcript starts immediately below its separator');
  for (const message of ['Write a fixture +-', 'Queued follow-up']) {
    assert.equal(startColumn(message) + message.length, right - 1, 'User messages share a right edge with one cell of padding');
  }
  const replyColumn = left + 2;
  assert.equal(startColumn('Intermediate narration'), replyColumn, 'A reply accompanying a tool remains visible');
  assert.equal(startColumn('Complete answer'), replyColumn, 'Assistant messages have their own inset');
  assert.equal(startColumn('Queue drained.'), replyColumn);
  const cell = (text, column) => screen.cell(column, screen.lines().findIndex(line => line.includes(text)));
  const bubble = cell('Complete answer', replyColumn).getBgColor();
  assert.equal(streamCell.getBgColor(), bubble, 'Streaming and settled replies share their bubble style');
  const background = cell('Queue drained.', left - 1).getBgColor();
  if (!cell('Queue drained.', replyColumn).isBgDefault()) {
    assert.notEqual(bubble, background, 'The assistant bubble stands out from the timeline');
    assert.equal(cell('Queue drained.', left).getBgColor(), bubble, 'Bubble padding has the same fill as its text');
    assert.notEqual(cell('Write a fixture +-', right - 2).getBgColor(), bubble, 'User and assistant fills differ');
  }
  assert.ok(!screen.text().split('\n').some(line => line.trim() === '对话'));
  assert.ok(!screen.text().includes('正在生成回复'));
  assert.doesNotMatch(screen.text(), /Hidden live thought|思考过程/u);
  assert.equal(activity().length, 0);
  assert.doesNotMatch(screen.text(), /ok\.txt|write-fixture|Hidden live thought/u);
  const stored = runtime.store.read().sessions.find(item => item.id === created.id).turns[0];
  assert.equal(stored.steps[0].reasoning, 'Hidden live thought');
  assert.equal(stored.steps[0].tools[0].result.ok, true);

  await runtime.dispatch('message.send', { session: created.id, text: 'Hold for stop' });
  await wait('Ready to stop');
  await waitStopButton();
  terminal.write('ikeep-draft');
  await wait('排队发送 ▾');
  click('排队发送 ▾', 9);
  await wait('✓ 排队发送');
  click('停止本轮');
  await screen.wait(frame => !liveSession().activeTurnId && frame.includes('keep-draft') && !frame.includes('排队发送 ▾'),
    'Stop from the primary button keeps the draft and returns to send');
  assert.equal(liveSession().queue.length, 0);

  terminal.write('\x1bOQ');
  await wait('✓ 会话');
  terminal.write('\x1b[A\r');
  await top('会话树');
  click('Paged history');
  await screen.wait(frame => frame.split('\n').some(line => line.includes('› 进入')), 'The session menu offers Enter');
  terminal.write('\r');
  await top('Paged history');
  await wait('↔ 1/3');
  const heading = () => screen.lines()[0];
  const pager = /- (\d+)\/\d+ \+/u;
  assert.match(heading(), pager);
  assert.ok(!heading().includes('回到最新'));
  terminal.write('\x1b[6;2~');
  await wait('↔ 2/3');
  const codePage = () => screen.lines().find(line => /^\s*\d{60,}\s*$/u.test(line))?.trim();
  assert.equal(codePage(), '0123456789'.repeat(10), 'The second code page starts after the bubble inset');
  terminal.write('\x1b[6;2~');
  await wait('↔ 3/3');
  assert.equal(codePage(), '0123456789'.repeat(7), 'The last page includes all remaining columns');
  terminal.write('\x1b[5;2~');
  await wait('↔ 2/3');
  terminal.write('\x1b[5;2~');
  await wait('↔ 1/3');
  const position = heading().match(pager);
  assert.ok(position && Number(position[1]) > 1);
  const latest = '- ' + position[1] + '/';
  const earlier = '- ' + (Number(position[1]) - 1) + '/';
  const atLatest = () => heading().includes(latest) && !heading().includes('回到最新');
  const atEarlier = () => heading().includes(earlier) && heading().includes('回到最新');
  terminal.write('\x1b[5~');
  await screen.wait(atEarlier, 'Paging back brings the jump action into the heading');
  assert.ok(heading().indexOf('回到最新') > heading().indexOf('Paged history'));
  assert.ok(heading().indexOf('回到最新') < heading().search(pager));
  click('回到最新');
  await screen.wait(atLatest, 'The jump action reaches the newest page and disappears');

  terminal.write('i-');
  await screen.wait(atEarlier, 'Minus pages the transcript when the focused draft is empty');
  terminal.write('\x1b[57413u');
  await screen.wait(atLatest, 'Enhanced keypad plus returns to the latest page');
  terminal.write('Draft +-');
  await wait('Draft +-', 'A draft in progress still takes literal plus and minus');
  terminal.write('\x1b');
  await wait('F6 焦点');
  terminal.write('-');
  await screen.wait(atEarlier, 'Minus pages the transcript after leaving the composer');
  assert.ok(screen.text().includes('Draft +-'));
  terminal.write('+');
  await screen.wait(atLatest, 'Plain plus returns to the latest page');
  terminal.write('-');
  await screen.wait(atEarlier, 'Minus pages back on the main keyboard');
  terminal.write('=');
  await screen.wait(atLatest, 'The shared plus/equal key also pages forward');

  terminal.write('\x1b[5~');
  await screen.wait(atEarlier, 'Page Up also pages back');
  const marker = screen.lines().map(line => line.match(/(?:Archived prompt|Historic reply) \d+/u)?.[0]).find(Boolean);
  assert.ok(marker);
  const width = () => screen.lines()[1]?.match(/─+/u)?.[0].length;
  screen.resize(77, 29);
  await screen.wait(frame => width() === 73 && frame.includes(marker), 'Resizing retains the reading anchor');
  screen.resize(110, 32);
  await screen.wait(frame => width() === 104 && frame.includes(marker), 'Widening retains the same reading anchor');
  terminal.write('\x1b[<65;22;9M');
  await screen.wait(atLatest, 'The wheel advances to the last page');
  await stop();

  start();
  await top('Paged history');
  await screen.wait(atLatest, 'Restart retains the last-page position');

  runtime.store.write(next => {
    const session = next.sessions.find(item => item.id === history.id);
    session.goal = { id: 'history-goal', objective: 'Review historic output', status: 'complete' };
    const last = session.turns.at(-1);
    last.steps.unshift({ kind: 'supplement', input: { ...last.input, requestId: 'extra', text: 'Added detail' } });
    last.input = { ...last.input, directive: 'goal', text: last.input.text + '\n**原文**',
      references: [{ kind: 'resource', id: 'brief', name: 'brief.md' }] };
    const tool = (id, name) => ({ id, name, input: {}, state: 'done', result: { ok: true, text: 'Done' } });
    session.turns.at(-1).goalCheck = { status: 'complete', sessionId: 'history-check', turnId: 'check',
      result: { outcome: 'complete', evidence: ['Verified historic reply.'], gaps: [] }, usage: { total: 264 },
      steps: [
        { kind: 'assistant', text: 'Internal checker narration', tools: [tool('read', 'goal_read_parent_turns')] },
        { kind: 'assistant', text: '', tools: [tool('again', 'goal_read_parent_turns'), tool('verdict', 'goal_check_result')] },
      ] };
  });
  await wait('Review historic output');
  assert.equal(startColumn('**原文**'), startColumn('Archived prompt 39'), 'Multiline prompts keep a common left edge and literal formatting');
  assert.equal(startColumn('Added detail') + 'Added detail'.length, right - 1, 'Supplemental messages are right aligned');
  assert.equal(startColumn('↳ brief.md') + '↳ brief.md'.length, right, 'Attachments sit above the user message on the right');
  assert.equal(screen.lines().find(line => line.trim() === '目标')?.indexOf('目标'), right - 4);
  assert.ok(screen.text().includes('Historic reply 39'));
  const noLog = () => assert.doesNotMatch(screen.text(), /检查记录|Internal checker|goal_read_parent_turns|goal_check_result|读取会话轮次|目标检查用量|Verified historic reply/u);
  noLog();
  const seen = new Set();
  for (;;) {
    for (const [row] of screen.text().matchAll(/(?:Archived prompt|Historic reply) \d+/gu)) seen.add(row);
    const page = Number(heading().match(pager)?.[1]);
    assert.ok(page >= 1);
    if (page === 1) break;
    terminal.write('\x1b[5~');
    await screen.wait(() => heading().includes('- ' + (page - 1) + '/'), 'Previous page of the conversation');
  }
  assert.equal(seen.size, 80, 'Paging through conversation must not skip a prompt or reply');
  click('回到最新');
  await wait('Historic reply 39');
  noLog();

  const updateCheck = (status, check) => runtime.store.write(next => {
    const session = next.sessions.find(item => item.id === history.id);
    session.goal.status = status;
    session.goal.checkingTurnId = check.status === 'running' ? check.turnId : undefined;
    session.turns.at(-1).goalCheck = { sessionId: 'history-check', ...check };
  });
  updateCheck('active', { turnId: 'retry', status: 'running' });
  await wait('正在检查目标');
  noLog();
  updateCheck('blocked', { turnId: 'retry', status: 'failed' });
  await wait('本轮检查未能得出结论，可以重新检查。');
  assert.doesNotMatch(screen.text(), /正在核对|检查记录/u);
  updateCheck('partial', { turnId: 'partial', status: 'complete',
    result: { outcome: 'partial', evidence: ['Verified local copy.'], gaps: [],
      skipped: [{ item: 'Remote copy', reason: 'Drive missing', evidence: 'Mount unavailable' }] } });
  await wait('部分完成');
  noLog();
  assert.doesNotMatch(screen.text(), /Mount unavailable|检查记录|正在检查目标/u);
  click('Review historic output');
  await wait('编辑目标');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('编辑目标'), 'Close goal menu');

  runtime.store.write(next => {
    const last = next.sessions.find(item => item.id === history.id).turns.at(-1);
    last.input = { ...last.input, source: { kind: 'goal' }, directive: undefined, references: [], text: 'Internal continuation prompt' };
    last.steps = [{ kind: 'assistant', reasoning: 'Collapsed explanation', text: 'Reviewing files', tools: [
      { id: 'read', name: 'file_read', input: { path: 'missing.txt' }, state: 'done', result: { ok: false, text: 'File not found' } },
      { id: 'exit', name: 'terminal_run', input: { command: 'test -f missing.txt' }, state: 'done', result: { ok: true, text: 'Exit 1', value: { code: 1 } } },
    ] }];
  });
  await wait('自动续跑');
  assert.match(screen.text(), /── ↳ 自动续跑 ──/u, 'Automatic continuation is a divider, not a user message');
  assert.doesNotMatch(screen.text(), /Internal continuation prompt|Collapsed explanation/u);
  assert.doesNotMatch(screen.text(), /思考过程|missing\.txt|File not found|退出 1|Collapsed explanation/u);
  // Grow the real streamed reply while the user reads an earlier page.
  await runtime.dispatch('message.send', { session: history.id, text: 'Check the reading position' });
  await wait('Start of a long reply');
  terminal.write('iq');
  await wait('Draft +-q');
  terminal.write('\x7f');
  await screen.wait(frame => frame.includes('Draft +-') && !frame.includes('Draft +-q'), 'Backspace during a response');
  terminal.write('\x1b');
  await wait('F6 焦点');
  const pages = () => heading().match(/- (\d+)\/(\d+) \+/u)?.slice(1).map(Number);
  for (const key of ['-', '-', '+', '-']) {
    const expected = pages()[0] + (key === '-' ? -1 : 1);
    terminal.write(key);
    await screen.wait(() => pages()?.[0] === expected, 'Page through history during a response');
  }
  const historyLines = () => screen.text().match(/(?:Historic reply|Archived prompt) \d+/gu);
  const anchored = historyLines(), [page, total] = pages();
  assert.ok(anchored?.length);
  expandReply.resolve();
  await screen.wait(() => pages()?.[1] > total, 'The pending reply gained pages');
  assert.equal(pages()[0], page);
  assert.deepEqual(historyLines(), anchored);
  finishReply.resolve();
  click('回到最新');
  await wait('End of the long reply');
  assert.ok(!heading().includes('回到最新'));
  console.log('TUI retained the same history while the current response added pages', {page, total, anchored});

  const candidate = await runtime.dispatch('session.new', { name: 'Archive candidate', workspace: project.id });
  const removable = await runtime.dispatch('session.new', { name: 'Archive removal' });
  const removedArchive = await runtime.dispatch('session.archive.add', { id: removable.id });
  terminal.write('\x1bOQ');
  await wait('✓ 会话');
  terminal.write('\x1b[A\r');
  await top('会话树');
  await wait(candidate.name);
  await focusRow(candidate.name);
  terminal.write('\r');
  await top(candidate.name);
  terminal.write('\x1b');
  await top('会话树');
  await focusRow(candidate.name);
  terminal.write('\x1b[21~');
  await wait('重命名', 'F10 exposes session actions');
  terminal.write('\x1b[A\r');
  await screen.wait(frame => !frame.includes(candidate.name), 'Archiving removes the session from the active tree');
  const archivedCandidate = runtime.snapshot().sessions.find(session => session.id === candidate.id);
  assert.equal(archivedCandidate.archive.workspaceId, project.id);
  click('归档');
  await top('归档');
  const clock = new Intl.DateTimeFormat('zh-CN', {
    year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
  });
  await wait(candidate.name + ' · ' + clock.format(new Date(archivedCandidate.archive.at)), 'The archived name includes its archive timestamp');
  await wait(removable.name + ' · ' + clock.format(new Date(removedArchive.archive.at)));
  const archiveRows = screen.lines();
  for (const [group, name] of [[project.name, candidate.name], ['default', removable.name]]) {
    const header = archiveRows.findIndex(line => line.includes('▾ ' + group));
    assert.ok(header >= 0 && header < archiveRows.findIndex(line => line.includes(name)));
  }
  await focusRow(candidate.name);
  terminal.write('\r');
  await wait('› 还原');
  await wait('永久删除');
  await wait('查看记录');
  terminal.write('\r');
  await screen.wait(frame => !frame.includes(candidate.name), 'Restoring removes the session from the archive page');
  assert.equal(runtime.snapshot().sessions.find(session => session.id === candidate.id).workspaceId, project.id);

  const confirmRemoval = async () => {
    await focusRow(removable.name);
    terminal.write('\r');
    await wait('› 还原');
    terminal.write('\x1b[B\r');
    await wait('永久删除「' + removable.name + '」？');
  };
  await confirmRemoval();
  terminal.write('\r');
  await screen.wait(frame => !frame.includes('永久删除「') && frame.includes(removable.name), 'Cancel leaves the archived session intact');
  assert.ok(runtime.snapshot().sessions.find(session => session.id === removable.id)?.archive);
  await confirmRemoval();
  terminal.write('\x1b[B\r');
  await wait('暂无归档会话', 'Confirmed deletion empties the archive');
  assert.ok(!runtime.snapshot().sessions.some(session => session.id === removable.id));

  await runtime.dispatch('settings.set', { values: { appearance: { theme: 'light', conversationSize: 19 } } });
  terminal.write('\x1bOQ');
  await wait('✓ 归档');
  terminal.write('\x1b[A\r');
  await top('设置');
  await wait('语言 · 简体中文 ▾');
  assert.ok(!/主题|阅读字号|外观/u.test(screen.text()));
  click('语言 · 简体中文');
  await wait('✓ 简体中文');
  terminal.write('\x1b[A\r');
  await top('Settings');
  await wait('Language · English ▾');
  const appearance = runtime.snapshot().settings.runtime.appearance;
  assert.equal(appearance.language, 'en-US');
  assert.equal(appearance.theme, 'light');
  assert.equal(appearance.conversationSize, 19);
  click('Language · English');
  await wait('✓ English');
  terminal.write('\x1b[B\r');
  await top('设置');

  click('模型提供商');
  await wait('新增自定义提供商');
  click('新增自定义提供商');
  await wait('名称 ·');
  click('名称 ·');
  terminal.write('PTY provider\r');
  await wait('名称 · PTY provider');
  click('协议 ·');
  await wait('OpenAI Chat Completions');
  click('OpenAI Chat Completions');
  await wait('协议 · OpenAI Chat Completions');
  click('API 地址 ·');
  const url = 'http://127.0.0.1:' + provider.address().port + '/v1';
  terminal.write(url + '\r');
  await wait('API 地址 · ' + url);
  click('API Key ·');
  terminal.write('fixture-key\r');
  await wait('API Key · •••••');
  assert.ok(!screen.text().includes('fixture-key'));
  click('模型列表 ·');
  terminal.write('local-model\r');
  await screen.wait(frame => frame.split('\n').some(line => line.includes('模型列表 ·') && line.includes('local-model')),
    'Provider form displays the saved model ID');
  click('测试连接');
  await wait('连接成功 · local-model');
  assert.ok(!runtime.snapshot().providers.some(entry => entry.name === 'PTY provider'));
  click('保存');
  await screen.wait(() => runtime.snapshot().providers.some(entry => entry.name === 'PTY provider' && entry.url === url), 'Provider saved by TUI');
  await stop();
  console.log('TUI verified session search, scoped provider selection, edit and cancel, copy, keyboard navigation, system prompt selection, reset, model requests and read-only previews, grouped archives, language settings, paging, anchored controls, message bubbles, single-line activity, single-button queue, steer and stop, hidden execution records, goal status, streamed replies, approval, and provider editing.');
} finally {
  finishThinking.resolve();
  requestApproval.resolve();
  release.resolve();
  expandReply.resolve();
  finishReply.resolve();
  if (terminal) try { terminal.kill() } catch {}
  screen?.dispose();
  provider.close();
  provider.closeAllConnections();
  await host.close();
  rmSync(root, { recursive: true, force: true, maxRetries: 5 });
}
