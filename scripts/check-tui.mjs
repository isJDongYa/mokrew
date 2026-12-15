import assert from 'node:assert/strict';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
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
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
const lockProbe = createServer().listen(0, '127.0.0.1');
await once(lockProbe, 'listening');
process.env.MOKREW_TEST_RUNTIME_LOCK_PORT = String(lockProbe.address().port);
await new Promise(resolve => lockProbe.close(resolve));
const host = await Host.open(data);
const runtime = host.runtime;
const release = Promise.withResolvers();
const answer = 'Complete answer from the fixture.';
const provider = createServer(async (request, response) => {
  try {
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const body = JSON.parse(Buffer.concat(chunks).toString());
    const title = body.messages?.[0]?.content?.startsWith('根据第一条消息生成会话标题。');
    response.setHeader('content-type', 'text/event-stream');
    const frame = (delta, finish) => response.write('data: ' + JSON.stringify({ choices: [{ delta, finish_reason: finish }] }) + '\n\n');
    if (title) frame({ content: 'Terminal fixture' }, 'stop');
    else if (body.messages.some(message => message.content === 'Reply with OK.')) frame({ content: 'OK' }, 'stop');
    else if (body.messages.some(message => message.role === 'user' && message.content.startsWith('Queued follow-up'))) {
      frame({ content: 'Queue drained.' }, 'stop');
    } else if (body.messages.some(message => message.role === 'tool')) {
      frame({ content: 'Complete answer' });
      await release.promise;
      frame({ content: ' from the fixture.' }, 'stop');
    } else {
      frame({ content: 'Intermediate narration' });
      frame({ tool_calls: [{ index: 0, id: 'write-fixture', type: 'function',
        function: { name: 'file_write', arguments: JSON.stringify({ path: 'ok.txt', mode: 'create', content: 'Approved' }) } }] }, 'tool_calls');
    }
    response.end('data: [DONE]\n\n');
  } catch (error) { response.destroy(error) }
});
provider.listen(0, '127.0.0.1');
await once(provider, 'listening');

const env = { ...process.env, MOKREW_DATA_DIR: data, MOKREW_SURFACE_DIR: join(root, 'surface'),
  MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '', TERM_PROGRAM: '' };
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
function click(text) {
  const y = screen.lines().findIndex(line => line.includes(text));
  assert.ok(y >= 0, 'Missing control: ' + text);
  const line = screen.lines()[y];
  const prefix = line.slice(0, line.indexOf(text));
  let x = 1;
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

  terminal.write('\x1bOQ');
  await wait('✓ 会话树');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('✓ 会话树'), 'Page switcher closed');
  terminal.write('n');
  await top('会话首页');
  click('default ▾');
  await wait('选择工作区');
  await wait(project.name);
  click(project.name);
  await wait(project.name + ' ▾');
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore, 'Choosing a workspace leaves the chat as a draft');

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
  assert.equal(runtime.snapshot().defaultModel.modelId, 'lab/model-18');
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
  await wait('请求授权', 'Approval dialog opens automatically for the current session');
  await wait('ok.txt');
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore + 1);
  const created = runtime.snapshot().sessions.find(item => item.id !== history.id);
  assert.equal(created.workspaceId, project.id);
  assert.equal(created.permissionMode, 'approval');
  assert.ok(created.turns[0].input.text.endsWith('+-'));
  assert.ok(screen.text().includes('Intermediate narration'));
  terminal.write('\x1b');
  await screen.wait(frame => frame.includes('等待授权') && !frame.includes('同意并记住'), 'Escape returns to the pending tool');
  assert.ok(!existsSync(join(workspace, 'ok.txt')));
  terminal.write('\x1b[15~');
  await wait('同意并记住', 'F5 reopens the pending approval');
  click('同意并记住');
  await wait('Complete answer', 'The reply is visible before the final event');
  assert.ok(!screen.text().includes(answer));
  const queued = await runtime.dispatch('message.send', { session: created.id, text: 'Queued follow-up' });
  assert.equal(queued.state, 'queued');
  await wait('排队消息 1');
  assert.ok(screen.text().includes('1. Queued follow-up'));
  release.resolve();
  await wait(answer, 'Full final reply');
  await wait('Queue drained.');
  assert.ok(!screen.text().includes('排队消息 1'));
  assert.equal(readFileSync(join(workspace, 'ok.txt'), 'utf8'), 'Approved');
  assert.match(screen.lines()[1], /─{8,}/u);
  assert.ok(screen.lines()[2].includes('Write a fixture +-'), 'The transcript starts immediately below its separator');
  assert.ok(!screen.text().split('\n').some(line => line.trim() === '对话'));
  assert.ok(!screen.text().includes('正在生成回复'));
  assert.ok(screen.text().includes('Intermediate narration'));
  await screen.wait(frame => frame.split('\n').some(line => line.includes('▸') && line.includes('ok.txt')), 'Tool details are collapsed');
  click('ok.txt');
  await screen.wait(frame => frame.split('\n').some(line => line.includes('▾') && line.includes('ok.txt')), 'Tool details open in the same timeline');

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
    session.turns.at(-1).goalCheck = { status: 'complete', sessionId: 'history-check', turnId: 'check',
      result: { outcome: 'complete', evidence: ['Verified historic reply.'], gaps: [] } };
  });
  await wait('Review historic output');
  click('目标检查');
  await wait('Verified historic reply.');
  assert.ok(screen.text().includes('Historic reply 39'), 'Expanded checks keep the associated reply on screen');
  const seen = new Set();
  for (;;) {
    for (const [row] of screen.text().matchAll(/(?:Archived prompt|Historic reply) \d+/gu)) seen.add(row);
    const page = Number(heading().match(pager)?.[1]);
    assert.ok(page >= 1);
    if (page === 1) break;
    terminal.write('\x1b[5~');
    await screen.wait(() => heading().includes('- ' + (page - 1) + '/'), 'Previous page of the expanded transcript');
  }
  assert.equal(seen.size, 80, 'Paging after expansion must not skip a prompt or reply');
  click('回到最新');
  await wait('Verified historic reply.');
  click('Review historic output');
  await wait('编辑目标');
  terminal.write('\x1b');
  await screen.wait(frame => !frame.includes('编辑目标'), 'Close goal menu');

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
  await screen.wait(frame => frame.includes('› 进入') && frame.split('\n').some(line => /归档\s*│/u.test(line)), 'Enter on a session offers Enter and Archive');
  terminal.write('\x1b[B\r');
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
  console.log('TUI verified grouped archives with timestamps, language settings, paging, anchored controls, streamed replies, tool disclosure, approval, and provider editing.');
} finally {
  release.resolve();
  if (terminal) try { terminal.kill() } catch {}
  screen?.dispose();
  provider.close();
  provider.closeAllConnections();
  await host.close();
  rmSync(root, { recursive: true, force: true, maxRetries: 5 });
}
