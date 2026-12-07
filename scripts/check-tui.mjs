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

const root = mkdtempSync(join(tmpdir(), 'mokrew-single-dock-'));
const data = join(root, 'data');
const workspace = join(root, 'selected');
mkdirSync(workspace);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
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
    else if (body.messages.some(message => message.role === 'tool')) {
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
    url: 'http://127.0.0.1:' + provider.address().port + '/v1', modelId: 'fixture', key: 'test-only' });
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
  terminal.write('\r');
  await wait('选择工作区');
  await wait(project.name + ' ·');
  terminal.write('\x1b[B\r');
  await wait('工作区 · ' + project.name);
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore, 'Choosing a workspace leaves the chat as a draft');

  terminal.write('\x1b[15~');
  await wait('完全');
  terminal.write('\x1b[B\r');
  await wait('[授权]');
  terminal.write('iWrite a fixture +-\r');
  await wait('请求授权', 'Approval dialog opens automatically for the current session');
  await wait('ok.txt');
  assert.equal(runtime.snapshot().sessions.length, sessionsBefore + 1);
  const created = runtime.snapshot().sessions.find(item => item.id !== history.id);
  assert.equal(created.workspaceId, project.id);
  assert.equal(created.permissionMode, 'approval');
  assert.ok(created.turns[0].input.text.endsWith('+-'));
  assert.ok(!screen.text().includes('Intermediate narration'));
  terminal.write('\x1b');
  await screen.wait(frame => frame.includes('等待授权') && !frame.includes('同意并记住'), 'Escape returns to the pending tool');
  assert.ok(!existsSync(join(workspace, 'ok.txt')));
  terminal.write('\x1b[15~');
  await wait('同意并记住', 'F5 reopens the pending approval');
  click('同意并记住');
  await wait('正在生成回复', 'Tools ran and the model began the final reply');
  assert.ok(!screen.text().includes('Complete answer'));
  release.resolve();
  await wait(answer, 'Full final reply');
  assert.equal(readFileSync(join(workspace, 'ok.txt'), 'utf8'), 'Approved');
  assert.ok(!screen.text().includes('正在生成回复'));
  assert.ok(!screen.text().includes('Intermediate narration'));

  terminal.write('\x1bOQ');
  await wait('✓ 会话');
  terminal.write('\x1b[A\r');
  await top('会话树');
  click('Paged history');
  await top('Paged history');
  await wait('H 1/3');
  terminal.write('\x1b[43;2u');
  await wait('H 2/3');
  terminal.write('\x1b[45;2u');
  await wait('H 1/3');
  const position = screen.text().match(/V (\d+)\/\d+/u);
  assert.ok(position && Number(position[1]) > 1);
  terminal.write('-');
  await wait('V ' + (Number(position[1]) - 1) + '/');
  terminal.write('+');
  await wait('V ' + position[1] + '/');
  await stop();

  start();
  await top('Paged history');
  await wait('V ' + position[1] + '/');
  terminal.write('\x1bOQ');
  await wait('✓ 会话');
  terminal.write('\x1b[B\r');
  await top('设置');
  click('主题');
  await wait('会话字号');
  terminal.write('\x1b[B\r');
  await wait('浅色');
  terminal.write('\x1b[B\r');
  await wait('主题 · 浅色');
  click('保存');
  await screen.wait(() => runtime.snapshot().settings.runtime?.appearance?.theme === 'light', 'Common appearance settings saved');
  await screen.wait(frame => !frame.includes('恢复默认'), 'Appearance form closed');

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
  await wait('local-model');
  click('测试连接');
  await wait('连接成功 · local-model');
  assert.ok(!runtime.snapshot().providers.some(entry => entry.name === 'PTY provider'));
  click('保存');
  await screen.wait(() => runtime.snapshot().providers.some(entry => entry.name === 'PTY provider' && entry.url === url), 'Provider saved by TUI');
  await stop();
  console.log('Single Dock, keyboard focus, home workspace picker, shared composer, approval, formal reply, V/H paging, settings and provider connection passed.');
} finally {
  release.resolve();
  if (terminal) try { terminal.kill() } catch {}
  screen?.dispose();
  provider.close();
  provider.closeAllConnections();
  await host.close();
  rmSync(root, { recursive: true, force: true, maxRetries: 5 });
}
