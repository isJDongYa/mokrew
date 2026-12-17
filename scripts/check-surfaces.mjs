import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { promisify } from 'node:util';
import { spawn as pty } from 'node-pty';
import { tuiScreen } from './tui-screen.mjs';
import { checkWindowHeaders } from './check-window-headers.mjs';
import { measureTextWidth } from '../dist/tree/node_modules/@mokrew/growth.tui.framework/dist/width.js';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { changeWindowLayout, initialWindowLayout } from '../dist/tree/node_modules/@mokrew/workbench/dist/window-layout.js';

const home = mkdtempSync(join(tmpdir(), 'echo-ws-'));
const data = join(home, 'data');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(home, 'mokrew');
const host = await Host.open(data, { port: 0 });
const chrome = process.env.MOKREW_CHROME ?? (
  process.platform === 'darwin' ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' : '/usr/bin/google-chrome');
const profile = join(home, 'browser');
let child;
let wire;
let tui;
let screen;
let site;
let continueComposerReply;
let finishComposerReply;
let finishAutomaticRetry;
const retryText = 'Keep this draft when the reply is interrupted.';
const liveReasoning = 'First I will check the conversation state. ' + '核对连续输出与可见宽度。'.repeat(100)
  + 'Then I will verify the in-progress response.';
const lastReasoning = ' Finally I will confirm the visible answer. 👩🏽‍💻';
const homeInput = 'Review the referenced project. Please write a plan.';
const homeTitle = '项目审查计划';
const queuedFixture = 'Hold the current test turn until stopped.';
const riskFixture = 'Remove the isolated approval fixture directory.';
const riskCommand = 'rm -r approval-fixture-directory';
try {
  const runtime = host.runtime;
  const workspace = await runtime.dispatch('workspace.add', { name: 'Surface fixture', path: home });
  await runtime.dispatch('workspace.select', { id: workspace.id });
  const otherWorkspace = await runtime.dispatch('workspace.add', { name: 'Other group', path: mkdtempSync(join(home, 'other-')) });
  const notes = join(otherWorkspace.path, 'notes');
  mkdirSync(join(notes, 'private'), { recursive: true });
  mkdirSync(join(notes, 'Empty folder'));
  const fileIcons = {
    'package.json': 'nodejs', Dockerfile: 'docker', 'App.tsx': 'react_ts', 'Cargo.toml': 'toml',
    'go.mod': 'go-mod', 'logo.svg': 'svg', 'pnpm-lock.yaml': 'pnpm', '.env': 'tune', 'types.d.ts': 'typescript-def',
  };
  for (const name of Object.keys(fileIcons)) writeFileSync(join(notes, name), '');
  writeFileSync(join(notes, 'Long file name '.repeat(6) + '.txt'), '');
  const guidePath = join(notes, 'guide.md');
  const guide = '# Surface guide\r\nStart Needle and NEEDLE.\r\n';
  writeFileSync(guidePath, guide);
  const previewCode = 'const message = "$price$";';
  const inlineExtensions = [
    'Press <kbd>Enter</kbd> on the <mark style="font-weight: 600" onclick="return false">selected item</mark>. Literal `<kbd>Enter</kbd>`.', '',
    '<details open><summary>HTML details</summary>',
    '<p>Block HTML content.</p>', '</details>', '',
    'H~2~O and x^2^, ~~removed~~. Escaped x\\^2^ and literal `H~2~O x^2^`.', '',
  ];
  const liveReply = ['**Visible while streaming**', '', '```ts', previewCode, '```'].join('\n');
  const conversationReply = [
    '### Review complete', '', '[TOC]', '', '> The workspace changes are ready to record.', '',
    '## Results', '', '| Area | Result |', '| --- | --- |', '| Documents | Checked |', '',
    '### Verification', '', '- [x] Checked the workbench', '', 'Inline $a^2$ and literal `$price$`.', '',
    ...inlineExtensions,
    '```ts', previewCode, '```', '', '```mermaid', 'flowchart LR', '  draft_text[Draft] --> review_text[Review]', '```', '',
    '#### Next step', '', 'Verify the saved changes.',
  ].join('\n');
  const toolCommand = [
    "printf 'retained' > run-effect.txt", "printf '%s\\n' '**raw terminal**'", 'i=1',
    'while [ "$i" -le 18 ]; do printf "line %s\\n" "$i"; i=$((i+1)); done',
    'while [ ! -f .release-fixture-command ]; do sleep 0.1; done', 'printf "diagnostic\\n" >&2',
  ].join('\n');
  mkdirSync(join(home, 'tool-fixtures'));
  const hitPrefix = '09:15:07 POST /upload ';
  writeFileSync(join(home, 'tool-fixtures', 'matches.txt'),
    Array.from({ length: 160 }, () => hitPrefix + 'Preview hit ' + 'abcdefghijklmnopqrstuvwxyz '.repeat(6)).join('\n'));
  const changedToolFile = join(home, 'tool-fixtures', 'zz-tool-changes.txt');
  writeFileSync(changedToolFile, 'Change this line.\n');
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="48"><rect width="120" height="48" fill="tomato"/></svg>';
  const shortFormula = '\\frac{\\partial f}{\\partial x} = 2\\sqrt{a}x';
  const wideFormula = Array.from({ length: 48 }, (_, index) => 'a_{' + index + '}').join(' + ');
  const matrix = ['\\begin{matrix}', 'a & b \\\\', 'c & d', '\\end{matrix}'].join('\n');
  const bracketedArray = ['\\left(', '\\begin{array}{cc}', '1 & 0 \\\\', '0 & 1', '\\end{array}', '\\right)'].join('\n');
  const nestedExponent = 'e^{x^{2}+y^{2}}';
  writeFileSync(join(home, 'reading-preview.md'), [
    '# Editor preview', '', '*Reading notes*', '', '[[目录]]', '', '[最后一节](#最后一节)', '',
    '## Usage', '', '> A compact editor preview.', '',
    '| Input | Count |', '| --- | ---: |', '| Document | 26 |', '',
    '- [x] Read the notes', '- [ ] Apply the edits', '',
    'Inline $a^2$ and \\(b^2\\), with literal `$price$`.', '',
    ...inlineExtensions,
    '$$', 'E = mc^2', '$$', '',
    '```tex', 'x = \\frac{1}{2}', '```', '',
    'K = \\frac{1}{2}mv^2', '',
    '$$y^2 + 1$$', '', '> ```math', '> z_1', '> ```', '',
    '> \\[', '> q^2', '> \\]', '',
    shortFormula, '', '$$', wideFormula, '$$', '',
    matrix, '', bracketedArray, '',
    '多层上标：' + nestedExponent, '',
    '绝对值：$\\left\\frac{dx}{dy} \\right', '$', '',
    '范数：$\\left\\\\vec{v} \\right\\', '$', '',
    'A braced superscript x^{ab}^.', '',
    '\\begin{matrix}', 'This is an unfinished example.', '',
    'Costs $5 and $10.', '', '    user_config = dev_value', '',
    'Invalid formula \\(\\unknownFixtureMath{x}\\).', '',
    'A footnote reference[^surface].', '', '[^surface]: Shared preview note.', '',
    '```ts', previewCode, '```', '',
    '```text', 'longCodeLine'.repeat(32), '```', '',
    '```mermaid', 'flowchart LR', '  Draft --> Preview', '```', '',
    '```mermaid', 'this is not a Mermaid diagram', '```', '',
    '<h4 id="html-destination">HTML destination</h4>', '', '[Jump to HTML](#html-destination)', '',
    '## Usage', '', '## 最后一节', '', 'End of the document.', '',
  ].join('\n'));
  writeFileSync(join(home, 'editor-logo.svg'), svg);
  writeFileSync(join(notes, 'private', 'keep.md'), 'Keep needle.\n');
  writeFileSync(join(notes, 'ignore.txt'), 'Keep needle.\n');
  const first = await runtime.dispatch('session.new', { name: 'Fixture Session', workspace: workspace.id });
  const nested = await runtime.dispatch('session.new', { name: 'Fixture child', workspace: workspace.id,
    systemPrompt: 'Check the fixture as a delegated task.' });
  runtime.store.write(next => { next.sessions.find(item => item.id === nested.id).parentId = first.id });
  const standalone = await runtime.dispatch('session.new', { name: 'Loose fixture' });
  const defaultId = runtime.snapshot().defaultWorkspaceId;
  assert.equal(standalone.workspaceId, defaultId);
  const defaultDirectory = runtime.snapshot().workspaces.find(item => item.id === defaultId).path;
  const referenceRoot = join(defaultDirectory, 'src', 'pdf', 'domain');
  const referenceFile = join(referenceRoot, 'parser.ts');
  const referenceFolder = join(referenceRoot, 'ast-models');
  mkdirSync(referenceFolder, { recursive: true });
  writeFileSync(referenceFile, 'export const fixture = true;\n');
  const browserSkill = join(runtime.store.paths.skills, 'web-reference');
  mkdirSync(browserSkill, { recursive: true });
  writeFileSync(join(browserSkill, 'SKILL.md'), '---\nname: Web reference fixture\ndescription: A browser reference check\n---\nRead the cited evidence.\n');
  const complete = (query, kind, scope) => runtime.dispatch('workspace.complete', { workspace: defaultId, query, kind, scope });
  assert.equal((await complete('src/prsr', 'file')).entries[0]?.path, referenceFile);
  assert.equal((await complete('src/.../astm', 'directory')).entries[0]?.path, referenceFolder);
  assert.equal((await complete('guide.md', 'file')).entries.length, 0);
  const absolute = await complete(join(notes, 'gui'), 'file');
  assert.equal(absolute.scope, 'global');
  assert.equal(absolute.entries[0]?.path, guidePath);
  for (let i = 1; i <= 19; i++) {
    await runtime.dispatch('session.new', { name: 'Paging fixture ' + i, workspace: workspace.id });
  }
  const specimens = [
    ['sample1.docx', '.office-page', '加粗'], ['sample1.xlsx', '.grid-table td[title="A1"]', '加粗'],
    ['sample1.pptx', '.slide-surface > .slide-shape', '替换文字'],
    ['SamplePDF-500kb-Text-Images-Links-9Pages.pdf', 'canvas.pdf-page', '适应宽度'],
  ];
  const testSamples = process.env.MOKREW_SURFACE_FIXTURES ?? '../../test_echo_code/test1';
  for (const [name] of specimens) {
    const source = name === 'sample1.docx'
      ? join(testSamples, '__echoink_document_fixtures__/docx/docx-42-northbank-inspection-reader.docx')
      : join(testSamples, 'files', name);
    copyFileSync(source, join(home, name));
  }
  writeFileSync(join(home, 'fixture.ts'), 'export const fixture = true;\n"ready".toUpperCase();\n'
    + '// Fixture text through the ordinary editor read endpoint.\n'.repeat(500)
    + 'export const lastLine = true;\n');
  const terminal = await runtime.dispatch('terminal.start', { session: first.id });
  await runtime.dispatch('terminal.write', { id: terminal.id,
    input: "i=0; while [ \"$i\" -lt 64 ]; do printf 'terminal fixture %s\\n' \"$i\"; i=$((i+1)); done; printf '%s\\n' 'pty-ok'; exit 7\r" });
  await until(async () => (await runtime.dispatch('terminal.read', { id: terminal.id })).exit?.code === 7, 'interactive terminal exit');
  assert.match((await runtime.dispatch('terminal.read', { id: terminal.id })).data, /pty-ok/);
  console.log('Interactive terminal streams output and exit status');

  tui = pty(process.execPath, ['dist/tree/cli.js', 'tui'], {
    cols: 105, rows: 28, name: 'xterm-256color',
    env: { ...process.env, MOKREW_DATA_DIR: data, MOKREW_SURFACE_DIR: join(home, 'surface'), MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '' },
  });
  screen = tuiScreen(tui, 105, 28);
  const frame = screen.text;
  const top = () => screen.lines()[0];
  await until(() => [workspace.name, 'Fixture Session', 'Fixture child', 'mokrew', 'Loose fixture']
    .every(name => frame().includes(name)), 'TUI grouped session tree');
  assert.ok(top().includes('会话树'));
  assert.ok(!top().includes(workspace.name));
  const clickTuiText = label => {
    const lines = screen.lines();
    const row = lines.findIndex(line => line.includes(label));
    assert.ok(row >= 0, label);
    const column = measureTextWidth(lines[row].slice(0, lines[row].indexOf(label))) + 1;
    tui.write(`\x1b[<0;${column};${row + 1}M`);
  };
  tui.write('\x1bOQ');
  await screen.wait(text => text.includes('✓ 会话树') && text.includes('设置'), 'TUI can open settings');
  tui.write('\x1b[B\x1b[B\r');
  await screen.wait(text => top().includes('设置') && text.includes('模型提供商'), 'TUI shows model settings');
  clickTuiText('模型提供商');
  await screen.wait(text => text.includes('上下文窗口上限 · 256K'), 'TUI shows the default context window');
  clickTuiText('上下文窗口上限');
  await screen.wait(text => text.includes('✓ 256K') && text.includes('模型默认'), 'TUI context choices are available');
  tui.write('\x1b[B\r');
  await screen.wait(text => text.includes('上下文窗口上限 · 512K'), 'TUI saves the selected context window');
  assert.equal(await runtime.dispatch('settings.get', { key: 'contextWindowLimit' }), '512K');
  await runtime.dispatch('settings.set', { values: { contextWindowLimit: '256K' } });
  await screen.wait(text => text.includes('上下文窗口上限 · 256K'), 'TUI receives the runtime setting update');
  tui.write('\x1b');
  await screen.wait(() => top().includes('会话树'), 'TUI returns to the tree after editing settings');
  screen.resize(82, 15);
  await screen.wait(text => /- 1\/\d+ \+/u.test(text) && text.includes('+/- 翻页'), 'TUI shows plus/minus pagination');
  assert.ok(!frame().includes('PgUp') && !frame().includes('PgDn'));
  tui.write('\x1b[61;2u');
  await screen.wait(text => text.includes('- 2/'), 'A plus reported with Shift advances a vertical page');
  tui.write('-');
  await screen.wait(text => text.includes('- 1/'), 'Minus goes back one page');
  tui.write('\x1b[6~');
  await screen.wait(text => text.includes('- 2/'), 'TUI PageDown advances a whole tree page');
  tui.write('\x1b[<64;22;9M');
  await screen.wait(text => text.includes('- 1/'), 'TUI wheel returns a whole tree page');
  const pagerRow = screen.lines().findIndex(line => /- 1\/\d+ \+/u.test(line));
  const pagerColumn = screen.lines()[pagerRow].indexOf('+') + 1;
  tui.write(`\x1b[<0;${pagerColumn};${pagerRow + 1}M`);
  await screen.wait(text => text.includes('- 2/'), 'Clicking the visible plus advances one page');
  tui.write('\x1b[5~');
  await screen.wait(text => text.includes('- 1/'), 'TUI PageUp returns a whole tree page');
  screen.resize(105, 28);
  tui.write('\x1bOQ');
  await until(() => frame().includes('✓ 会话树') && frame().includes('设置'), 'TUI page chooser');
  tui.write('\x1b[B\r');
  await until(() => top().includes('会话首页') && frame().includes('落墨生音…') && /┌─{8,}┐/u.test(frame()),
    'TUI opens the composer with a plain border on its own page');
  assert.ok(!frame().includes('输入消息'));
  tui.write('i中文🙂');
  await screen.wait(text => text.includes('中文🙂'), 'TUI writes into the focused field');
  tui.write('\x1b[1;2D改');
  await screen.wait(text => text.includes('中文改'), 'TUI replaces a selected grapheme');
  const clickedRow = screen.lines().findIndex(line => line.includes('中文改'));
  const clickedColumn = screen.lines()[clickedRow].indexOf('中文改') + 3;
  tui.write(`\x1b[<0;${clickedColumn};${clickedRow + 1}MX`);
  await screen.wait(text => text.includes('中X文改'), 'TUI places the cursor at the clicked column');
  tui.write('\x7f\x1b[F');
  tui.write('\n@src/prsr');
  await screen.wait(text => text.includes('parser.ts') && text.includes('工作区内'), 'TUI smart file reference in workspace');
  tui.write('\t');
  await screen.wait(text => text.includes('@parser.ts ×') && !text.includes('@src/prsr'), 'TUI accepts a file reference with Tab');
  tui.write('@@src/.../astm');
  await screen.wait(text => text.includes('引用目录') && text.includes('ast-models'), 'TUI skips intermediate folders');
  tui.write('\r');
  await screen.wait(text => text.includes('@parser.ts × @@ast-models ×'), 'TUI accepts the directory reference');
  tui.write('/wbrf');
  await screen.wait(text => text.includes('Web reference fixture'), 'TUI completes a fuzzy slash skill');
  tui.write('\t');
  await screen.wait(text => text.includes('@parser.ts × @@ast-models × /Web reference fixture ×'), 'TUI keeps all three typed references');
  tui.write('@guide.md');
  await screen.wait(text => text.includes('未找到匹配内容'), 'TUI scopes relative paths to the current workspace');
  tui.write('\x07');
  await screen.wait(text => text.includes('全局') && text.includes('› guide.md'), 'TUI switches path matching to global');
  tui.write('\r');
  await screen.wait(text => text.includes('@parser.ts × @@ast-models × /Web reference fixture × @guide.md ×'), 'TUI accepts the global match');
  tui.write('\x1b[15~');
  await screen.wait(text => text.includes('会话权限') && text.includes('✓ 只读'), 'TUI permissions open an anchored dropdown');
  tui.write('\x1b');
  await screen.wait(text => !text.includes('会话权限') && text.includes('中文改'), 'TUI closes the dropdown and retains the draft');
  tui.write('\x1b[A\x1b[F');
  screen.resize(34, 10);
  await screen.wait(text => text.includes('中文改') && text.includes('发送'), 'TUI narrow view preserves input and send');
  tui.write(':');
  await screen.wait(text => text.includes('中文改:'), 'TUI treats colon as text while editing');
  tui.write('\x1b');
  await screen.wait(text => text.includes('F6 焦点'), 'TUI leaves the field with Escape');
  tui.write(':q');
  await screen.wait(text => text.includes('quit') && text.includes(':q'), 'TUI opens a command field and completion list');
  assert.ok(!frame().includes('命令面板'));
  tui.write('\r');
  await screen.wait(text => text.includes('找不到这条命令') && text.includes('quit'), 'An incomplete command reports an error and keeps its suggestion');
  tui.write('\t');
  await screen.wait(text => text.includes(':quit') && !text.includes('找不到这条命令'), 'TUI command completion fills the field and clears the error');
  tui.write('\x1b');
  await screen.wait(text => !text.includes(':quit') && text.includes('中文改:'), 'TUI command close restores the prior page and draft');
  const tuiDraft = async () => (await runtime.dispatch('workbench.list')).find(item => item.kind === 'composer'
    && item.workspaceId === defaultId && !item.sessionId);
  await until(async () => (await tuiDraft())?.value.text === '中文改:\n', 'TUI persisted its draft with newline and caret position');
  assert.deepEqual((await tuiDraft()).value.references.map(item => item.kind), ['file', 'directory', 'skill', 'file']);
  const ended = new Promise(resolve => tui.onExit(resolve));
  tui.write(':quit\r');
  assert.equal((await Promise.race([ended, sleep(3000).then(() => { throw new Error('TUI did not exit') })])).exitCode, 0);
  tui = undefined;
  await runtime.dispatch('workbench.save', { kind: 'composer', slot: (await tuiDraft()).slot, workspace: defaultId, value: null });
  console.log('TUI verified single pages, keyboard and wheel navigation, editing, dropdowns, command completion, and typed references');

  if (!existsSync(chrome)) throw new Error('Chrome not found. Set MOKREW_CHROME for the browser fixture.');
  child = spawn(chrome, ['--headless=new', '--no-first-run', '--remote-debugging-port=0', '--user-data-dir=' + profile, 'about:blank'], { stdio: 'ignore' });
  const marker = join(profile, 'DevToolsActivePort');
  let port;
  await until(() => {
    if (!existsSync(marker)) return false;
    const [value, socket] = readFileSync(marker, 'utf8').split('\n');
    if (!/^[1-9]\d{0,4}$/u.test(value) || !socket?.startsWith('/devtools/browser/')) return false;
    port = value;
    return true;
  }, 'headless Chrome');
  const root = 'http://127.0.0.1:' + port;
  const [target] = await fetch(root + '/json/list').then(result => result.json());
  wire = new WebSocket(target.webSocketDebuggerUrl);
  await once(wire, 'open');
  let serial = 0;
  function call(method, params) {
    const id = ++serial;
    return new Promise((resolve, reject) => {
      const timeout = setTimeout(() => { wire.removeEventListener('message', answer); reject(new Error(method + ' timed out')) }, 4500);
      function answer(event) {
        const frame = JSON.parse(event.data);
        if (frame.id !== id) return;
        wire.removeEventListener('message', answer);
        clearTimeout(timeout);
        if (frame.error) reject(new Error(frame.error.message)); else resolve(frame.result);
      }
      wire.addEventListener('message', answer);
      wire.send(JSON.stringify({ id, method, params }));
    });
  }
  async function evaluate(expression) {
    const reply = await call('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true });
    if (reply.exceptionDetails) throw new Error(reply.exceptionDetails.exception?.description ?? reply.exceptionDetails.text);
    return reply.result.value;
  }
  const resize = (width, height) => call('Emulation.setDeviceMetricsOverride', {
    width, height, screenWidth: width, screenHeight: height, deviceScaleFactor: 1, mobile: false,
  });
  const setting = label => evaluate(`document.querySelector(${JSON.stringify('.settings-tabs button[aria-label="' + label + '"]')}).click()`);
  const dockId = view => evaluate(`document.querySelector(${JSON.stringify('.dock[data-view="' + view + '"]')})?.dataset.dock`);
  const rail = view => evaluate(`document.querySelector(${JSON.stringify('#activity [data-rail-view="' + view + '"]')}).click()`);
  const moveWindow = async (view, dock) => {
    const control = JSON.stringify('#activity [data-rail-view="' + view + '"]');
    await evaluate(`document.querySelector(${control}).dispatchEvent(new KeyboardEvent('keydown', {
      key: 'ContextMenu', bubbles: true, cancelable: true,
    }))`);
    const choices = 'Array.from(document.querySelectorAll("[role=menu] [role=menuitem]"))';
    assert.equal(await evaluate(choices + '.length'), 8);
    await evaluate(`${choices}.find(item => item.getAttribute('aria-label').split(' · ')[0] === ${JSON.stringify('Dock ' + dock)}).click()`);
  };
  const openFileTree = async () => {
    if (!(await dockId('files'))) await rail('files');
  };
  const management = action => evaluate(`document.querySelector(${JSON.stringify(action)}).click()`);
  const closeManagement = () => management('.management-header button:last-child');
  const backManagement = () => management('.management-header button:first-child');
  const openLayouts = async () => {
    await rail('account');
    assert.equal(await evaluate('document.querySelector(".management-home").firstElementChild.querySelector(".account-identity strong")?.textContent'), '未登录');
    await management('[data-management-focus=module-layout]');
  };
  const restoreLayout = async () => {
    await openLayouts();
    await management('.management-layout button[aria-label=恢复默认布局]');
    await closeManagement();
  };
  const pathPicker = 'document.querySelector(".path-picker[open]")';
  const pickerRow = name => `Array.from(${pathPicker}.querySelectorAll('.path-picker-row')).find(row => row.textContent === ${JSON.stringify(name)})`;
  const pickerAccept = pathPicker + '?.querySelector(".path-picker-accept")';
  const shot = async name => {
    if (!process.env.MOKREW_TEST_SCREENSHOTS) return;
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true)))))');
    const capture = await call('Page.captureScreenshot', { format: 'png' });
    writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, name + '.png'), Buffer.from(capture.data, 'base64'));
  };
  const scrollbarPaint = selector => evaluate(`(() => {
    const view = document.querySelector(${JSON.stringify(selector)});
    const bar = getComputedStyle(view, '::-webkit-scrollbar');
    const thumb = getComputedStyle(view, '::-webkit-scrollbar-thumb');
    return { size: [bar.width, bar.height], inset: thumb.borderTopWidth, clip: thumb.backgroundClip, color: thumb.backgroundColor };
  })()`);
  await resize(680, 900);
  const browserLayout = JSON.stringify(changeWindowLayout(initialWindowLayout(), { type: 'show', window: 'browser' }));
  const layoutKey = 'mokrew:' + runtime.snapshot().tree + ':window-layout';
  await call('Page.enable');
  // The workbench permits SVG blobs as images only. Inspect them at creation time.
  await call('Page.addScriptToEvaluateOnNewDocument', { source: `(() => {
    const create = URL.createObjectURL;
    const revoke = URL.revokeObjectURL;
    const diagrams = window.testDiagrams = new Map();
    URL.createObjectURL = blob => {
      const url = create(blob);
      if (blob.type === 'image/svg+xml') diagrams.set(url, blob);
      return url;
    };
    URL.revokeObjectURL = url => { diagrams.delete(url); revoke(url) };
  })()` });
  const { identifier } = await call('Page.addScriptToEvaluateOnNewDocument', {
    source: 'localStorage.setItem(' + JSON.stringify(layoutKey) + ', ' + JSON.stringify(browserLayout) + ')',
  });
  await call('Page.navigate', { url: host.address.url });
  await until(() => evaluate('Boolean(document.querySelector(".dock[data-window=sessions]"))'), 'Web restores the compact layout without the desktop browser');
  await call('Page.removeScriptToEvaluateOnNewDocument', { identifier });
  assert.equal(await evaluate('Boolean(document.querySelector(".login"))'), false, 'the local address opens directly');
  assert.equal(await evaluate('sessionStorage.getItem("mokrew-token")'), null);
  assert.equal(await evaluate('document.querySelector("#status").getBoundingClientRect().height'), 24);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=browser], .dock[data-window=browser]"))'), false);
  assert.equal(await evaluate('document.querySelector("[data-rail-view=sessions]").getAttribute("aria-pressed")'), 'true');
  await resize(1280, 900);
  await until(() => evaluate('innerWidth === 1280'), 'Web desktop width restored');
  await restoreLayout();
  await until(() => evaluate('document.querySelectorAll(".dock").length === 2 && document.body.innerText.includes("Fixture Session")'), 'Web default Docks');
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), defaultId);
  const homeLayout = `(() => {
    const heading = document.querySelector('.session-home-title');
    const scope = document.querySelector('.session-home-scope');
    const composer = document.querySelector('.session-home .composer');
    const title = heading.getBoundingClientRect();
    const [mark, wordmark] = Array.from(heading.children, item => item.getBoundingClientRect());
    const controls = scope.getBoundingClientRect();
    const input = composer.getBoundingClientRect();
    const controlStyles = Array.from(scope.querySelectorAll('.session-home-control, .session-workspace-select'),
      control => getComputedStyle(control));
    return {
      brand: Array.from(heading.children, mark => mark.textContent).join(' '),
      horizontal: mark.right < wordmark.left && Math.abs(mark.top + mark.bottom - wordmark.top - wordmark.bottom) <= 2,
      aboveInput: controls.height > 0 && title.bottom <= controls.top && controls.bottom <= input.top,
      aligned: Math.abs(controls.left - input.left) <= 1 && controls.right <= input.right + 1,
      selectors: scope.matches(':has(.session-workspace-select):has(.session-template-button)'),
      flatControls: controlStyles.every(style => style.borderWidth === '0px' && style.backgroundColor === 'rgba(0, 0, 0, 0)'),
      header: Boolean(document.querySelector('.window-header .session-home-scope')),
    };
  })()`;
  const expectedHomeLayout = {
    brand: '墨伴 Mokrew', horizontal: true, aboveInput: true, aligned: true, selectors: true, flatControls: true, header: false,
  };
  assert.deepEqual(await evaluate(homeLayout), expectedHomeLayout, 'home controls sit between the title and composer');
  const typeReference = (value, caret = value.length) => evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    editor.focus();
    editor.value = ${JSON.stringify(value)};
    editor.setSelectionRange(${caret}, ${caret});
    editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  })()`);
  await typeReference('/wbrf');
  await until(() => evaluate('Boolean(document.querySelector(\'[data-skill-reference="web-reference"]\'))'), 'the Web slash command opens the skills picker');
  await evaluate('document.querySelector(\'[data-skill-reference="web-reference"]\').click()');
  const choosePath = path => evaluate(`document.querySelectorAll('[data-reference-path]').forEach(item => { if (item.dataset.referencePath === ${JSON.stringify(path)}) item.click() })`);
  const hasPath = path => evaluate(`Array.from(document.querySelectorAll('[data-reference-path]')).some(item => item.dataset.referencePath === ${JSON.stringify(path)})`);
  await typeReference('before @src/prsr after', 'before @src/prsr'.length);
  await until(() => hasPath(referenceFile), 'Web file matching skips intermediate folders');
  await choosePath(referenceFile);
  await until(() => evaluate('document.querySelector(".composer textarea").value === "before after"'), 'validation finishes before the file token is removed');
  await typeReference('@@src/astm');
  await until(() => hasPath(referenceFolder), 'Web directory matching skips intermediate folders');
  await choosePath(referenceFolder);
  await typeReference('@guide.md');
  await until(() => evaluate('document.querySelector(".composer-reference-status")?.textContent === "无"'), 'Web initially searches the current workspace');
  await evaluate('document.querySelector(".composer-reference-scope").click()');
  await until(() => hasPath(guidePath), 'Web global search includes a path outside the current workspace');
  await choosePath(guidePath);
  const referencesBeforeDrop = runtime.store.read().resources.length;
  await evaluate(`(() => {
    const transfer = new DataTransfer();
    transfer.items.add(new File(['Reference body'], 'web-reference.txt', { type: 'text/plain' }));
    document.querySelector('.composer').dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, cancelable: true }));
  })()`);
  const currentReferences = async () => (await runtime.dispatch('workbench.list')).find(item =>
    item.kind === 'composer' && item.workspaceId === defaultId && !item.sessionId)?.value.references ?? [];
  await until(async () => {
    const values = await currentReferences();
    return values.length === 4 && values.some(item => item.kind === 'skill' && item.id === 'web-reference' && item.content === undefined)
      && [referenceFile, referenceFolder, guidePath].every(path => values.some(item => item.path === path));
  }, 'the Web draft retains skill IDs and local and global file paths');
  assert.equal(runtime.store.read().resources.length, referencesBeforeDrop);
  await evaluate(`document.querySelectorAll('.composer-attachment > button:last-child').forEach(control => control.click())`);
  await until(async () => (await currentReferences()).length === 0, 'the Web draft clears each reference kind');
  console.log('Web verified caret-aware slash skills, fuzzy workspace and global paths, and managed file references in the home draft');
  await shot('chat-home-dark');
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440 && document.querySelectorAll(".dock").length === 1'), 'narrow home window');
  if (!(await dockId('session'))) await rail('session');
  assert.deepEqual(await evaluate(homeLayout), expectedHomeLayout, 'home controls stay aligned in a narrow window');
  await shot('chat-home-narrow');
  await resize(1280, 900);
  await until(() => evaluate('innerWidth === 1280 && document.querySelectorAll(".dock").length === 2'), 'restored home window');
  const leftDock = await dockId('sessions');
  const centerDock = await dockId('session');
  const bounds = await evaluate('Array.from(document.querySelectorAll(".dock"), dock => dock.getBoundingClientRect().left)');
  assert.ok(bounds[1] > bounds[0]);
  assert.equal(await evaluate('document.querySelectorAll("#activity button").length > 0'), true);
  assert.equal(await evaluate('Math.round(document.querySelector("#activity").getBoundingClientRect().width)'), 48);
  assert.equal(await evaluate('Math.round(document.querySelector("#activity .icon").getBoundingClientRect().width)'), 22);
  await checkWindowHeaders(evaluate);
  assert.equal(await evaluate('getComputedStyle(document.querySelector(".dock")).borderInlineEndWidth'), '0px');
  assert.deepEqual(await evaluate('[...document.querySelectorAll("#activity .rail-utility button")].map(button => button.dataset.railView)'), ['account']);
  assert.ok(await evaluate('Boolean(document.querySelector("#activity .account-avatar .icon"))'), 'the signed-out Web client uses the default avatar');
  assert.equal(await evaluate('Boolean(document.querySelector("#activity [data-rail-view=browser], #activity [data-rail-view=external-browser-tabs]"))'), false);
  await evaluate('document.querySelector("#activity .rail-main button:last-of-type").focus()');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Tab', windowsVirtualKeyCode: 9 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Tab', windowsVirtualKeyCode: 9 });
  assert.equal(await evaluate('document.activeElement.getAttribute("aria-label")'), '管理中心');
  await until(() => evaluate('document.querySelector("[role=tooltip]")?.textContent === "管理中心"'), 'keyboard tooltip for the management avatar');
  assert.ok(await evaluate('document.querySelector("[role=tooltip]").getBoundingClientRect().left >= document.activeElement.getBoundingClientRect().right'));
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await evaluate('document.querySelector(".composer button[aria-label=配置模型]").click()');
  assert.equal(await dockId('session'), centerDock);
  assert.equal(await evaluate('document.querySelector("#workbench").inert'), true);
  const builtinProvider = 'section[aria-label=未连接] [data-preset-id=deepseek]';
  await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(builtinProvider) + '))'),
    'provider settings list built-in connections');
  assert.ok(await evaluate('Boolean(document.querySelector("section[aria-label=已连接]") && document.querySelector("button[aria-label=新增自定义提供商]"))'));
  await management(builtinProvider);
  const keyDialogLayout = `(() => {
    const dialog = document.querySelector('.provider-form:modal');
    const key = dialog.querySelector('input[type=password]');
    const panel = dialog.getBoundingClientRect();
    const field = key.getBoundingClientRect();
    return {
      centered: Math.abs(panel.left + panel.right - innerWidth) <= 1 && Math.abs(panel.top + panel.bottom - innerHeight) <= 1,
      inside: panel.left >= 12 && panel.right <= innerWidth - 12 && panel.top >= 12 && panel.bottom <= innerHeight - 12,
      width: panel.width, keyWidth: field.width, keyHeight: field.height,
      focused: key === document.activeElement,
    };
  })()`;
  const wideKeyDialog = await evaluate(keyDialogLayout);
  assert.ok(wideKeyDialog.centered && wideKeyDialog.inside && wideKeyDialog.focused && wideKeyDialog.width >= 560
    && wideKeyDialog.keyWidth >= 500 && wideKeyDialog.keyHeight >= 44, JSON.stringify(wideKeyDialog));
  await shot('provider-key-dark');
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440 && innerHeight === 695'), 'narrow provider settings window');
  const narrowKeyDialog = await evaluate(keyDialogLayout);
  assert.ok(narrowKeyDialog.centered && narrowKeyDialog.inside && narrowKeyDialog.focused
    && narrowKeyDialog.keyWidth >= 360 && narrowKeyDialog.keyHeight >= 44, JSON.stringify(narrowKeyDialog));
  await shot('provider-key-narrow');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate('!document.querySelector(".provider-form") && document.activeElement.dataset.presetId === "deepseek"'),
    'Escape closes the key dialog and restores provider focus');
  await resize(1280, 900);
  await until(() => evaluate('innerWidth === 1280 && innerHeight === 900'), 'restored provider settings window');
  await backManagement();
  await shot('management-dark');
  await management('.management-home button[aria-label="MCP 服务"]');
  assert.ok(await evaluate(`document.querySelector('button[aria-label="添加 MCP 服务"]').getClientRects().length > 0`));
  await backManagement();
  await management('.management-home button[aria-label=系统提示词模板]');
  assert.ok(await evaluate('Boolean(document.querySelector(".management-library .prompt-toolbar button[aria-label=添加模板]"))'));
  await evaluate(`(() => {
    const search = document.querySelector('.management-library .prompt-toolbar input[type=search]');
    search.value = 'PROMPT.EN.MD';
    search.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('.management-library .prompt-language-row'), row => row.title)`),
    ['PROMPT.en.md']);
  await backManagement();
  await management('.management-home button[aria-label=设置]');
  assert.equal(await evaluate('document.querySelector(".settings-tabs button[aria-label=授权]")'), null);
  await setting('常规');
  await shot('settings-dark');
  await closeManagement();
  await rail('archived');
  assert.equal(await dockId('archived'), centerDock);
  assert.equal(await dockId('session'), undefined);
  await rail('session');
  assert.equal(await dockId('archived'), undefined);
  await rail('search');
  assert.equal(await dockId('search'), leftDock);
  await checkWindowHeaders(evaluate);
  await rail('sessions');
  const selectorFor = (attribute, id) => `document.querySelector(${JSON.stringify(`[data-${attribute}="${id}"]`)})`;
  const primaryGroup = selectorFor('workspace', workspace.id);
  const secondaryGroup = selectorFor('workspace', otherWorkspace.id);
  const defaultGroup = selectorFor('workspace', defaultId);
  const treeRow = selectorFor('session', first.id);
  const childRow = selectorFor('session', nested.id);
  const looseRow = selectorFor('session', standalone.id);
  const chatLabel = 'document.querySelector("[data-window=session] .window-title")?.textContent';
  const openChat = async (id = first.id) => {
    if (!(await dockId('sessions'))) await rail('sessions');
    const row = selectorFor('session', id);
    await until(() => evaluate(`Boolean(${row})`), 'the chat is present in the tree');
    await evaluate(`${row}.querySelector('.tree-label').click()`);
  };
  const openHome = async group => {
    if (!(await dockId('sessions'))) await rail('sessions');
    await evaluate(`${group}.querySelector('.tree-create').click()`);
  };
  assert.equal(await evaluate(`${primaryGroup}.closest('.dock') === document.querySelector('.dock') && Boolean(${defaultGroup} && ${looseRow})`), true);
  assert.ok(await evaluate('!document.querySelector("#activity select")'));
  assert.ok(await evaluate(`${childRow}.querySelector('.tree-label').getBoundingClientRect().left
    > ${treeRow}.querySelector('.tree-label').getBoundingClientRect().left`), 'child session is visually indented');
  await evaluate(`${treeRow}.querySelector('.tree-label').click()`);
  assert.equal(await evaluate(chatLabel), first.name);
  assert.ok(await evaluate('!document.querySelector("[data-view=session] .tabrow select")'));
  await evaluate(`${childRow}.querySelector('.tree-label').click()`);
  assert.equal(await evaluate(chatLabel), nested.name);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=session]").length'), 1);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-window=session] .tabs"))'), false);
  await evaluate(`${treeRow}.querySelector('.tree-label').click()`);
  await evaluate(`document.querySelector('[data-window="session"] .dock-nav-menu').click()`);
  await evaluate(`document.querySelector('[role="menuitem"][aria-label="最大化"]').click()`);
  assert.equal(await evaluate('document.querySelectorAll(".dock").length'), 1);
  await evaluate(`document.querySelector('[data-window="session"] .dock-nav-menu').click()`);
  await evaluate(`document.querySelector('[role="menuitem"][aria-label="取消最大化"]').click()`);
  assert.equal(await evaluate('document.querySelectorAll(".dock").length'), 2);
  assert.equal(await evaluate('document.querySelector("#activity button[aria-label=会话树]").dataset.selected'), 'true');
  await evaluate(`${primaryGroup}.querySelector('.tree-label').click()`);
  assert.ok(await evaluate(`!${treeRow} && !${childRow} && Boolean(${looseRow})`));
  assert.equal(await evaluate(chatLabel), first.name);
  await evaluate(`${primaryGroup}.querySelector('.tree-label').dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }))`);
  assert.ok(await evaluate(`Boolean(${treeRow} && ${childRow})`));

  for (const [group, targetWorkspace] of [[secondaryGroup, otherWorkspace.id], [defaultGroup, defaultId]]) {
    await evaluate(`${group}.querySelector('.tree-label').click()`);
    assert.equal(await evaluate(`${group}.querySelector('.tree-label').getAttribute('aria-expanded')`), 'false');
    const before = (await runtime.dispatch('session.list')).length;
    await evaluate(`${group}.querySelector('button[aria-label=新建会话]').click()`);
    await until(() => evaluate(`document.querySelector('.session-workspace-select')?.value === ${JSON.stringify(targetWorkspace)}
      && ${chatLabel} === '会话首页'`), 'Web opens chat home in the chosen workspace');
    assert.equal((await runtime.dispatch('session.list')).length, before);
    assert.equal(await evaluate(`${group}.querySelector('.tree-label').getAttribute('aria-expanded')`), 'false');
    await evaluate(`${group}.querySelector('.tree-label').click()`);
  }
  assert.equal(runtime.snapshot().selectedWorkspaceId, workspace.id);
  await openChat();
  const mockClipboard = () => evaluate(`(() => {
    let text = '';
    Object.defineProperty(navigator, 'clipboard', { value: {
      writeText: async value => { text = value },
      readText: async () => text,
    } });
  })()`);
  await mockClipboard();
  await openFileTree();
  const fileScope = 'document.querySelector("[aria-label=文件工作区]")';
  const searchScope = 'document.querySelector("[aria-label=搜索工作区]")';
  const choose = (control, id) => evaluate(`(() => {
    const select = ${control};
    select.value = ${JSON.stringify(id)};
    select.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
  assert.equal(await evaluate(fileScope + '.value'), workspace.id);
  assert.equal(await evaluate(fileScope + '.selectedOptions[0].textContent'), workspace.name);
  assert.ok((await evaluate(`Array.from(${fileScope}.options, option => option.textContent)`)).includes('mokrew'));
  assert.ok(await evaluate(fileScope + '.closest(".navigator-head").querySelectorAll("select").length === 1'));
  const fileRow = name => `document.querySelector(${JSON.stringify('.file-row[aria-label="' + name + '"]')})`;
  await choose(fileScope, otherWorkspace.id);
  const notesRow = fileRow('notes');
  await until(() => evaluate(`Boolean(${notesRow})`), 'file tree follows its workspace selector');
  const folderMask = row => evaluate(`getComputedStyle(${row}.querySelector('.file-folder')).maskImage`);
  assert.match(await folderMask(notesRow), /\/folder\.svg/u);
  await evaluate(`${notesRow}.click()`);
  const guideRow = fileRow('guide.md');
  await until(() => evaluate(`Boolean(${guideRow})`), 'folder expands in the selected workspace');
  assert.match(await folderMask(notesRow), /\/folder-open\.svg/u);
  assert.deepEqual(await evaluate(`[${notesRow}, ${guideRow}].map(row => {
    const style = getComputedStyle(row);
    return [row.offsetHeight, style.fontSize, style.paddingInlineStart, style.borderRadius];
  })`), [[22, '11px', '8px', '0px'], [22, '11px', '22px', '0px']]);
  assert.ok(await evaluate('document.querySelector(".file-list").scrollWidth > document.querySelector(".file-list").clientWidth'));
  const expectedIcons = Object.entries(fileIcons);
  await until(() => evaluate(`${JSON.stringify(expectedIcons)}.every(([name, icon]) => {
    const row = document.querySelector('.file-row[aria-label="' + name + '"]');
    const image = row?.querySelector('img.file-icon');
    return image?.naturalWidth > 0 && image.getAttribute('src') === '/file-icons/' + icon + '.svg';
  })`), 'the old file icons load from the build for names, suffixes and dotfiles');
  const emptyRow = fileRow('Empty folder');
  await evaluate(`${emptyRow}.click()`);
  await until(() => evaluate(`!${emptyRow}.querySelector('.file-disclosure').hasAttribute('data-expandable')`), 'an empty folder has no disclosure arrow');
  await shot('file-tree-icons');
  const watchedName = 'live filesystem.txt';
  const watchedPath = join(notes, watchedName);
  const watchedRow = fileRow(watchedName);
  await evaluate(`${guideRow}.focus()`);
  writeFileSync(watchedPath, 'original disk text');
  await until(() => evaluate(`Boolean(${watchedRow})`), 'external creation refreshes the expanded file tree');
  assert.equal(await evaluate(`document.activeElement === ${guideRow}`), true);
  assert.equal(await evaluate(`${notesRow}.getAttribute('aria-expanded')`), 'true');
  await evaluate(`${watchedRow}.click()`);
  const openTextEditor = 'monaco.editor.getEditors().find(item => item.getDomNode()?.isConnected)';
  const editorText = () => evaluate(`${openTextEditor}?.getValue()`);
  await until(async () => (await editorText()) === 'original disk text', 'the observed text file opens');
  const movedSource = watchedPath + '.tmp';
  writeFileSync(movedSource, 'atomic replacement');
  renameSync(movedSource, watchedPath);
  await until(async () => (await editorText()) === 'atomic replacement', 'a clean editor reloads an atomic replacement');
  await evaluate(`${openTextEditor}.setValue('unsaved local draft')`);
  writeFileSync(watchedPath, 'external conflict');
  await until(() => evaluate('document.querySelector(".editor-source-status")?.textContent.includes("草稿已保留")'),
    'external text changes flag a conflict in the dirty editor');
  assert.equal(await editorText(), 'unsaved local draft');
  await evaluate(`${openTextEditor}.setValue('atomic replacement')`);
  await evaluate('document.querySelector("[data-view=editor] .tab[data-active=true] .tab-close").click()');
  rmSync(watchedPath);
  await until(() => evaluate(`!${watchedRow}`), 'external deletion refreshes the same directory');
  console.log('Web verified filesystem-driven file rows, atomic editor refresh and dirty draft preservation');
  await choose(fileScope, workspace.id);
  await evaluate('document.querySelector("#activity [data-rail-view=search]").click()');
  await choose(searchScope, otherWorkspace.id);
  assert.equal(await evaluate(searchScope + '.selectedOptions[0].textContent'), otherWorkspace.name);
  const searchInput = (fields) => evaluate(`(() => {
    for (const [field, value] of ${JSON.stringify(fields)}) {
      const input = document.querySelector('.search-form ' + field);
      input.value = value;
      input.dispatchEvent(new Event('input', { bubbles: true }));
    }
  })()`);
  const searchPaths = () => evaluate('[...document.querySelectorAll(".search-result-list .search-location")].map(path => path.textContent)');
  assert.equal(await evaluate('document.querySelector(".search-form [aria-label=替换为]").parentElement.hidden'), true);
  await searchInput([['input[type=search]', 'needle'], ['[aria-label^=包含路径]', 'notes/**/*.md']]);
  await until(() => evaluate('document.querySelectorAll(".search-result-list > li > button.search-hit").length === 2'),
    'matching lines appear as individual result rows');
  assert.deepEqual(await searchPaths(), ['notes/guide.md', 'notes/private/keep.md']);
  assert.equal(await evaluate('document.querySelector(".search-hit").title.endsWith("guide.md:2:7")'), true);
  await searchInput([['[aria-label^=排除路径]', 'notes/private/']]);
  await until(() => evaluate('document.querySelector(".navigator-feedback")?.textContent.includes("2 处匹配，1 个文件")'), 'case insensitive, filtered workspace search');
  assert.deepEqual(await searchPaths(), ['notes/guide.md']);
  const additionalMatch = join(notes, 'live-match.md');
  writeFileSync(additionalMatch, 'needle from an external editor');
  await until(async () => (await searchPaths()).includes('notes/live-match.md'), 'an active search sees external additions');
  rmSync(additionalMatch);
  await until(async () => !(await searchPaths()).includes('notes/live-match.md'), 'an active search sees external removals');
  await evaluate('document.querySelector(".search-hit").click()');
  await until(() => evaluate('document.querySelector(".editor-position")?.textContent === "行 2，列 7"'), 'search result reveals the exact line and column');
  await shot('search-jump');
  const setText = value => evaluate(`monaco.editor.getModels()[0].setValue(${JSON.stringify(value)})`);
  await setText(guide.replaceAll('\r\n', '\n') + 'Local edit');
  await evaluate('document.querySelector(".search-action[aria-expanded]").click()');
  const replacementField = '[aria-label=替换为]';
  const searchControls = await evaluate(`['input[type=search]', '${replacementField}', '[aria-label^=包含路径]', '[aria-label^=排除路径]']
    .map(selector => {
      const input = document.querySelector('.search-form ' + selector);
      const { left, right, height } = input.getBoundingClientRect();
      return { left, right, height, radius: getComputedStyle(input).borderRadius };
    })`);
  assert.equal(searchControls[0].left, searchControls[1].left);
  assert.equal(searchControls[0].right, searchControls[3].right);
  assert.ok(searchControls.every(control => control.height === 30 && control.radius === '0px'));
  await searchInput([[replacementField, 'thread']]);
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('.search-replacement-preview')].map(pair => {
    const before = pair.querySelector('mark');
    return [before.textContent, getComputedStyle(before).textDecorationLine, pair.querySelector('ins').textContent];
  })`), [['Needle', 'line-through', 'thread'], ['NEEDLE', 'line-through', 'thread']]);
  await shot('search-replace');
  await searchInput([[replacementField, '']]);
  assert.equal(await evaluate('document.querySelectorAll(".search-excerpt mark:not(.replace-before)").length'), 2);
  const replace = () => evaluate('document.querySelector(".search-form [aria-label=全部替换]").click()');
  await replace();
  await until(() => evaluate('document.querySelector("#notice").textContent.includes("未保存的改动")'), 'replace refuses to overwrite an open draft');
  assert.equal(readFileSync(guidePath, 'utf8'), guide);
  await setText(guide.replaceAll('\r\n', '\n'));
  await replace();
  await until(() => evaluate('document.querySelector(".navigator-feedback")?.textContent.includes("已替换 2 处")'), 'empty replacement applied');
  assert.equal(await evaluate('document.querySelector("[role=menuitem][aria-label=允许这次]")'), null);
  assert.equal(readFileSync(guidePath, 'utf8'), '# Surface guide\r\nStart  and .\r\n');
  assert.equal(readFileSync(join(notes, 'private', 'keep.md'), 'utf8'), 'Keep needle.\n');
  assert.equal(readFileSync(join(notes, 'ignore.txt'), 'utf8'), 'Keep needle.\n');
  assert.equal(runtime.snapshot().selectedWorkspaceId, workspace.id);
  await until(() => evaluate('monaco.editor.getModels()[0].getValue().includes("Start  and .")'), 'open clean editor refreshed after replacement');
  const editorAction = label => evaluate(`document.querySelector(${JSON.stringify('.editor-toolbar [aria-label="' + label + '"]')}).click()`);
  const maximizeEditor = async active => {
    await evaluate('document.querySelector("[data-window=editor] .dock-nav-menu").click()');
    await evaluate('document.querySelector(' + JSON.stringify('[role=menuitem][aria-label="' + (active ? '最大化' : '取消最大化') + '"]') + ').click()');
    await until(() => evaluate(`document.querySelectorAll('.dock').length === ${active ? 1 : 3}
      && ${active ? '' : '!'}(document.querySelector('[data-window=editor]').getBoundingClientRect().width > 1100)`),
    active ? 'the editor uses the full window' : 'the workspace restores the three Docks');
  };
  const rendersInlineExtensions = paper => evaluate(`(() => {
    const root = ${paper};
    const mark = root.querySelector('p mark');
    const details = root.querySelector('details');
    const scripts = root.querySelector('p:has(sub)');
    return root.querySelector('p kbd')?.textContent === 'Enter'
      && [...root.querySelectorAll('p code')].some(code => code.textContent === '<kbd>Enter</kbd>')
      && mark && getComputedStyle(mark).fontWeight === '600' && !mark.hasAttribute('onclick')
      && details?.open && details.querySelector('summary')?.textContent === 'HTML details'
      && details.querySelector('p')?.textContent === 'Block HTML content.'
      && scripts?.querySelector('sub')?.textContent === '2' && scripts.querySelector('sup')?.textContent === '2'
      && scripts.querySelector('sub').nextSibling?.textContent.startsWith('O')
      && scripts.querySelector('del')?.textContent === 'removed'
      && scripts.querySelector('code')?.textContent === 'H~2~O x^2^' && scripts.textContent.includes('Escaped x^2^');
  })()`);
  const checkMarkdownContrast = async article => {
    const pairs = await evaluate(`(() => {
      const root = ${article};
      const selectors = ['.markdown-heading-content', 'blockquote p', 'th', 'td', 'p code', 'mark', 'summary', '.markdown-renderer > p',
        '.task-list-item', '.markdown-code-label', '.markdown-code-copy', '.language-ts .token.keyword', '.language-ts .token.string'];
      if (root.matches('.markdown-preview-content')) selectors.push('.markdown-math-invalid > code');
      return selectors.map(selector => {
        const node = root.querySelector(selector);
        let surface = node;
        while (getComputedStyle(surface).backgroundColor === 'rgba(0, 0, 0, 0)') surface = surface.parentElement;
        return [selector, getComputedStyle(node).webkitTextFillColor, getComputedStyle(surface).backgroundColor];
      });
    })()`);
    const luminance = rgb => {
      const [r, g, b] = rgb.match(/\d+/gu).map(value => Number(value) / 255)
        .map(channel => channel <= .04045 ? channel / 12.92 : ((channel + .055) / 1.055) ** 2.4);
      return .2126 * r + .7152 * g + .0722 * b;
    };
    for (const [selector, ink, background] of pairs) {
      const a = luminance(ink);
      const b = luminance(background);
      assert.ok((Math.max(a, b) + .05) / (Math.min(a, b) + .05) >= 4.5, selector + ' contrast: ' + ink + ' on ' + background);
    }
  };
  const themedFlowchart = article => evaluate(`(async () => {
    const image = ${article}?.querySelector('.markdown-diagram');
    if (!image?.naturalWidth) return false;
    const svg = new DOMParser().parseFromString(await window.testDiagrams.get(image.src).text(), 'image/svg+xml');
    const [start, end] = svg.querySelectorAll('.nodeLabel');
    const palette = getComputedStyle(image);
    const output = document.createElement('span');
    output.style.color = palette.getPropertyValue('--markdown-emphasis');
    return svg.querySelector('style').textContent.includes('color:' + palette.getPropertyValue('--text').trim())
      && start.style.color === '' && end.style.color === output.style.color;
  })()`);
  const isWrapped = () => evaluate('document.querySelector(".editor-toolbar [aria-label=自动换行]").getAttribute("aria-pressed")');
  assert.equal(await isWrapped(), 'true');
  await editorAction('自动换行');
  assert.equal(await isWrapped(), 'false');
  await editorAction('预览 Markdown');
  assert.equal(await evaluate('document.querySelector(".editor-preview h1 .markdown-heading-content").textContent'), 'Surface guide');
  await shot('editor-markdown');
  await evaluate('document.querySelector("#activity [data-rail-view=editor]").click()');
  assert.equal(await dockId('editor'), undefined);
  await evaluate('document.querySelector("#activity [data-rail-view=editor]").click()');
  await until(() => evaluate('document.querySelector(".editor-preview h1 .markdown-heading-content")?.textContent === "Surface guide"'), 'editor restores Markdown preview');
  await editorAction('显示源文件');
  assert.equal(await isWrapped(), 'false');
  await setText('# Dirty change');
  await evaluate('document.querySelector("[data-view=editor] .tab-close").click()');
  await until(() => evaluate('Boolean(document.querySelector(".editor-close-dialog[open]"))'), 'editor dirty close prompt');
  await shot('editor-dirty-close');
  await evaluate('document.querySelector(".editor-close-dialog [aria-label=取消]").click()');
  assert.equal(await evaluate('monaco.editor.getModels()[0].getValue()'), '# Dirty change');
  await evaluate('document.querySelector("[data-view=editor] .tab-close").click()');
  await until(() => evaluate('Boolean(document.querySelector(".editor-close-dialog[open]"))'), 'dirty close reopened');
  await evaluate('document.querySelector(".editor-close-dialog [aria-label=放弃]").click()');
  await until(() => dockId('editor-empty'), 'closing the last file leaves the empty Editor');
  await openFileTree();
  await until(() => evaluate(`Boolean(${fileRow('reading-preview.md')})`), 'Markdown fixture in the file tree');
  await evaluate(fileRow('reading-preview.md') + '.click()');
  await until(() => evaluate(`(() => {
    const lines = document.querySelector('.editorHost .view-lines');
    const font = [...document.fonts].find(face => face.family.includes('Fira Code'));
    return lines && font?.status === 'loaded' && getComputedStyle(lines).fontSize === '14px'
      && getComputedStyle(lines).fontFamily.includes('Fira Code') && monaco.editor.getModels()[0].getOptions().tabSize === 2;
  })()`), 'source uses the packaged Fira Code and two-space indentation');
  await shot('editor-source');
  await editorAction('预览 Markdown');
  const article = 'document.querySelector(".markdown-preview-content")';
  await evaluate('document.fonts.ready.then(() => true)');
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${article};
    const heading = paper.querySelector('h1');
    const section = paper.querySelector('h2');
    return [getComputedStyle(paper).fontFamily.split(',')[0], getComputedStyle(paper).paddingInlineStart,
      Math.round(parseFloat(getComputedStyle(heading).fontSize)), getComputedStyle(paper.firstElementChild).display,
      parseFloat(getComputedStyle(section).marginBlockStart) > parseFloat(getComputedStyle(section.nextElementSibling).marginBlockStart),
      [...document.fonts].filter(face => face.family.includes('Sarasa UI SC') && face.status === 'loaded').length];
  })()`), ['"Sarasa UI SC"', '36px', 23, 'flow-root', true, 2]);
  await checkMarkdownContrast(article);
  assert.equal(await evaluate(`getComputedStyle(${article}.querySelector('.markdown-subtitle em')).fontStyle`), 'normal');
  assert.deepEqual(await evaluate(`[...${article}.querySelectorAll('.markdown-outline a')].map(link => link.getAttribute('href'))`),
    ['#editor-preview', '#usage', '#html-destination', '#usage-2', '#' + encodeURIComponent('最后一节')]);
  assert.ok(await rendersInlineExtensions(article), 'the editor renders HTML, superscripts, and subscripts');
  assert.deepEqual(await evaluate(`(() => {
    const table = ${article}.querySelector('.markdown-table table');
    const cell = getComputedStyle(table.querySelector('tbody td:last-child'));
    const header = getComputedStyle(table.querySelector('th'));
    const frame = getComputedStyle(table.parentElement);
    return [table.textContent.includes('Document'), frame.borderInlineStartWidth, frame.borderRadius,
      cell.borderInlineStartWidth, cell.borderBlockEndWidth, header.borderBlockEndWidth,
      cell.textAlign, cell.whiteSpace, header.backgroundColor !== 'rgba(0, 0, 0, 0)'];
  })()`), [true, '1px', '7px', '0px', '0px', '1px', 'right', 'nowrap', true]);
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const pre = paper.querySelector('.markdown-code-block:has(.language-text) pre');
    return pre.scrollWidth > pre.clientWidth && paper.parentElement.scrollWidth <= paper.parentElement.clientWidth;
  })()`), 'long Markdown source scrolls within its code block');
  assert.equal(await evaluate(`${article}.querySelectorAll('input[type=checkbox]:disabled').length`), 2);
  assert.equal(await evaluate(`${article}.querySelectorAll('.katex').length`), 15);
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const math = [...paper.querySelectorAll('.markdown-math-block')];
    return math.length === 10 && paper.querySelectorAll('blockquote .katex-display').length === 2
      && paper.textContent.includes('Costs $5 and $10.')
      && [...paper.querySelectorAll('.markdown-code-block pre')].some(block => block.textContent.includes('user_config = dev_value'))
      && paper.querySelector('.markdown-math-invalid').textContent.includes('unknownFixtureMath');
  })()`));
  const repairedExpressions = [nestedExponent, '\\left|\\frac{dx}{dy} \\right|', '\\left\\|\\vec{v} \\right\\|'];
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${article};
    const sources = [...paper.querySelectorAll('.markdown-math-inline annotation')].map(node => node.textContent);
    return sources.filter(source => ${JSON.stringify(repairedExpressions)}.includes(source));
  })()`), repairedExpressions, 'nested exponents and incomplete delimiters render inline');
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const surfaces = [...paper.querySelectorAll('.markdown-math-surface')];
    const formula = source => surfaces.find(surface => surface.querySelector('annotation')?.textContent === source);
    const matrices = ${JSON.stringify([matrix, bracketedArray])}.map(source => formula(source));
    return matrices.every(surface => surface?.querySelectorAll('mtable mtr').length === 2)
      && [...paper.querySelectorAll('p sup')].some(sup => sup.textContent === '{ab}')
      && [...paper.querySelectorAll('p')].some(p => p.textContent.includes('This is an unfinished example.'));
  })()`), 'complete matrix environments render while braced scripts and ordinary prose retain their syntax');
  assert.ok(await evaluate(`(() => {
    const surfaces = [...${article}.querySelectorAll('.markdown-math-surface')];
    const formula = source => surfaces.find(surface => surface.querySelector('annotation')?.textContent === source);
    const short = formula(${JSON.stringify(shortFormula)});
    const wide = formula(${JSON.stringify(wideFormula)});
    if (!short || !wide || short.scrollWidth !== short.clientWidth || short.scrollHeight !== short.clientHeight
      || wide.scrollWidth <= wide.clientWidth) return false;
    wide.scrollLeft = wide.scrollWidth;
    return wide.scrollLeft > 0;
  })()`), 'formulas that fit have no scrollbar and wide formulas can scroll horizontally');
  await evaluate(`${article}.querySelector('[data-footnote-ref]').click()`);
  assert.ok(await evaluate(`document.activeElement.textContent.includes('Shared preview note')`));
  assert.equal(await evaluate(`${article}.querySelector('[data-footnotes] h2').textContent`), '脚注');
  assert.equal(await evaluate(`${article}.querySelector('p code').textContent`), '$price$');
  assert.deepEqual(await evaluate(`(() => {
    const block = ${article}.querySelector('.markdown-code-block:has(.language-ts)');
    const keyword = block.querySelector('.token.keyword');
    const literal = block.querySelector('.token.string');
    const meta = block.querySelector('.markdown-code-meta').getBoundingClientRect();
    const pre = block.querySelector('pre').getBoundingClientRect();
    const copy = block.querySelector('.markdown-code-copy');
    return [block.querySelector('.markdown-code-label').textContent, keyword.textContent, getComputedStyle(keyword).color, getComputedStyle(literal).color,
      copy.textContent, copy.getAttribute('aria-label'), getComputedStyle(copy.querySelector('.icon')).maskImage.includes('/copy.svg'),
      meta.top >= block.getBoundingClientRect().top && meta.bottom <= pre.top];
  })()`), ['TypeScript', 'const', 'rgb(242, 165, 62)', 'rgb(141, 179, 127)', '', '复制', true, true]);
  const codeCopy = `${article}.querySelector('.markdown-code-block:has(.language-ts) .markdown-code-copy')`;
  await evaluate(codeCopy + '.click()');
  assert.equal(await evaluate('navigator.clipboard.readText()'), previewCode);
  assert.equal(await evaluate(codeCopy + '.textContent'), '');
  assert.equal(await evaluate(`${codeCopy}.getAttribute('aria-label')`), '已复制');
  assert.equal(await evaluate(`getComputedStyle(${codeCopy}.querySelector('.icon')).maskImage.includes('/check.svg')`), true);
  await until(() => evaluate(`${codeCopy}.getAttribute('aria-label') === '复制'`), 'code copy icon returns after feedback');
  assert.equal(await evaluate(codeCopy + '.textContent'), '');
  assert.equal(await evaluate(`getComputedStyle(${codeCopy}.querySelector('.icon')).maskImage.includes('/copy.svg')`), true);
  await evaluate(`${article}.querySelector('.markdown-math-block').dispatchEvent(new MouseEvent('dblclick'))`);
  assert.equal(await evaluate('navigator.clipboard.readText()'), 'E = mc^2');
  await until(() => evaluate(`(() => {
    const diagram = ${article}?.querySelector('.markdown-diagram');
    const fallback = ${article}?.querySelector('.markdown-diagram-status');
    return diagram?.naturalWidth > 0 && fallback?.closest('.markdown-mermaid').querySelector('pre:not([hidden])')?.textContent.includes('not a Mermaid diagram');
  })()`), 'bundled Mermaid renders a diagram and preserves unrenderable source');
  assert.ok(await themedFlowchart(article), 'the editor diagram uses the theme text and highlights its output');
  await shot('editor-reading-preview');
  await maximizeEditor(true);
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const rect = paper.getBoundingClientRect();
    const viewport = paper.parentElement;
    return rect.width === 1072 && paper.firstElementChild.getBoundingClientRect().width === 1000
      && Math.abs(rect.left - viewport.getBoundingClientRect().left - (viewport.clientWidth - rect.width) / 2) < 1;
  })()`), 'wide Markdown preview centers a 1000-pixel content area inside the page padding');
  await maximizeEditor(false);
  await evaluate(`${article}.querySelector('p a[href="#html-destination"]').click()`);
  assert.ok(await evaluate('document.activeElement.id.endsWith("-html-destination")'));
  await evaluate(`${article}.querySelector('.markdown-outline li:last-child a').click()`);
  assert.ok(await evaluate('document.activeElement.id.endsWith("-最后一节")'));
  assert.ok(await evaluate(`${article}.parentElement.scrollTop > 0`));
  await evaluate(fileRow('editor-logo.svg') + '.click()');
  await until(() => evaluate('monaco.editor.getModels()[0]?.getValue().startsWith("<svg")'), 'SVG source loaded in the editor');
  await setText(svg.replace('width="120" height=', 'width="144" height='));
  await editorAction('预览 SVG');
  await until(() => evaluate('document.querySelector(".editor-svg-preview img")?.naturalWidth === 144'), 'SVG preview reads the current unsaved draft');
  await editorAction('显示源文件');
  assert.ok(await evaluate('monaco.editor.getModels()[0].getValue().includes(\'width="144"\')'));
  const closeActiveFile = () => evaluate('document.querySelector("[data-view=editor] .tab[data-active=true] .tab-close").click()');
  await closeActiveFile();
  await until(() => evaluate('Boolean(document.querySelector(".editor-close-dialog[open]"))'), 'SVG draft prompts before closing');
  await evaluate('document.querySelector(".editor-close-dialog [aria-label=放弃]").click()');
  await until(() => evaluate(`${article}?.parentElement.scrollTop > 0`), 'the Markdown tab restores preview and scroll position');
  await closeActiveFile();
  await until(() => dockId('editor-empty'), 'the editor returns to its empty state');
  await rail('editor');
  assert.equal(await dockId('editor-empty'), undefined);
  await openFileTree();
  assert.equal(await evaluate(fileScope + '.value'), workspace.id);
  await evaluate('document.querySelector("#activity [data-rail-view=search]").click()');
  assert.equal(await evaluate(searchScope + '.value'), otherWorkspace.id);
  await evaluate('document.querySelector("#activity [data-rail-view=search]").click()');
  await openFileTree();
  await moveWindow('search', 8);
  assert.equal(await dockId('search'), '8');
  assert.equal(await dockId('files'), leftDock);
  await moveWindow('search', leftDock);
  assert.equal(await dockId('search'), leftDock);
  assert.equal(await dockId('files'), undefined);
  await rail('files');
  assert.equal(await dockId('files'), leftDock);
  assert.equal(await dockId('search'), undefined);
  console.log('Graphical workspace search, direct replacement, editor jump, Markdown preview and dirty close verified');
  let rightDock;
  for (const [name, selector, editLabel] of specimens) {
    const spreadsheet = name.endsWith('.xlsx');
    const portable = name.endsWith('.pdf');
    await openFileTree();
    assert.equal(await dockId('files'), leftDock);
    const match = fileRow(name);
    await until(() => evaluate('Boolean(' + match + ')'), 'file tree for ' + name);
    await evaluate(match + '.click()');
    await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(selector) + '))'), 'native document view ' + name);
    if (name.endsWith('.pdf')) await until(() => evaluate('Boolean(document.querySelector(".pdf-text"))'), 'PDF drawing completed');
    if (name.endsWith('.pptx')) {
      await until(() => evaluate(`(() => {
        const slide = document.querySelector('.document-pages .slide-surface[data-document-page="1"]');
        const paragraphs = [...(slide?.querySelectorAll('.slide-text-paragraph') ?? [])];
        const title = paragraphs.find(node => node.textContent.trim() === 'Example file')?.getBoundingClientRect();
        const byline = paragraphs.find(node => node.textContent.trim().startsWith('Created by:'))?.getBoundingClientRect();
        return title?.height > 0 && byline?.height > 0
          && Math.abs(slide.clientWidth / slide.clientHeight - 16 / 9) < 0.02 && byline.bottom <= title.top;
      })()`), 'PowerPoint uses the source aspect ratio and positions vertically anchored text without overlap');
    }
    assert.equal(await evaluate('document.querySelectorAll(".dock").length'), 3);
    rightDock ??= await dockId('document');
    assert.equal(await dockId('document'), rightDock);
    assert.equal(await dockId('session'), centerDock);
    await resize(1920, 1080);
    await maximizeEditor(true);
    await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(selector) + '))'), 'wide read view ' + name);
    if (name.endsWith('.pdf')) await until(() => evaluate('Boolean(document.querySelector(".pdf-text span"))'), 'PDF drawing in the wide read view');
    await shot('document-wide-read-' + name.split('.').at(-1));
    const subject = await evaluate(`(() => {
      const view = document.querySelector(".document-body");
      const node = document.createTreeWalker(view, NodeFilter.SHOW_TEXT);
      while (node.nextNode()) {
        const parent = node.currentNode.parentElement;
        if (parent.closest("button,select,[hidden]") || ${spreadsheet} && !parent.closest('td[data-cell]')) continue;
        const candidate = node.currentNode.data.trim().match(/[^\\s]{3,40}/u)?.[0];
        if (candidate) return candidate;
      }
      return "";
    })()`);
    assert.ok(subject, 'searchable text from ' + name);
    const search = 'document.querySelector(".document-reading-controls input[aria-label=搜索]")';
    await evaluate(`(() => {
      const control = ${search};
      control.value = ${JSON.stringify(subject)};
      control.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    })()`);
    try {
      await until(() => evaluate(spreadsheet
        ? `document.querySelector('.worksheet-active-cell')?.textContent.includes(${JSON.stringify(subject)})`
        : `getSelection().toString() === ${JSON.stringify(subject)}`), 'search locates a match in ' + name);
    } catch (error) {
      const state = await evaluate(`(() => {
        const pane = document.querySelector('.document-pane');
        return { selected: getSelection().toString(), page: pane.querySelector('.page-controls input[type="number"]')?.value,
          drawnPages: [...pane.querySelectorAll('.pdf-stage:has(.pdf-text)')].map(stage => stage.dataset.page) };
      })()`);
      throw new Error(error.message + ' ' + JSON.stringify({ subject, ...state }), { cause: error });
    }
    await evaluate('document.querySelector(".dock .actions button[aria-label=复制]").click()');
    await until(async () => await evaluate('navigator.clipboard.readText()') === subject, 'read-only copy from ' + name);
    const docView = (selector) => 'document.querySelector(' + JSON.stringify('.document-pane ' + selector) + ')';
    assert.ok(await evaluate(`Boolean(${docView('.document-reading-controls:not([hidden]) input[type="search"]')})
      && Boolean(${docView('.editor-toolbar .editor-status .document-format')})
      && Boolean(${docView('.editor-toolbar .editor-tools .document-mode')})
      && !${docView('.editor-toolbar')}.querySelector('input,select')`), `reading toolbar and file footer are distinct in ${name}`);
    const activeId = await evaluate('document.querySelector("[data-view=document] .tab[data-active=true]").dataset.documentId');
    const readOnly = await runtime.dispatch('document.status', { id: activeId });
    await assert.rejects(runtime.dispatch('document.command', { id: activeId, direction: 'undo' }), /只读模式/u);
    const paper = spreadsheet ? '.sheet-paper' : portable ? '.pdf-stage' : '[data-document-page]';
    const paintedLast = spreadsheet ? '.sheet-paper-grid' : portable ? 'canvas.pdf-page' : name.endsWith('.docx') ? 'p,table' : '.slide-shape';
    if (spreadsheet) {
      assert.equal(await evaluate(docView('.worksheet-formula-input[aria-label="公式栏"]') + '.readOnly'), true);
      const zoom = docView('.document-reading-controls input[data-zoom]');
      assert.equal(await evaluate(zoom + '.value'), '100%');
      await evaluate(docView('.document-reading-controls button[aria-label="放大"]') + '.click()');
      assert.equal(await evaluate(zoom + '.value'), '110%');
      await evaluate(docView('.document-reading-controls button[aria-label="原始大小"]') + '.click()');
      await evaluate(`(() => {
        const address = ${docView('.worksheet-formula input[aria-label="单元格地址"]')};
        address.value = 'E1048576';
        address.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter' }));
      })()`);
      try {
        await until(() => evaluate('Boolean(' + docView('td[data-cell="E1048576"][aria-selected=true]') + ')'),
          'worksheet can reach its last address');
      } catch (error) {
        const grid = await evaluate(`(() => {
          const scroll = ${docView('.worksheet-scroll')};
          const window = scroll.querySelector('.worksheet-window');
          return { address: ${docView('.worksheet-formula input')}.value, x: scroll.scrollLeft, y: scroll.scrollTop,
            width: scroll.scrollWidth, height: scroll.scrollHeight, clientWidth: scroll.clientWidth, clientHeight: scroll.clientHeight,
            corner: window?.querySelector('td')?.title, end: [...(window?.querySelectorAll('td') ?? [])].at(-1)?.title };
        })()`);
        throw new Error(error.message + ' ' + JSON.stringify(grid), { cause: error });
      }
      await evaluate(docView('button[aria-label="打印预览"]') + '.click()');
    }
    const pageInput = docView('.page-controls input[type="number"]');
    await until(() => evaluate('Number(' + pageInput + '?.max) > 1'), 'multiple preview pages in ' + name);
    const total = await evaluate('Number(' + pageInput + '.max)');
    const pageOf = (page) => docView(portable ? `${paper}[data-page="${page}"]:not([hidden])`
      : `${paper}[data-document-page="${page}"]:not([hidden])`);
    const setPage = page => evaluate(`(() => {
      const input = ${pageInput};
      input.value = ${JSON.stringify(String(page))};
      input.dispatchEvent(new Event('change'));
    })()`);
    const within = docView(spreadsheet ? '.worksheet-print' : '.document-body');
    await evaluate(`${within}.scrollTop = ${within}.scrollHeight`);
    try {
      await until(() => evaluate(`(() => {
        const viewport = ${within};
        const lastPage = ${pageOf(total)};
        if (!lastPage?.querySelector(${JSON.stringify(paintedLast)})) return false;
        if (viewport.scrollHeight > viewport.clientHeight) return Number(${pageInput}.value) === ${total};
        return lastPage.getBoundingClientRect().bottom <= viewport.getBoundingClientRect().bottom + 1;
      })()`), 'continuous preview reaches the last page in ' + name);
    } catch (error) {
      const position = await evaluate(`(() => {
        const viewport = ${within};
        const lastPage = ${pageOf(total)};
        return { current: Number(${pageInput}.value), total: Number(${pageInput}.max), expected: ${total},
          scrollTop: viewport.scrollTop, scrollHeight: viewport.scrollHeight, clientHeight: viewport.clientHeight,
          lastPageContent: lastPage && Array.from(lastPage.children, node => node.tagName + '.' + node.className) };
      })()`);
      throw new Error(error.message + ' ' + JSON.stringify(position), { cause: error });
    }
    await setPage(total);
    await evaluate(docView('button[aria-label="单页查看"]') + '.click()');
    await until(() => evaluate(`Boolean(${pageOf(total)}) && document.querySelectorAll(${JSON.stringify('.document-pane ' + paper + ':not([hidden])')}).length === 1`),
      'single-page preview keeps the last page in ' + name);
    await evaluate(docView('button[aria-label="上一页"]') + '.click()');
    await until(() => evaluate('Boolean(' + pageOf(total - 1) + ')'), 'previous page in ' + name);
    await evaluate(docView('button[aria-label="下一页"]') + '.click()');
    await until(() => evaluate('Boolean(' + pageOf(total) + ')'), 'next page in ' + name);
    await setPage(1);
    await until(() => evaluate('Boolean(' + pageOf(1) + ')'), 'jump by page number in ' + name);
    await setPage(total);
    await until(() => evaluate('Boolean(' + pageOf(total) + ')'), 'jump directly to the last page in ' + name);
    await setPage(1);
    await evaluate(docView('button[aria-label="连续查看"]') + '.click()');
    if (spreadsheet) {
      await evaluate(docView('button[aria-label="工作表网格"]') + '.click()');
      await until(() => evaluate('Boolean(' + docView('td[data-cell="E1048576"][aria-selected=true]') + ')'),
        'worksheet restores the grid selection after returning from print preview');
      await evaluate(`(() => {
        const address = ${docView('.worksheet-formula input[aria-label="单元格地址"]')};
        address.value = 'A1';
        address.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter' }));
      })()`);
      await until(() => evaluate('Boolean(' + docView('td[data-cell="A1"][aria-selected=true]') + ')'), 'return to worksheet A1');
    }
    const mode = 'document.querySelector(".dock .actions button[aria-label=编辑]")';
    await until(() => evaluate('Boolean(' + mode + ')'), 'read-only mode ' + name);
    assert.equal(await evaluate(mode + '.getAttribute("aria-pressed")'), 'false');
    const modeBounds = await evaluate(mode + '.getBoundingClientRect().toJSON()');
    const editTool = docView('.document-ribbon:not([hidden]) button[aria-label="' + editLabel + '"]');
    const openRibbon = label => evaluate(docView('.document-ribbon button[role="tab"][aria-label="' + label + '"]') + '.click()');
    assert.equal(await evaluate('Boolean(' + editTool + ')'), false);
    await evaluate('window.modeControl = ' + mode + '; window.modeControl.click()');
    await until(() => evaluate(`Boolean(${docView('.office-ribbon-head')}) && !${docView('.document-ribbon')}.hidden && ${docView('.document-reading-controls')}.hidden`), 'editor uses its own ribbon ' + name);
    await openRibbon('开始');
    await until(() => evaluate('Boolean(document.querySelector("button.icon-button[aria-label=只读]") && ' + editTool + ')'),
      'format-specific edit controls ' + name);
    assert.equal(await evaluate('window.modeControl === document.querySelector(".document-mode")'), true);
    assert.equal(await evaluate('window.modeControl.getAttribute("aria-pressed")'), 'true');
    const editingModeBounds = await evaluate('window.modeControl.getBoundingClientRect().toJSON()');
    for (const edge of ['left', 'right', 'bottom']) {
      assert.equal(editingModeBounds[edge], modeBounds[edge], 'mode toggle stays anchored in the file footer in ' + name);
    }
    const expectedTabs = spreadsheet ? ['开始', '插入', '页面布局', '公式', '数据', '审阅', '视图']
      : portable ? ['开始', '编辑', '页面', '批注', '工具', '填写并签名', '保护', '转换']
        : name.endsWith('.pptx') ? ['开始', '插入', '设计', '切换', '绘图', '动画', '放映', '审阅', '视图', '工具']
          : ['开始', '插入', '绘图', '设计', '布局', '引用', '邮件合并', '审阅', '视图', '开发工具'];
    assert.deepEqual(await evaluate(`Array.from(${docView('.document-ribbon-tabs')}.querySelectorAll('[role=tab]:not(.office-context-tab)'),
      tab => tab.textContent)`), expectedTabs, 'standard ribbon tab order in ' + name);
    const completeGroups = `(() => {
      const groups = ${docView('.office-ribbon-groups')};
      const slots = Array.from(groups.querySelectorAll('.office-group-slot'));
      const rail = groups.getBoundingClientRect();
      const visible = slots.filter(slot => !slot.inert);
      return { shown: visible.length, total: slots.length, compact: visible.filter(slot => slot.dataset.officeGroup === 'compact').length, fits: visible.every(slot => {
        const span = slot.getBoundingClientRect();
        return span.left >= rail.left - 1 && span.right <= rail.right + 1;
      }) };
    })()`;
    const wideControls = await evaluate(`(() => {
      const tabs = ${docView('.document-ribbon-tabs')};
      const file = ${docView('.office-file-menu')}.getBoundingClientRect();
      const quick = ${docView('.office-quick-actions')}.getBoundingClientRect();
      const rect = tabs.getBoundingClientRect();
      return tabs.scrollWidth <= tabs.clientWidth + 1
        && file.right <= rect.left && rect.right <= quick.left;
    })()`);
    assert.equal(wideControls, true, 'wide editor separates the file menu, all ribbon tabs and quick actions in ' + name);
    const wideGroups = await evaluate(completeGroups);
    assert.ok(wideGroups.fits && wideGroups.shown === wideGroups.total && wideGroups.compact < wideGroups.shown,
      'wide Home ribbon keeps every group accessible and unclipped in ' + name + ' ' + JSON.stringify(wideGroups));
    if (!portable) {
      assert.ok(await evaluate(`(() => {
        const family = ${docView('.office-font-family')}.getBoundingClientRect();
        const size = ${docView('.office-font-size')}.getBoundingClientRect();
        const bold = ${docView('button[aria-label="加粗"]')}.getBoundingClientRect();
        const italic = ${docView('button[aria-label="斜体"]')}.getBoundingClientRect();
        return Math.abs(family.top - size.top) < 1 && size.left - family.right <= 4
          && Math.abs(bold.left - family.left) < 2 && bold.top >= family.bottom
          && italic.left - bold.right <= 4 && Math.abs(italic.top - bold.top) < 1;
      })()`), 'font selectors share a row above adjacent glyph buttons in ' + name);
    }
    await shot('document-wide-edit-' + name.split('.').at(-1));
    await assert.rejects(runtime.dispatch('document.command', { id: activeId, direction: 'undo', revision: readOnly.revision }),
      /读取当前文档版本/u);
    const undo = async () => {
      const button = docView('button[aria-label="撤销"]:not(:disabled)');
      await until(() => evaluate(`Boolean(${button})`), 'undo available in ' + name);
      await evaluate(button + '.click()');
      await until(async () => !(await runtime.dispatch('document.status', { id: activeId })).dirty, 'undo returns to clean AST in ' + name);
      await until(() => evaluate(`Boolean(${docView('button[aria-label="撤销"]:disabled')})`), 'undo redraws the document controls in ' + name);
    };
    const testChange = 'Workbench native text';
    const editedProjection = async (id) => {
      if (spreadsheet) {
        const overview = (await runtime.dispatch('document.preview', { id, view: 'workbench' })).content;
        const { rows } = (await runtime.dispatch('document.preview', {
          id, view: 'grid', sheet: overview.workbook.sheets[0].id, rowStart: 1, columnStart: 1, rowCount: 1, columnCount: 1,
        })).content;
        return rows[0]?.cells[0]?.formulaBarValue === '=1+2';
      }
      const { content } = await runtime.dispatch('document.preview', { id, page: 1 });
      if (portable) return content.pageSizes.length === total + 1;
      const astText = content.word ? content.word.blocks.map(block => block.text).join(' ')
        : content.presentation.slides.flatMap(slide => slide.elements.map(shape => shape.text)).join(' ');
      return astText.includes(testChange);
    };
    if (spreadsheet) {
      await evaluate(`(() => {
        const formula = ${docView('.worksheet-formula-input[aria-label="公式栏"]')};
        formula.focus(); formula.value = '=1+2';
        formula.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
      })()`);
    } else if (!portable) {
      const editable = docView('[data-inline-editable]');
      await until(() => evaluate('Boolean(' + editable + ')'), 'in-place native editor in ' + name);
      await evaluate(`${editable}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
      const inline = docView('.document-inline-input');
      await until(() => evaluate('Boolean(' + inline + ')'), 'enter in-place text field in ' + name);
      await evaluate(`(() => {
        const field = ${inline};
        field.value += ${JSON.stringify(' ' + testChange)};
        field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
      })()`);
    } else {
      await openRibbon('页面');
      await evaluate(docView('button[aria-label="插入空白页"]') + '.click()');
      const confirm='document.querySelector(\'.pdf-page-import-preview[open] button[aria-label="确认页面变更"]:enabled\')';
      await until(()=>evaluate('Boolean('+confirm+')'),'preview the new native PDF page');
      await evaluate(confirm+'.click()');
    }
    await until(() => editedProjection(activeId), 'editor changes the native projection in ' + name);
    const resource = await runtime.dispatch('document.download', { id: activeId });
    const exported = join(home, 'native-edit-' + name);
    writeFileSync(exported, runtime.resources.bytes(resource.id));
    const reopened = await runtime.dispatch('document.open', { path: exported, workspace: workspace.id });
    assert.equal(await editedProjection(reopened.id), true, 'native edit survives serialization and reopening in ' + name);
    if (portable) await openRibbon('开始');
    await undo();
    if (name.endsWith('.docx')) {
      await evaluate(`(() => {
        const paragraph = ${docView('[data-inline-editable]')};
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        let run = walker.nextNode();
        while (run && !run.data.trim()) run = walker.nextNode();
        paragraph.focus();
        window.getSelection().setBaseAndExtent(run, 0, run, Math.min(run.length, 5));
        paragraph.dispatchEvent(new KeyboardEvent('keyup', { key: 'ArrowRight', bubbles: true }));
      })()`);
      await until(() => evaluate(`Boolean(${docView('button[aria-label="加粗"]:not(:disabled)')})`), 'Word font group follows the selected text');
      await evaluate(docView('button[aria-label="加粗"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.status', { id: activeId })).dirty, 'Word ribbon updates native run formatting');
      await undo();
      await openRibbon('布局');
      await evaluate(docView('button[aria-label="横向纸张"]') + '.click()');
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        return content.word.sections[0].pageLayout.orientation === 'landscape';
      }, 'Word layout ribbon changes the native section');
      await openRibbon('开始');
      await undo();
    } else if (name.endsWith('.pptx')) {
      await openRibbon('插入');
      await evaluate(docView('button[aria-label="复制幻灯片"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.preview', { id: activeId })).content.presentation.slides.length === total + 1,
        'the presentation ribbon duplicates the active slide');
      await openRibbon('开始');
      await undo();
      await openRibbon('设计');
      await evaluate(`(() => {
        const color = ${docView('input[aria-label="背景颜色"]')};
        color.value = '#2f7873';
        color.dispatchEvent(new Event('change', { bubbles: true }));
      })()`);
      await until(async () => (await runtime.dispatch('document.preview', { id: activeId })).content.presentation.slides[0].background.fill.color?.toLowerCase() === '#2f7873',
        'presentation ribbon changes native slide background');
      await undo();
      await openRibbon('开始');
      await openRibbon('插入');
      await evaluate(docView('button[aria-label="表格"]') + '.click()');
      const tableSize = `document.querySelector('.office-slide-table-grid [data-rows="3"][data-columns="3"]')`;
      await until(() => evaluate('Boolean(' + tableSize + ')'), 'PowerPoint offers a 3 by 3 table');
      await evaluate(tableSize + '.click()');
      const slideTable = docView('.document-pages .slide-surface:not([hidden]) .office-slide-table');
      await until(() => evaluate(slideTable + '?.rows.length === 3'), 'PowerPoint Insert creates a native table');
      await evaluate(slideTable + '.querySelector("td").click()');
      await until(() => evaluate(`Boolean(${docView('button[role=tab][aria-label="表格工具"]')})`), 'selected table opens contextual tools');
      await openRibbon('表格工具');
      await evaluate(docView('button[aria-label="向下插入行"]') + '.click()');
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        return content.presentation.slides[0].elements.find(element => element.type === 'table')?.rows.length === 4;
      }, 'PowerPoint table ribbon writes native rows');
      await until(() => evaluate(slideTable + '?.rows.length === 4'), 'PowerPoint redraws the changed table');
      await evaluate(docView('button[aria-label="撤销"]:not(:disabled)') + '.click()');
      await until(() => evaluate(slideTable + '?.rows.length === 3'), 'the table row edit can be undone independently');
      await undo();
      const shape = docView('.document-pages .slide-surface:not([hidden]) [data-slide-shape]');
      await evaluate(shape + '.click()');
      await openRibbon('动画');
      const animate = docView('button[aria-label="添加动画"]:not(:disabled)');
      await until(() => evaluate(`Boolean(${animate})`), 'selected shape enables the animation command');
      await evaluate(animate + '.click()');
      await evaluate('document.querySelector(".form-popover form").requestSubmit()');
      let animatedShape;
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        animatedShape = content.presentation.slides[0].animations.find(effect => effect.preset === 'appear')?.targetShapeId;
        return Boolean(animatedShape);
      }, 'PowerPoint animation ribbon saves a native entrance');
      await until(() => evaluate(`Boolean(${docView('button[aria-label="删除动画"]:not(:disabled)')})`),
        'the slide editor has loaded the new animation before starting playback');
      await openRibbon('放映');
      await evaluate(docView('button[aria-label="从当前页放映"]') + '.click()');
      const presenting = 'document.querySelector(' + JSON.stringify('.office-slideshow [data-presentation-shape="' + animatedShape + '"]') + ')';
      const opacity = `(${presenting} && getComputedStyle(${presenting}).opacity)`;
      await until(() => evaluate(opacity + ' === "0"'), 'the native entrance initially hides the animated shape');
      await evaluate('document.querySelector(".office-slideshow button[aria-label=下一页]").click()');
      await until(() => evaluate(opacity + ' === "1"'), 'the click-driven native entrance reveals the shape');
      await evaluate('document.querySelector(".office-slideshow button[aria-label=关闭]").click()');
      await openRibbon('开始');
      await undo();
    } else if (spreadsheet) {
      await until(() => evaluate('Boolean(' + docView('td[data-cell="A1"]') + ')'), 'grid redraw after formula undo');
      await evaluate(`(() => {
        ${docView('td[data-cell="A1"]')}.click();
        const grid = ${docView('.worksheet-scroll')};
        grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
      })()`);
      const field = docView('td[data-cell="A1"] input');
      await until(() => evaluate('Boolean(' + field + ')'), 'F2 edits the active worksheet cell');
      await evaluate(`${field}.value = 'discard'; ${field}.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))`);
      assert.equal((await runtime.dispatch('document.status', { id: activeId })).dirty, false);
      await evaluate(`${docView('.worksheet-scroll')}.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }))`);
      await evaluate(`${field}.value = "'00123"; ${field}.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))`);
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        return content.workbook.sheets[0].rows[0].cells[0].value === '00123';
      }, 'explicit worksheet text retains leading zeroes in the native AST');
      await undo();
      await until(() => evaluate(`Boolean(${docView('td[data-cell="A2"]')})`), 'sheet cells return after undo');
      await evaluate(docView('td[data-cell="A2"]') + '.click()');
      await until(() => evaluate(`Boolean(${docView('button[aria-label="加粗"]:not(:disabled)')})`), 'sheet formats active cell');
      await evaluate(docView('button[aria-label="加粗"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.status', { id: activeId })).dirty, 'sheet ribbon updates the active cell format');
      await undo();
    } else if (portable) {
      await openRibbon('页面');
      await evaluate(`(() => {
        const rotate = ${docView('select[aria-label="旋转页面"]')};
        rotate.value = '90';
        rotate.dispatchEvent(new Event('change', { bubbles: true }));
      })()`);
      await until(async () => (await runtime.dispatch('document.preview', { id: activeId, page: 1 })).content.pageSizes[0].rotation === 90,
        'PDF page group rotates the native page');
      await undo();
      await openRibbon('批注');
      await evaluate(docView('button[aria-label="矩形标注"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.preview', { id: activeId, page: 1 })).content.pages[0].annotations
        .some(annotation => annotation.subtype === 'Square'), 'PDF comment ribbon writes a native annotation');
      await undo();
      await openRibbon('开始');
    }
    await maximizeEditor(false);
    await until(() => evaluate('Boolean(' + docView('.document-ribbon:not([hidden])') + ')'), 'edit view restores to the workspace ' + name);
    await shot('document-' + name.split('.').at(-1));
    await resize(920, 820);
    await until(() => evaluate('innerWidth === 920 && document.querySelectorAll(".dock").length === 3'), 'compact ribbon in ' + name);
    await openRibbon(portable ? '编辑' : '开始');
    const more = docView('.office-group-overflow:not([hidden])');
    await until(async () => {
      const groups = await evaluate(completeGroups);
      return groups.fits && (groups.compact || groups.shown < groups.total && await evaluate('Boolean(' + more + ')'));
    }, 'extra groups can be reached without clipping in ' + name);
    const moreGroup = portable ? '文档信息' : '编辑';
    const groupTrigger = docView('.office-group-slot[data-office-group="compact"] .office-group-trigger[aria-label="' + moreGroup + '"]');
    if (await evaluate('Boolean(' + groupTrigger + ')')) await evaluate(groupTrigger + '.click()');
    else {
      await evaluate(more + '.click()');
      const openGroup = 'document.querySelector(' + JSON.stringify('.menu [role=menuitem][aria-label="' + moreGroup + '"]') + ')';
      await evaluate(openGroup + '.click()');
    }
    const popup = 'document.querySelector(".office-group-popup")';
    await until(() => evaluate(popup + '?.getAttribute("aria-label") === ' + JSON.stringify(moreGroup)), 'the overflow shows the whole requested group in ' + name);
    if (name.endsWith('.docx')) {
      await shot('ribbon-narrow-group');
      await evaluate(`${popup}.querySelector(${JSON.stringify('button[aria-label="替换文字"]')}).click()`);
      const replaceDialog = docView('.word-advanced-find[open][aria-label="查找和替换"]');
      await until(() => evaluate(`Boolean(${replaceDialog}?.querySelector('button[aria-label="预览替换范围"]'))`),
        'Word overflow opens the native find-and-replace dialog');
      await evaluate(`${replaceDialog}.querySelector('button[aria-label="关闭"]').click()`);
    }
    await evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));`);
    const activeTab = docView('.document-ribbon-tab[aria-selected="true"]');
    await evaluate(`${activeTab}.focus(); ${activeTab}.dispatchEvent(new KeyboardEvent('keydown', { key: 'End', bubbles: true }));`);
    assert.ok(await evaluate(`(() => {
      const tab = ${activeTab};
      const frame = ${docView('.document-ribbon-tabs')}.getBoundingClientRect();
      const bounds = tab.getBoundingClientRect();
      return !tab.inert && tab === document.activeElement && bounds.left >= frame.left - 1 && bounds.right <= frame.right + 1;
    })()`), 'keyboard navigation keeps the selected tab fully visible in ' + name);
    const collapse = docView('button[aria-label="折叠功能区"]');
    await evaluate(collapse + '.click()');
    assert.equal(await evaluate(docView('.office-ribbon-body') + '.hidden'), true);
    await evaluate(`${activeTab}.focus(); ${activeTab}.dispatchEvent(new KeyboardEvent('keydown', { key: 'Home', bubbles: true }));`);
    assert.equal(await evaluate(docView('.office-ribbon-body') + '.hidden'), false);
    if (name.endsWith('.docx') || name.endsWith('.pdf')) {
      const tabVisibility = `(() => {
        const strip = document.querySelector('.document-pane').closest('.dock').querySelector('.tabs');
        const visible = strip.getBoundingClientRect();
        const active = strip.querySelector('.tab[data-active=true]').getBoundingClientRect();
        return { active: [active.left, active.right], strip: [visible.left, visible.right], scroll: strip.scrollLeft,
          overflow: strip.parentElement.hasAttribute('data-tab-overflow') };
      })()`;
      try {
        await until(async () => {
          const { active, strip } = await evaluate(tabVisibility);
          return active[0] >= strip[0] - 1 && active[1] <= strip[1] + 1;
        }, 'active document tab remains visible after resizing in ' + name);
      } catch (error) {
        throw new Error(error.message + ' ' + JSON.stringify(await evaluate(tabVisibility)), { cause: error });
      }
      if (name.endsWith('.docx')) {
        assert.ok(await evaluate(`(() => {
          const page = document.querySelector('.office-page');
          const { paddingLeft, paddingRight } = getComputedStyle(page);
          const toolbar = document.querySelector('.office-ribbon-groups');
          return page.clientWidth - parseFloat(paddingLeft) - parseFloat(paddingRight) >= 160 && toolbar.clientWidth <= page.closest('.document-pane').clientWidth;
        })()`), 'Word text retains readable width and a stable edit toolbar');
        await shot('document-narrow');
      } else {
        assert.ok(await evaluate(`(() => {
          const page = document.querySelector('.pdf-stage');
          return page.getBoundingClientRect().right <= page.closest('.document-body').getBoundingClientRect().right
            && document.querySelector('.pdf-text span')?.getBoundingClientRect().width > 0;
        })()`), 'PDF preview and text layer fit the document Dock');
      }
    }
    await resize(1280, 900);
    if (name.endsWith('.xlsx')) {
      await openFileTree();
      const copy = 'sample1-watched-copy.xlsx';
      await evaluate(`${docView('.office-file-menu[aria-label=文件]')}.click()`);
      await evaluate('Array.from(document.querySelectorAll(".menu button")).find(item => item.textContent.trim() === "另存为").click()');
      await until(() => evaluate(`Boolean(${pathPicker})`), 'Excel opens the shared Save As picker');
      await evaluate(`(() => {
        const filename = ${pathPicker}.querySelector('[aria-label="文件名"]');
        filename.value = ${JSON.stringify(copy)};
        filename.dispatchEvent(new Event('input'));
      })()`);
      await evaluate(`${pickerAccept}.click()`);
      await until(async () => existsSync(join(home, copy)) && await evaluate(`Boolean(${fileRow(copy)})`),
        'Excel Save As appears in the open tree without switching workspace');
    }
    if (name.endsWith('.docx')) {
      await until(() => evaluate('innerWidth === 1280 && Boolean(document.querySelector(".office-page"))'), 'Word returned to full width');
      await openRibbon('插入');
      await evaluate(docView('button[aria-label="插入段落"]') + '.click()');
      await evaluate('document.querySelector(".form-popover textarea").value = "WorkBench document change"; document.querySelector(".form-popover form").requestSubmit()');
      const dirty = 'document.querySelector("[data-view=document] .tab[data-active=true] .tab-dirty")';
      await until(() => evaluate('!' + dirty + '.hidden && !document.querySelector(".form-popover")'), 'dirty document tab');
      await evaluate('document.querySelector(".document-mode").click()');
      await until(() => evaluate('document.querySelector(".document-ribbon").hidden'), 'Word switched back to read-only');
      assert.equal(await evaluate(dirty + '.hidden'), false);
      assert.ok(await evaluate('document.querySelector(".document-body").textContent.includes("WorkBench document change")'));

      await openChat(nested.id);
      assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] [data-file-tab]").length'), 0);
      await openFileTree();
      await until(() => evaluate('Boolean(' + match + ')'), 'the same document is available in the child chat');
      await evaluate(match + '.click()');
      await until(() => evaluate('Boolean(document.querySelector(".office-page"))'), 'child chat document loaded');
      assert.equal(await evaluate('document.querySelector("[data-view=document] .tab[data-active=true]").dataset.documentId'), activeId);
      assert.ok(await evaluate('document.querySelector(".document-body").textContent.includes("WorkBench document change")'));
      await openChat();
      await until(() => evaluate('document.querySelector(".document-body")?.textContent.includes("WorkBench document change")'),
        'the parent document draft returns when switching back');
      await openHome(primaryGroup);
      await openFileTree();
      await until(() => evaluate('Boolean(' + match + ')'), 'document is available from the workspace home');
      await evaluate(match + '.click()');
      await until(() => evaluate('Boolean(document.querySelector(".office-page"))'), 'home document loaded');
      assert.ok(await evaluate('document.querySelector(".document-body").textContent.includes("WorkBench document change")'));
      const homeDocument = await evaluate('document.querySelector("[data-view=document] .tab[data-active=true]").dataset.documentId');
      assert.equal(homeDocument, activeId);
      assert.equal((await runtime.dispatch('document.status', { id: homeDocument, homeWorkspace: workspace.id })).dirty, true);
      await assert.rejects(runtime.dispatch('tool.invoke', { name: 'document_read', session: first.id, input: { id: homeDocument } }), /Agent/u);
      await openChat();
      await until(() => evaluate('document.querySelector(".document-body")?.textContent.includes("WorkBench document change")'),
        'the same document draft stays open when returning to the chat');

      const copies = join(home, 'Saved copies');
      const original = readFileSync(join(home, name));
      mkdirSync(copies);
      await evaluate('document.querySelector(".document-mode").click()');
      await until(() => evaluate('Boolean(document.querySelector(".office-file-menu[aria-label=文件]")) && !document.querySelector(".document-ribbon").hidden'), 'Word file menu');
      await evaluate('document.querySelector(".office-file-menu[aria-label=文件]").click()');
      await evaluate('Array.from(document.querySelectorAll(".menu button")).find(item => item.textContent.trim() === "另存为").click()');
      await until(() => evaluate(`${pathPicker} && Boolean(${pickerRow('Saved copies')})`), 'Save As uses the common folder list');
      await evaluate(`${pickerRow('Saved copies')}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
      await until(() => evaluate(`${pathPicker}.querySelector('.path-picker-toolbar input').value.endsWith('Saved copies')
        && !${pickerAccept}.disabled`), 'Save As navigates to the selected folder');
      await evaluate(`(() => {
        const filename = ${pathPicker}.querySelector('[aria-label="文件名"]');
        filename.value = 'saved.docx';
        filename.dispatchEvent(new Event('input'));
      })()`);
      await shot('save-as-picker');
      await evaluate(`${pickerAccept}.click()`);
      await until(async () => existsSync(join(copies, 'saved.docx')) && await evaluate(`!${pathPicker} && ${dirty}.hidden`),
        'Save As writes a separate file through the shared chooser');
      assert.deepEqual(readFileSync(join(home, name)), original);
      await openFileTree();
      const copiesRow = fileRow('Saved copies');
      await until(() => evaluate(`Boolean(${copiesRow})`), 'the real Save As destination is visible in the current workspace');
      await evaluate(`if (${copiesRow}.getAttribute('aria-expanded') === 'false') ${copiesRow}.click()`);
      await until(() => evaluate(`Boolean(${fileRow('saved.docx')})`), 'the Save As copy is visible without changing workspace');
    }
    console.log('Web verified native document editing and responsive ribbon for ' + name);
  }
  console.log('DOCX, XLSX, PPTX and PDF support search and copy in read mode and switch to editing in one additional Dock');
  await resize(920, 820);
  await until(() => evaluate('Boolean(document.querySelector(".tabrow[data-tab-overflow] .tab-pagination[aria-label=全部打开文件]"))'
    + ' && document.querySelector(".tabrow[data-tab-overflow] .tab-pagination[aria-label=全部打开文件]").getClientRects().length > 0'),
  'the editor file list appears when the tabs overflow');
  await evaluate('document.querySelector(".tabrow[data-tab-overflow] [aria-label=全部打开文件]").click()');
  await shot('editor-file-list');
  await evaluate('document.querySelector(\'[role=menuitem][aria-label="sample1.pptx"]\').click()');
  await until(() => evaluate('Boolean(document.querySelector(".document-pane .slide-surface"))'), 'file list activates a clipped tab');
  assert.equal(await evaluate(`${fileRow('sample1.pptx')}.getAttribute('aria-current')`), 'true',
    'the file tree follows the active editor tab');
  await resize(1280, 900);
  await openFileTree();
  const code = fileRow('fixture.ts');
  await until(() => evaluate('Boolean(' + code + ')'), 'TypeScript file in the workspace');
  await evaluate(code + '.click()');
  await until(() => evaluate('Boolean(document.querySelector(".editorHost .monaco-editor"))'), 'Monaco code view');
  assert.ok(await evaluate(`(() => {
    const node = document.querySelector('.editorHost .monaco-editor');
    const editor = monaco.editor.getEditors().find(item => item.getDomNode() === node);
    const options = editor.getOption(monaco.editor.EditorOption.scrollbar);
    const thumb = node.querySelector('.monaco-scrollable-element > .scrollbar.vertical > .slider');
    return options.verticalScrollbarSize === 10 && options.horizontalScrollbarSize === 10
      && getComputedStyle(thumb).width === '10px' && getComputedStyle(thumb).backgroundClip === 'padding-box';
  })()`), 'Monaco paints the same inset thumb while preserving its drag width');
  assert.equal(await dockId('editor'), rightDock);
  await resize(880, 820);
  await until(() => evaluate(`${openTextEditor}.getLayoutInfo().width < 360`), 'narrow editor Dock');
  await evaluate(`(() => {
    const editor = ${openTextEditor};
    editor.focus();
    editor.setPosition({ lineNumber: 2, column: 9 });
    return editor.getAction('editor.action.triggerSuggest').run();
  })()`);
  await until(() => evaluate(`(() => {
    const widget = document.querySelector('.suggest-widget.visible');
    if (!widget?.querySelector('.monaco-list-row')) return false;
    const box = widget.getBoundingClientRect();
    const dock = document.querySelector('.editorHost').getBoundingClientRect();
    return box.left >= 0 && box.left + 12 < dock.left && box.right <= innerWidth && box.bottom <= innerHeight
      && widget.contains(document.elementFromPoint(box.left + 12, box.top + 12));
  })()`), 'Monaco suggestions are visible and interactive outside the narrow editor Dock');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate('!document.querySelector(".suggest-widget.visible")'), 'Escape dismisses the completion list');
  await resize(1280, 900);
  await until(() => evaluate(`${openTextEditor}.getLayoutInfo().width > 360`), 'restore the editor width');
  const dockWidths = () => evaluate('[...document.querySelectorAll(".dock")].map(dock => Math.round(dock.getBoundingClientRect().width))');
  const initialWidths = await dockWidths();
  await evaluate('document.activeElement.blur()');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 24, y: 440 });
  assert.deepEqual(await evaluate('[...document.querySelectorAll(".dock-nav-menu")].map(menu => getComputedStyle(menu).opacity)'), ['1', '1', '1']);
  assert.equal(await evaluate('monaco.editor.getModels().some(model => model.getValue().length > 24000 && model.getValue().includes("lastLine"))'), true);
  assert.ok(await evaluate('document.querySelector(".editor-status").title.endsWith("fixture.ts")'));
  assert.ok(await evaluate(`(() => {
    const tools = document.querySelector('.editor-toolbar').getBoundingClientRect();
    return tools.height === 26 && tools.bottom === document.querySelector('.editor-pane').getBoundingClientRect().bottom;
  })()`));
  await evaluate('const model = monaco.editor.getModels()[0]; model.setValue(model.getValue() + "\\n// editor draft");');
  await until(() => evaluate('!document.querySelector("[data-view=editor] .tab[data-active=true] .tab-dirty").hidden'), 'dirty editor tab');
  const visibleCode = 'window.monaco?.editor?.getEditors().find(editor => editor.getDomNode()?.isConnected)?.getModel()';
  await openChat(nested.id);
  assert.equal(await evaluate(`document.querySelectorAll('[data-window=editor] button[aria-label="fixture.ts"]').length`), 0);
  await openFileTree();
  await until(() => evaluate('Boolean(' + code + ')'), 'the same code file is available in the child chat');
  await evaluate(code + '.click()');
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('lastLine'))`), 'child chat opens the same source file');
  assert.ok(await evaluate(`${visibleCode}.getValue().includes('// editor draft')`));
  await evaluate(`(() => { const model = ${visibleCode}; model.setValue(model.getValue() + '\\n// child draft') })()`);
  await openChat();
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('// editor draft'))`), 'shared editor draft returns after switching');
  assert.ok(await evaluate(`${visibleCode}.getValue().includes('// child draft')`));
  await openChat(nested.id);
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('// child draft'))`), 'the shared draft also returns in the child chat');
  await openChat();
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('// editor draft'))`), 'parent restores the selected editor tab');
  await openFileTree();
  await evaluate(`(() => {
    const source = document.querySelector('[data-view=editor] .tab[data-active=true]');
    const target = document.querySelector('[data-window=session] .window-header');
    const dataTransfer = new DataTransfer();
    source.dispatchEvent(new DragEvent('dragstart', { bubbles: true, dataTransfer }));
    target.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer }));
  })()`);
  assert.equal(await dockId('editor'), rightDock);
  const openTabs = await evaluate('document.querySelectorAll("[data-window=editor] .tab").length');
  await moveWindow('editor', centerDock);
  assert.equal(await dockId('editor'), centerDock);
  assert.equal(await dockId('session'), undefined);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] .tab").length'), openTabs);
  await rail('session');
  assert.equal(await dockId('editor'), undefined);
  await rail('editor');
  await openFileTree();
  await until(() => evaluate('Boolean(' + code + ')'), 'workspace tree after moving the editor window');
  await evaluate(code + '.click()');
  await until(() => evaluate('Boolean(document.querySelector("[data-view=editor] .monaco-editor"))'), 'reopening the moved file');
  assert.equal(await dockId('editor'), centerDock);
  assert.equal(await evaluate('document.querySelectorAll(\'.tab button[aria-label="fixture.ts"]\').length'), 1);
  assert.ok(await evaluate('monaco.editor.getModels().some(model => model.getValue().includes("// editor draft"))'));
  await call('Page.reload', {});
  await until(async () => await dockId('editor-empty') === centerDock, 'the assigned editor Dock stays visible when the app reloads on chat home');
  await openChat();
  await rail('editor');
  await until(async () => await dockId('editor') === centerDock && await evaluate(`Boolean(${visibleCode}?.getValue().includes('// editor draft'))`),
    'the assigned editor Dock restores the chat’s draft after reloading');
  await moveWindow('editor', rightDock);
  await rail('session');
  assert.deepEqual(await dockWidths(), initialWidths);
  await moveWindow('editor', centerDock);
  await openLayouts();
  await management('.management-layout button[aria-label=保存当前布局]');
  await evaluate(`(() => {
    const form = document.querySelector('.layout-name-form');
    form.querySelector('input').value = 'Editor in the center';
    form.requestSubmit();
  })()`);
  await management('.management-layout button[aria-label=恢复默认布局]');
  await closeManagement();
  assert.equal(await dockId('sessions'), leftDock);
  assert.equal(await dockId('session'), centerDock);
  assert.equal(await dockId('editor'), undefined);
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".dock"), dock => dock.getBoundingClientRect().left)'), bounds);
  await call('Page.reload', {});
  await until(async () => await dockId('sessions') === leftDock && await dockId('session') === centerDock, 'the default layout stays restored after reload');
  await openLayouts();
  await management('.management-layout button[aria-label="应用布局 Editor in the center"]');
  await closeManagement();
  assert.equal(await dockId('editor-empty'), centerDock, 'the saved custom Dock placement survives reload');
  await restoreLayout();
  await rail('editor');
  assert.equal(await dockId('editor-empty'), rightDock);
  await openChat();
  assert.equal(await dockId('editor'), rightDock);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] .tab").length'), openTabs);
  await until(() => evaluate('window.monaco?.editor?.getModels().some(model => model.getValue().includes("// editor draft"))'), 'layout reset retains the open files and their drafts');
  await openFileTree();

  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=设置]');
  await setting('常规');
  await until(() => evaluate('Boolean(document.querySelector("select[aria-label=语言]"))'), 'appearance settings');
  await evaluate('const choice = document.querySelector("select[aria-label=语言]"); choice.focus(); choice.value="en-US"; choice.dispatchEvent(new Event("change"));');
  await management('.management-footer .primary-button');
  await until(() => evaluate('Boolean(document.querySelector("#activity button[aria-label=Files]"))'), 'English interface');
  assert.ok(await evaluate('document.querySelector(".settings-tabs button[aria-selected=true]").textContent === "General" && document.querySelector("select[aria-label=Language]").value === "en-US"'));
  await evaluate('document.querySelector("button[aria-label=Light]").click()');
  await management('.management-footer .primary-button');
  await until(() => evaluate('getComputedStyle(document.body).backgroundColor === "rgb(216, 220, 226)"'), 'Light theme');
  await shot('settings-light');
  await closeManagement();
  await call('Page.reload', {});
  await until(() => evaluate('document.documentElement.lang === "en-US" && document.documentElement.dataset.theme === "light" && document.querySelectorAll(".dock").length === 3'),
    'remembered theme, language and layout');
  console.log('Monaco loaded and the workbench retained its language, theme and Docks after reload');
  const divider = await evaluate(`(() => {
    const dock = document.querySelector(${JSON.stringify('.dock[data-dock="' + leftDock + '"]')});
    const box = dock.querySelector('[role=separator][aria-orientation=vertical]').getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + 40 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...divider, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 3, y: divider.y, button: 'left', buttons: 1 });
  await until(() => evaluate('Boolean(document.querySelector(".fold-preview"))'), 'divider fold preview');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: 3, y: divider.y, button: 'left' });
  await until(() => evaluate('document.querySelectorAll(".dock").length === 2'), 'divider folds a Dock');
  await openFileTree();
  await until(() => evaluate('document.querySelectorAll(".dock").length === 3'), 'restore original Dock content');
  console.log('Divider dragging previews and folds a Dock, and the rail restores its window');
  await resize(736, 820);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1'), 'Web focused Dock in a narrow window');
  await rail('sessions');
  assert.ok(await evaluate(`${primaryGroup}.querySelector('.tree-label').clientWidth >= 172`));
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440'), '440-pixel window');
  await shot('tree-narrow-light');
  assert.ok(await evaluate('document.querySelector(".dock").getBoundingClientRect().right === 440 && document.documentElement.scrollWidth === 440'));
  await evaluate(`${treeRow}.querySelector('.tree-more').focus(); ${treeRow}.querySelector('.tree-more').click()`);
  await sleep(170);
  assert.ok(await evaluate(`(() => {
    const menu = document.querySelector('.menu--session');
    const bounds = menu.getBoundingClientRect();
    return menu.querySelector('.menu-label').textContent === 'Fixture Session'
      && bounds.left >= 5 && bounds.right <= innerWidth - 5
      && bounds.top >= 5 && bounds.bottom <= innerHeight - 5
      && getComputedStyle(menu).animationDuration === '0.15s';
  })()`), 'the narrow session menu stays inside the viewport and animates from the trigger');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  assert.equal(await evaluate('document.activeElement.classList.contains("tree-more")'), true);
  console.log('Web renders the session tree and default two Docks and adapts to a narrow window');

  const connectionId = 'chrome';
  const externalTool = (name, input = {}, session = first.id) => runtime.dispatch('tool.invoke', {
    session, name: 'external_browser_' + name, input,
  });
  assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=browser]"))'), false);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=external-browser-tabs]"))'), false);
  await assert.rejects(runtime.dispatch('browser.open', { url: 'about:blank', session: first.id }, undefined, 'web'), /内置浏览器宿主/u);
  let sideEffectsPage;
  let modelDirectoryLookups = 0;
  const rejectedModelInput = 'Send with an outdated model ID';
  const rejectedEffortInput = 'Send with an outdated thinking effort';
  const missingFileInput = 'Read the missing conversation fixture';
  const automaticRetryInput = 'Send while the provider is temporarily unavailable';
  let automaticRetryAttempts = 0;
  const groupedToolInput = 'Show consecutive tools and a separate final check.';
  const rejectedModelMessage = 'Model deepseek-flash has been removed from this endpoint.';
  const rejectedEffortMessage = 'The reasoning_effort value max is unsupported for deepseek-flash.';
  site = createServer(async (req, res) => {
    if (req.url === '/v1/models') {
      modelDirectoryLookups += 1;
      res.writeHead(500);
      res.end('This fixture has no remote model directory.');
      return;
    }
    if (req.url === '/v1/chat/completions') {
      const chunks = [];
      for await (const chunk of req) chunks.push(chunk);
      const { messages, model, reasoning_effort } = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      const latest = messages.at(-1);
      const userText = latest.role === 'user' && typeof latest.content === 'string'
        ? latest.content.split('\n\n[CURRENT PERMISSION MODE]\n')[0] : undefined;
      if (userText === rejectedModelInput && model === 'deepseek-flash') {
        res.writeHead(404, { 'content-type': 'application/json' });
        res.end(JSON.stringify({ error: { code: 'model_not_found', message: rejectedModelMessage } }));
        return;
      }
      if (userText === rejectedEffortInput && model === 'deepseek-flash' && reasoning_effort === 'max') {
        res.writeHead(200, { 'content-type': 'text/event-stream' });
        res.end('data: ' + JSON.stringify({ error: { message: rejectedEffortMessage } }) + '\n\n');
        return;
      }
      if (userText === automaticRetryInput) {
        if (++automaticRetryAttempts === 1) {
          res.writeHead(503, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: { message: 'Temporary model failure' } }));
          return;
        }
        await new Promise(resolve => { finishAutomaticRetry = resolve });
        if (res.destroyed) return;
      }
      if (messages[0].content.startsWith('根据第一条消息生成会话标题。')) {
        res.writeHead(200, { 'content-type': 'text/event-stream' });
        res.end('data: ' + JSON.stringify({ choices: [{
          delta: { content: userText === homeInput ? homeTitle : '' }, finish_reason: 'stop',
        }] }) + '\n\n');
        return;
      }
      if (userText === retryText) {
        res.writeHead(200, { 'content-type': 'text/event-stream' });
        res.write('data: ' + JSON.stringify({ choices: [{ delta: { reasoning_content: liveReasoning }, finish_reason: null }] }) + '\n\n');
        await new Promise(resolve => { continueComposerReply = resolve });
        if (res.destroyed) return;
        res.write('data: ' + JSON.stringify({ choices: [{ delta: { reasoning_content: lastReasoning, content: liveReply }, finish_reason: null }] }) + '\n\n');
        await new Promise(resolve => { finishComposerReply = resolve });
        res.end('data: ' + JSON.stringify({ choices: [{ delta: {}, finish_reason: 'stop' }] }) + '\n\n');
        return;
      }
      if (userText === queuedFixture) {
        res.writeHead(200, { 'content-type': 'text/event-stream' });
        res.write('data: ' + JSON.stringify({ choices: [{ delta: { content: 'Holding the test turn' }, finish_reason: null }] }) + '\n\n');
        await once(res, 'close');
        return;
      }
      const input = userText === 'Make a visible change' ? [
        ['terminal_run', { command: toolCommand }],
        ['file_write', { path: 'notes-effect.txt', mode: 'create', content: 'retained' }],
        ['external_browser_act', { connectionId, id: sideEffectsPage, action: 'type', text: ' and retained' }],
        ['file_read', { path: 'reading-preview.md' }],
        ['file_search', { path: 'tool-fixtures/matches.txt', query: 'Preview hit' }],
        ['file_list', { path: 'tool-fixtures' }],
        ['external_browser_read', { connectionId, id: sideEffectsPage }],
        ['document_open', { path: 'sample1.docx' }],
        ['session_read_turns', { session: nested.id }],
        ['file_replace', { path: 'tool-fixtures/zz-tool-changes.txt', search: 'Change this line.', replacement: 'Changed by the fixture.' }],
      ] : [];
      if (userText === missingFileInput) {
        input.push(['file_read', { path: 'missing-conversation-fixture.txt' }]);
        for (const path of ['.', 'src', 'tool-fixtures', '.']) input.push(['file_list', { path }]);
      }
      // Each tool belongs to a separate model request. The third adds reasoning between calls in the same turn.
      const part = userText === groupedToolInput ? 1 : latest.tool_call_id === 'group-1' ? 2 : latest.tool_call_id === 'group-2' ? 3 : 0;
      if (part) input.push(['file_list', { path: part === 2 ? 'src' : '.' }]);
      if (userText === riskFixture) input.push(['terminal_run', { command: riskCommand }]);
      const delta = input.length ? {
        content: part ? undefined : conversationReply,
        reasoning_content: !part || part === 3 ? 'Check the execution before composing the answer.' : undefined,
        tool_calls: input.map(([name, args], index) => ({ id: part ? 'group-' + part : 'surface-call-' + index, index,
          function: { name, arguments: JSON.stringify(args) } })),
      } : { content: 'Fixture complete' };
      res.writeHead(200, { 'content-type': 'text/event-stream' });
      res.end('data: ' + JSON.stringify({ choices: [{ delta, finish_reason: input.length ? 'tool_calls' : 'stop' }],
        usage: { prompt_tokens: 125, completion_tokens: 25, total_tokens: 150 } }) + '\n\n');
      return;
    }
    if (req.url === '/download.txt') {
      if (!req.headers.cookie?.includes('fixture-session=present')) { res.writeHead(401); res.end(); return }
      res.writeHead(200, { 'content-type': 'text/plain', 'content-disposition': 'attachment; filename="fixture.txt"' });
      res.end('from the authenticated tab');
    } else {
      res.writeHead(200, { 'content-type': 'text/html', 'set-cookie': 'fixture-session=present; HttpOnly; Path=/' });
      res.end('<title>Download fixture</title><p>Cookie installed</p><input id="field"><input type="file" id="file">'
        + '<button id="check" onclick="document.getElementById(&quot;result&quot;).textContent='
        + 'document.getElementById(&quot;field&quot;).value+&quot; &quot;+document.getElementById(&quot;file&quot;).files[0].name">Check</button><p id="result"></p>');
    }
  });
  site.listen(0, '127.0.0.1');
  await once(site, 'listening');
  const fixture = 'http://127.0.0.1:' + site.address().port;
  const externalModule = '.management-home button[aria-label="External browsers"]';
  await management('#activity [data-rail-view=account]');
  await management(externalModule);
  await until(() => evaluate('document.querySelector(".external-browser-settings input")?.value === "chrome://inspect/#remote-debugging"'),
    'management gives the browser setup address');
  assert.equal(await evaluate('document.querySelector(".external-browser-status").dataset.state'), 'disconnected');
  await shot('external-browser-setup');
  await evaluate(`(() => {
    const advanced = document.querySelector('.external-browser-manual');
    advanced.open = true;
    advanced.querySelector('input').value = ${JSON.stringify(root)};
    advanced.querySelector('form').requestSubmit();
  })()`);
  await until(() => evaluate('document.querySelector(".external-browser-status").dataset.state === "connected"'),
    'external connection is activated in Management');
  await shot('external-browser-management');
  await closeManagement();
  const opened = (await externalTool('window', { connectionId, action: 'create', url: fixture })).value;
  const externalPage = opened.tab;
  const childPage = (await externalTool('window', { connectionId, action: 'create', url: fixture + '?chat=child' }, nested.id)).value.tab;
  assert.equal(externalPage.backend, 'chrome');
  assert.equal(childPage.sessionId, nested.id);
  assert.equal((await externalTool('list')).value.connections[0].windows.length, 1);
  assert.equal((await externalTool('list', {}, nested.id)).value.connections[0].windows.length, 1);
  await assert.rejects(runtime.dispatch('browser.read', { id: externalPage.id, session: nested.id }), /不属于当前会话/u);
  sideEffectsPage = externalPage.id;
  const page = { id: externalPage.id, session: first.id };
  await until(async () => (await runtime.dispatch('browser.read', page)).title === 'Download fixture', 'external Chrome page loaded the site');
  const download = await runtime.dispatch('browser.download', { ...page, workspace: workspace.id, url: '/download.txt' });
  assert.equal(download.name, 'fixture.txt');
  assert.equal(runtime.resources.bytes(download.id).toString(), 'from the authenticated tab');
  await runtime.dispatch('browser.upload', { ...page, workspace: workspace.id, selector: '#file', path: join(home, 'fixture.ts') });
  await call('Page.bringToFront', {});
  assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=browser], [data-rail-view=external-browser-tabs], .browser-preview"))'), false);
  console.log('External Chrome windows, session scope, and authenticated transfers work without a Web browser Dock');
  await openChat();
  if (!(await dockId('terminal'))) await rail('terminal');
  await until(() => evaluate('document.querySelector(".terminal-pane .xterm-rows")?.textContent.includes("pty-ok")'), 'terminal output in the Web workbench');
  await until(() => evaluate(`(() => {
    const viewport = document.querySelector('.terminal-body .xterm-viewport');
    return viewport.scrollHeight > viewport.clientHeight && viewport.offsetWidth - viewport.clientWidth === 10;
  })()`), 'terminal scrollback uses the shared width and stays scrollable');
  assert.equal((await scrollbarPaint('.terminal-body .xterm-viewport')).clip, 'padding-box');
  const terminalDock = await dockId('terminal');
  await checkWindowHeaders(evaluate);
  await shot('terminal-narrow-light');
  await evaluate('document.querySelector(\'#activity button[aria-label="Session tree"]\').click()');
  await runtime.dispatch('browser.click', { ...page, selector: '#field' });
  await runtime.dispatch('browser.type', { ...page, text: 'external-browser' });
  await runtime.dispatch('browser.click', { ...page, selector: '#check' });
  assert.match((await runtime.dispatch('browser.read', page)).text, /external-browser fixture\.ts/);
  await runtime.dispatch('browser.click', { ...page, selector: '#field' });
  await runtime.dispatch('provider.set', { id: 'surface-fixture', url: fixture + '/v1', protocol: 'openai-chat' });
  const modelContextWindow = 65_536;
  runtime.store.write(state => {
    state.providers.find(item => item.id === 'surface-fixture').manualModels = [
      { id: 'surface-model', label: 'Workspace Review · Full Context', contextWindow: modelContextWindow,
        thinking: { reasoning: true, adjustable: true, levels: ['low', 'medium', 'high'] } },
      { id: 'quick-model', label: 'Quick model', thinking: { reasoning: false } },
    ];
  });
  await runtime.dispatch('model.use', { modelId: 'surface-model' });
  await runtime.dispatch('session.permissionMode', { id: first.id, mode: 'full' });
  const initial = await runtime.dispatch('message.send', { text: 'Make a visible change', session: first.id });
  const chatRow = selectorFor('session', initial.sessionId);
  await resize(1280, 900);
  await call('Page.navigate', { url: host.address.url });
  await until(() => evaluate(`Boolean(${chatRow})`), 'the workspace tree receives the active conversation');
  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=Settings]');
  await setting('Model providers');
  const contextChoice = 'document.querySelector(\'select[aria-label="Context window limit"]\')';
  assert.deepEqual(await evaluate(`[...${contextChoice}.options].map(option => option.textContent)`),
    ['256K', '512K', '768K', '1M', 'Model default']);
  assert.equal(await evaluate(`${contextChoice}.value`), '256K');
  const selectContext = value => evaluate(`(() => {
    const select = ${contextChoice};
    select.value = ${JSON.stringify(value)};
    select.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
  await selectContext('1M');
  await until(async () => await runtime.dispatch('settings.get', { key: 'contextWindowLimit' }) === '1M'
    && await evaluate(`!${contextChoice}.disabled`), 'Web saves the context window in the runtime');
  await runtime.dispatch('settings.set', { values: { contextWindowLimit: 'model-default' } });
  await until(() => evaluate(`${contextChoice}.value === 'model-default'`), 'Web receives the model-default setting');
  await selectContext('256K');
  await until(async () => await runtime.dispatch('settings.get', { key: 'contextWindowLimit' }) === '256K'
    && await evaluate(`!${contextChoice}.disabled`), 'Web restores the default context cap');
  await until(() => evaluate('Boolean(document.querySelector("section[aria-label=Unconnected] [data-preset-id=deepseek]"))'),
    'provider catalog group has loaded');
  const azurePreset = 'section[aria-label=Unconnected] [data-preset-id=azure]';
  await evaluate('document.querySelector(' + JSON.stringify(azurePreset) + ').scrollIntoView({block:"center"})');
  await management(azurePreset);
  await until(() => evaluate('Boolean(document.querySelector(".provider-form:modal form"))'), 'open the preset connection dialog');
  await evaluate(`(() => {
    const form = document.querySelector('.provider-form form');
    form.querySelector('input[type=url]').value = ${JSON.stringify(fixture + '/v1')};
    form.querySelector('input[type=text]').value = 'team-model';
    form.requestSubmit();
  })()`);
  const secondProvider = () => runtime.snapshot().providers.find(item => item.presetId === 'azure');
  await until(async () => secondProvider() && await evaluate('Boolean(document.querySelector(".management-provider"))'),
    'connect a built-in provider from the unconnected group');
  assert.equal(secondProvider().hasKey, false);
  await backManagement();
  assert.equal(await evaluate('Boolean(document.querySelector("section[aria-label=Unconnected] [data-preset-id=azure]"))'), false);
  const azureChoice = '.provider-connection-row:has(button[aria-label="Azure OpenAI"]) .provider-use';
  await management(azureChoice);
  await until(async () => runtime.snapshot().activeProviderId === secondProvider().id
    && await evaluate('Boolean(document.querySelector(' + JSON.stringify(azureChoice + '[aria-pressed=true]') + '))'),
    'select another connected provider');
  await until(() => evaluate('[...document.querySelectorAll(".composer-model-name")].some(item => item.textContent === "team-model")'),
    'the input model follows the provider selected in settings');
  await management('.provider-connection-row:has(button[aria-label=surface-fixture]) .provider-use');
  await until(() => runtime.snapshot().activeProviderId === 'surface-fixture', 'restore the first connected provider');
  await evaluate(`(() => {
    const filter = document.querySelector('.management-controls input[type=search]');
    filter.value = 'surface-fixture';
    filter.dispatchEvent(new Event('input'));
  })()`);
  await management('.management-list-link[aria-label=surface-fixture]');
  assert.ok(await evaluate('document.querySelector(".management-provider .management-list").textContent.includes("Workspace Review")'));
  await management('.management-provider button[aria-label="Test connection"]');
  await until(() => evaluate('document.querySelector(".provider-feedback")?.textContent === "Connection succeeded · surface-model"'
    + ' && !document.querySelector(".management-provider button[aria-label=\\"Test connection\\"]").disabled'), 'provider detail performs a connection test');
  await shot('management-provider');
  await backManagement();
  assert.ok(await evaluate('document.querySelector(".management-controls input").value === "surface-fixture"'
    + ' && document.activeElement.getAttribute("aria-label") === "surface-fixture"'));
  await closeManagement();
  await evaluate(`${chatRow}.querySelector('.tree-label').click()`);
  assert.equal(await dockId('session'), centerDock);
  assert.equal(await dockId('terminal'), terminalDock);
  await until(() => evaluate('Boolean(document.querySelector(".terminal-pane .xterm"))'), 'terminal mounts alongside an editor after reload');
  assert.equal(await dockId('browser'), undefined);
  await openChat(nested.id);
  assert.equal(await evaluate('document.querySelectorAll(".terminal-tab").length'), 0);
  await checkWindowHeaders(evaluate);
  await openChat();
  const activityButton = `document.querySelector('.turn:last-child .activity-toggle')`;
  const openActivity = async () => {
    await until(() => evaluate(`Boolean(${activityButton})`), 'one activity control');
    await evaluate(`if (${activityButton}.getAttribute('aria-expanded') === 'false') ${activityButton}.click()`);
  };
  await until(() => evaluate(`${activityButton}?.textContent.includes('10 actions') && !document.querySelector('.toolrow')`),
    'all ten calls share one collapsed entry');
  await openActivity();
  const commandCard = `document.querySelector('.terminal-execution[data-call="surface-call-0"]')`;
  await until(() => evaluate(`Boolean(${commandCard}?.dataset.state === 'running')`), 'full mode runs the command directly');
  assert.ok(await evaluate('!document.querySelector(".review-actions")'));
  assert.equal(await evaluate(`${commandCard}.querySelector('.tool-body').hidden`), true);
  assert.equal(await evaluate('document.querySelector(".turn-actions") === null'), true);
  assert.ok(await evaluate(`(() => {
    const list = document.querySelector('.tool-event-list');
    const create = list.querySelector('[data-call="surface-call-1"]');
    const read = list.querySelector('[data-call="surface-call-3"]');
    const paper = getComputedStyle(read);
    return !list.querySelector('.tool-history-toggle')
      && list.querySelectorAll(':scope > .toolrow:not([hidden])').length === 10
      && !list.closest('.turn').querySelector('.assistant-author')
      && create.querySelector('.tool-name').textContent === 'Create file'
      && read.querySelector('.tool-name').textContent === 'Read file'
      && getComputedStyle(create.querySelector('.tool-operation-icon')).color !== getComputedStyle(read.querySelector('.tool-operation-icon')).color
      && paper.backgroundColor === 'rgba(0, 0, 0, 0)' && paper.borderRadius === '0px'
      && paper.borderInlineStartWidth === '0px' && paper.borderBlockStartWidth === '0px'
      && [...list.querySelectorAll('.tool-body')].every(body => body.hidden);
  })()`), 'running and pending actions appear in order with no group heading or card');
  const runningTurn = (await runtime.dispatch('session.show', { id: initial.sessionId })).turns.at(-1);
  const inputBudget = runningTurn.inputBudget;
  assert.ok(Number.isInteger(inputBudget) && inputBudget > 0 && inputBudget < modelContextWindow);
  const contextPercent = await evaluate(`parseFloat(document.querySelector('.context-ring').style.getPropertyValue('--context-fill'))`);
  assert.equal(contextPercent, 100 * (runningTurn.estimate / inputBudget));
  assert.ok(await evaluate(`(() => {
    const box = document.querySelector('.composer');
    const editor = box.querySelector('textarea');
    const ring = box.querySelector('.context-ring').getBoundingClientRect();
    const readout = box.querySelector('.context-ring > span').getBoundingClientRect();
    return box.dataset.phase === 'running' && Math.abs(editor.clientHeight - 2 * parseFloat(getComputedStyle(editor).lineHeight)) < 2
      && Math.abs(ring.left + ring.right - readout.left - readout.right) < 0.1
      && readout.left > ring.left && readout.right < ring.right;
  })()`), 'the composer and centered context indicator remain readable during execution');
  await evaluate(`document.querySelector('.context-button').click()`);
  const values = await evaluate(`Array.from(document.querySelectorAll('.context-popover dd'), item => item.textContent)`);
  assert.deepEqual(values, [runningTurn.estimate.toLocaleString('en-US'), inputBudget.toLocaleString('en-US'), '125', '150']);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await shot('conversation-light');
  const lightScrollbar = await scrollbarPaint('.timeline');
  assert.deepEqual([lightScrollbar.size, lightScrollbar.inset, lightScrollbar.clip], [['10px', '10px'], '3px', 'padding-box']);
  assert.ok(await evaluate(`(() => {
    const messages = document.querySelector('.messages').getBoundingClientRect();
    const composer = document.querySelector('.composer').getBoundingClientRect();
    const reply = document.querySelector('.messages .response');
    const reading = reply.getBoundingClientRect();
    return messages.width <= 1000 && Math.abs((messages.left + messages.right) - (composer.left + composer.right)) < 2
      && Math.abs(reading.left - messages.left) < 1 && Math.abs(reading.right - messages.right) < 1
      && getComputedStyle(reply).fontSize === '16px'
      && getComputedStyle(reply).backgroundColor === 'rgba(0, 0, 0, 0)'
      && getComputedStyle(reply).paddingInlineStart === '0px'
      && getComputedStyle(document.querySelector('.messages .user-bubble')).fontSize === '15px'
      && Boolean(reply.querySelector('table'));
  })()`), 'Markdown spans the conversation column');
  const reply = `document.querySelector('.messages .chat-markdown-body.response')`;
  assert.deepEqual(await evaluate(`[...${reply}.querySelectorAll('.markdown-renderer > .markdown-heading')].map(heading => [
    heading.tagName, getComputedStyle(heading).fontSize, getComputedStyle(heading, '::before').content !== 'none',
  ])`), [
    ['H3', '17px', false], ['H2', '18px', true], ['H3', '17px', false], ['H4', '16px', false],
  ], 'reply headings keep their size at the start and only level two has a marker');
  assert.ok(await rendersInlineExtensions(reply), 'the Agent reply renders HTML, superscripts, and subscripts');
  await until(() => evaluate(`(() => {
    const diagram = ${reply}?.querySelector('.markdown-diagram');
    return diagram?.naturalWidth > 0 && getComputedStyle(diagram.closest('.markdown-mermaid')).backgroundColor === 'rgb(236, 238, 242)';
  })()`), 'chat renders Mermaid in the light theme');
  assert.ok(await themedFlowchart(reply), 'the light diagram uses dark labels');
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${reply};
    const keyword = paper.querySelector('.language-ts .token.keyword');
    return [getComputedStyle(paper).fontFamily.split(',')[0], getComputedStyle(paper.firstElementChild).display,
      getComputedStyle(keyword).color, paper.querySelector('p code').textContent,
      paper.querySelectorAll('.katex').length, paper.querySelectorAll('.markdown-table table').length,
      paper.querySelectorAll('input[type=checkbox]:checked:disabled').length, paper.querySelectorAll('blockquote').length];
  })()`), ['"Sarasa UI SC"', 'flow-root', 'rgb(113, 67, 21)', '$price$', 1, 1, 1, 1]);
  await checkMarkdownContrast(reply);
  assert.deepEqual(await evaluate(`[...${reply}.querySelectorAll('.markdown-code-copy')].map(control => [
    control.textContent, control.getAttribute('aria-label'), Boolean(control.querySelector('.icon')),
  ])`), [['', 'Copy', true], ['', 'Copy', true]], 'code and Mermaid blocks use icon-only copy buttons');
  await mockClipboard();
  await evaluate(`${reply}.querySelector('.markdown-code-block .markdown-code-copy').click()`);
  assert.equal(await evaluate('navigator.clipboard.readText()'), previewCode);
  await evaluate(`${reply}.querySelector('.markdown-outline li:last-child a').click()`);
  assert.ok(await evaluate(`${reply}.contains(document.activeElement) && document.activeElement.id.endsWith('-next-step')`));
  await resize(440, 695);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1 && innerWidth === 440'), 'light narrow conversation');
  assert.ok(await evaluate(`(() => {
    const paper = ${reply};
    const messages = paper.closest('.messages');
    return Math.abs(paper.getBoundingClientRect().width - messages.getBoundingClientRect().width) < 1
      && paper.scrollWidth <= paper.clientWidth;
  })()`), 'Markdown also fits the narrow conversation column');
  await shot('conversation-narrow-light');
  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=Settings]');
  await setting('General');
  await evaluate('document.querySelector("button[aria-label=Dark]").click()');
  await management('.management-footer .primary-button');
  await shot('settings-narrow-dark');
  await closeManagement();
  await resize(1280, 900);
  await until(() => evaluate(`innerWidth === 1280 && Boolean(${chatRow})`), 'session tree restored after widening');
  await evaluate(`${chatRow}.querySelector('.tree-label').click()`);
  await until(() => evaluate(`document.documentElement.dataset.theme === 'dark' && ${commandCard}?.dataset.state === 'running'`), 'dark conversation and live execution');
  await until(() => themedFlowchart(reply), 'the diagram labels and output follow the switch to dark mode');
  await checkMarkdownContrast(reply);
  const darkScrollbar = await scrollbarPaint('.timeline');
  assert.deepEqual(darkScrollbar.size, lightScrollbar.size);
  assert.notEqual(darkScrollbar.color, lightScrollbar.color);
  await shot('conversation-dark');

  await resize(440, 695);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1 && Boolean(document.querySelector(".composer textarea"))'), 'compact conversation');
  const fillComposer = text => evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    editor.value = ${JSON.stringify(text)};
    editor.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await evaluate(`window.composerAction = document.querySelector('.composer-primary');
    window.composerActionBounds = window.composerAction.getBoundingClientRect()`);
  assert.equal(await evaluate(`window.composerAction.getAttribute('aria-label')`), 'Queue');
  await fillComposer('Keep the tool output in the same turn.');
  assert.ok(await evaluate(`(() => {
    const composer = document.querySelector('.composer');
    const send = composer.querySelector('.composer-primary');
    const rect = send.getBoundingClientRect();
    const hit = document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2);
    return send === window.composerAction && rect.x === window.composerActionBounds.x && rect.y === window.composerActionBounds.y
      && send.getAttribute('aria-label') === 'Queue' && !send.disabled && send.contains(hit) && rect.right <= composer.getBoundingClientRect().right
      && rect.right >= composer.getBoundingClientRect().right - 12;
  })()`), 'the send control stays clickable at the right edge');
  const modelButton = '.composer-model:not(.composer-permission, .configure-model, .composer-thinking)';
  const modelLabel = `document.querySelector(${JSON.stringify(modelButton + ' .composer-model-name')}).textContent`;
  const showModels = () => evaluate(`document.querySelector(${JSON.stringify(modelButton)}).click()`);
  const menuAction = label => '[role="menuitem"][aria-label=' + JSON.stringify(label) + ']';
  const chooseModel = async label => {
    const matches = `Array.from(document.querySelectorAll('[role=menuitem]')).find(item => {
      const name = item.getAttribute('aria-label');
      return name === ${JSON.stringify(label)} || name?.startsWith(${JSON.stringify(label + ' · ')});
    })`;
    await until(() => evaluate(`Boolean(${matches})`), 'model menu shows ' + label);
    await evaluate(`(${matches}).click()`);
  };
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.textContent)`),
    ['default', 'low', 'medium', 'high']);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('high'))}).click()`);
  await until(async () => (await runtime.dispatch('session.show', { id: initial.sessionId })).model?.thinking?.level === 'high'
    && await evaluate(`document.querySelector('.composer-thinking').textContent.includes('high')`),
    'thinking effort set through its own menu');
  await showModels();
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.getAttribute('aria-label'))`),
    ['Workspace Review · Full Context', 'Quick model']);
  await chooseModel('Quick model');
  await until(() => evaluate(`${modelLabel}.startsWith('Quick model')`), 'alternate model selected');
  assert.ok(await evaluate(`(() => { const button = document.querySelector('.composer-thinking');
    return !button.hidden && button.disabled && button.textContent === 'default'; })()`));
  await showModels();
  await chooseModel('Workspace Review · Full Context');
  await until(() => evaluate(`${modelLabel}.includes('Workspace Review')`), 'original model selected');
  await shot('conversation-narrow');
  assert.ok(await evaluate(`document.querySelector('.composer-steer').getBoundingClientRect().width > 0`));
  await evaluate(`document.querySelector('.composer-steer').click()`);
  await until(async () => {
    const session = await runtime.dispatch('session.show', { id: initial.sessionId });
    return session.turns.at(-1).supplements.some(input => input.text === 'Keep the tool output in the same turn.')
      && await evaluate(`!document.querySelector('.queue-stop').hidden && document.querySelector('.composer-primary').dataset.action === 'queue'`);
  }, 'steering through the fixed composer action');
  await evaluate('document.querySelector(".composer-attach").click()');
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('[role=menuitem]')].map(item => item.textContent.trim())`),
    ['Reference files', 'Reference a folder', 'Use skill']);
  await evaluate(`[...document.querySelectorAll('[role=menuitem]')].find(item => /reference.*files|files.*reference/i.test(item.textContent)).click()`);
  await until(() => evaluate(`Boolean(${pathPicker}?.querySelector('.path-picker-row'))`), 'the picker lists files on the runtime');
  assert.equal(await evaluate(`Boolean(${pathPicker}.querySelector('.path-picker-device') || document.querySelector('.composer input[type=file]'))`), false);
  assert.equal(await evaluate(`${pathPicker}.querySelector('.path-picker-locations').getClientRects().length`), 0,
    'the narrow Web picker hides shortcuts');
  assert.deepEqual(await evaluate(`[...${pathPicker}.querySelector('.path-picker-header').children]
    .filter(item => item.getClientRects().length).map(item => item.tagName)`), ['H2', 'BUTTON']);
  await shot('attachment-picker-narrow');
  writeFileSync(join(home, 'fixture.png'), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'));
  writeFileSync(join(home, 'composer-notes.txt'), 'Local text fixture.');
  const paths = specimens.map(([name]) => name).concat('fixture.png', 'composer-notes.txt');
  await evaluate(`(() => {
    const form = ${pathPicker}.querySelector('.path-picker-toolbar');
    form.querySelector('input').value = ${JSON.stringify(home)};
    form.requestSubmit();
  })()`);
  await until(() => evaluate(`Boolean(${pickerRow('composer-notes.txt')})`), 'the Web picker navigates on the runtime');
  for (const name of paths) {
    await evaluate(`${pickerRow(name)}.dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true }))`);
  }
  await evaluate(`${pickerAccept}.click()`);
  await until(() => evaluate(`document.querySelectorAll('.composer-attachment').length === 6`), 'six runtime file references');
  const fileDraft = () => runtime.dispatch('workbench.list').then(rows => rows.find(row => row.kind === 'composer' && row.sessionId === initial.sessionId));
  await until(async () => (await fileDraft())?.value.references.length === paths.length, 'runtime paths saved as composer references');
  assert.deepEqual((await fileDraft()).value.references.map(item => [item.kind, item.path]),
    paths.map(name => ['file', realpathSync(join(home, name))]));
  const resourceCount = runtime.store.read().resources.length;
  await evaluate(`(() => {
    const transfer = new DataTransfer();
    transfer.items.add(new File(['fixture'], 'fixture.png', { type: 'image/png' }));
    transfer.items.add(new File(['fixture'], 'notes.txt', { type: 'text/plain' }));
    const composer = document.querySelector('.composer');
    composer.dispatchEvent(new DragEvent('dragover', { dataTransfer: transfer, cancelable: true }));
    composer.dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, cancelable: true }));
  })()`);
  assert.equal(await evaluate(`document.querySelectorAll('.composer-attachment').length`), 6, 'Web drops keep the current references');
  assert.equal(runtime.store.read().resources.length, resourceCount, 'a local device drop does not create runtime resources');
  assert.ok(await evaluate(`(() => {
    const tray = document.querySelector('.composer-tags');
    const editor = document.querySelector('.composer textarea');
    const items = [...tray.querySelectorAll('.composer-attachment')];
    const lines = new Set(items.filter(item => !item.hidden).map(item => item.offsetTop));
    return new Set(items.map(item => item.dataset.kind)).size === 6
      && new Set(items.map(item => getComputedStyle(item).backgroundColor)).size === 6
      && tray.getBoundingClientRect().bottom <= editor.getBoundingClientRect().top
      && lines.size <= 2 && (items.every(item => !item.hidden) || !tray.querySelector('.composer-overflow').hidden)
      && Math.abs(editor.clientHeight - 2 * parseFloat(getComputedStyle(editor).lineHeight)) < 2
      && items.every(item => item.querySelector('.attachment-extension').textContent.startsWith('.'));
  })()`), 'the colored labels wrap above the editor');
  await shot('composer-attachments-dark');
  await evaluate(`document.querySelectorAll('.composer-attachment > button:last-child').forEach(button => button.click())`);
  await fillComposer(Array.from({ length: 12 }, (_, index) => 'Draft line ' + index).join('\n'));
  assert.ok(await evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    return document.querySelector('.attachments').hidden && editor.clientHeight > 2 * parseFloat(getComputedStyle(editor).lineHeight)
      && editor.clientHeight <= 8 * parseFloat(getComputedStyle(editor).lineHeight) + 1 && editor.scrollHeight > editor.clientHeight;
  })()`), 'long drafts scroll in the compact composer');
  await evaluate(`document.querySelector('.composer textarea').setSelectionRange(5, 11); document.querySelector('.composer-long').click()`);
  assert.ok(await evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    return editor.clientHeight > 300 && editor.selectionStart === 5 && editor.selectionEnd === 11
      && document.querySelector('.session').hasAttribute('data-longform');
  })()`), 'long form keeps the original draft and caret');
  await shot('conversation-long-form');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  assert.ok(await evaluate(`!document.querySelector('.session').hasAttribute('data-longform') && document.querySelector('.composer textarea').value.startsWith('Draft line 0')`));
  await fillComposer('');
  console.log('Context budget, stateful composer and steering verified on Web in both themes and a narrow Dock');
  await evaluate(`${commandCard}.querySelector('.tool-name').click()`);
  await until(() => evaluate(`(() => {
    const card = ${commandCard};
    const output = card?.querySelector('.terminal-execution-stdout');
    return card?.dataset.state === 'running' && output?.textContent.includes('**raw terminal**')
      && !card.querySelector('.tool-body').hidden;
  })()`), 'expanding a running command reveals its live plain-text output');
  writeFileSync(join(home, '.release-fixture-command'), 'done');
  await runtime.sessions.waitRequest(initial.requestId, AbortSignal.timeout(7000), false);
  await until(() => evaluate(`document.querySelector('.turn:last-child .response:last-of-type')?.textContent.includes('Fixture complete')
    && !document.querySelector('.turn:last-child .assistant-author')`), 'the final model answer is shown without a speaker label');
  await until(() => evaluate(`(() => {
    const card = ${commandCard};
    const output = card?.querySelector('.terminal-execution-viewport');
    return card?.dataset.state === 'completed' && card.querySelector('.tool-state').textContent === 'Exit 0'
      && card.hasAttribute('data-expanded') && !card.hidden
      && output?.textContent.includes('line 18')
      && output.querySelector('.terminal-execution-stderr').textContent.trim() === 'diagnostic'
      && output.querySelector('strong') === null && !card.querySelector('.tool-body').hidden;
  })()`), 'the terminal keeps expansion and displays stdout, stderr and exit status');
  const eventList = `${commandCard}.closest('.tool-event-list')`;
  const visibleCalls = `[...${eventList}.querySelectorAll(':scope > .toolrow:not([hidden])')].map(row => row.dataset.call)`;
  assert.deepEqual(await evaluate(visibleCalls), Array.from({ length: 10 }, (_, i) => 'surface-call-' + i));
  assert.equal(await evaluate(`${activityButton}.getAttribute('aria-expanded')`), 'true');
  await evaluate(`${activityButton}.click()`);
  assert.ok(await evaluate(`!${commandCard} && !document.querySelector('.assistant-thought')`));
  await openActivity();
  assert.ok(await evaluate(`${commandCard}.querySelector('.tool-body').hidden`), 'opening history does not load detail bodies');
  const readTool = `document.querySelector('.toolrow[data-call="surface-call-3"]')`;
  await until(() => evaluate(`${readTool}?.querySelector('.tool-file-link')?.title.endsWith('/reading-preview.md')`), 'file read links to the resolved editor file');
  assert.ok(await evaluate(`(() => {
    const file = ${readTool}.querySelector('.tool-file-link');
    return file.clientWidth >= file.scrollWidth;
  })()`), 'the filename remains visible when its directory is abbreviated');
  await evaluate(`${readTool}.querySelector('.tool-disclosure .icon').click()`);
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${readTool}.querySelector('.tool-body .chat-markdown-body');
    return [getComputedStyle(paper.querySelector('.markdown-renderer')).display,
      paper.querySelector('.markdown-table table').textContent.includes('Document'),
      getComputedStyle(paper.querySelector('.markdown-table')).borderInlineStartWidth];
  })()`), ['flow-root', true, '1px']);
  assert.ok(await rendersInlineExtensions(`${readTool}.querySelector('.tool-body .chat-markdown-body')`),
    'tool details render HTML, superscripts, and subscripts');
  await evaluate(`${readTool}.querySelector('.tool-operation-icon').click()`);
  assert.equal(await evaluate(`${readTool}.querySelector('.tool-body').hidden`), true);
  await evaluate(`${readTool}.querySelector('.tool-summary').click()`);
  assert.equal(await evaluate(`${readTool}.querySelector('.tool-disclosure').getAttribute('aria-pressed')`), 'true');
  await shot('conversation-execution');
  const footer = 'document.querySelector(".turn:last-child .turn-actions")';
  await until(() => evaluate(`${footer}?.querySelectorAll('button').length === 2`), 'one copy row follows the whole answer');
  assert.equal(await evaluate('document.querySelector(".response .message-actions")'), null);
  await evaluate(`${footer}.querySelector('[aria-label="Copy turn as plain text"]').click()`);
  const copiedText = await evaluate('navigator.clipboard.readText()');
  assert.match(copiedText, /Review complete[\s\S]*Fixture complete/);
  assert.doesNotMatch(copiedText, /### Review complete|\x60{3}|Check the execution before composing the answer|raw terminal|Preview hit/);
  await evaluate(`${footer}.querySelector('[aria-label="Copy turn as Markdown"]').click()`);
  assert.match(await evaluate('navigator.clipboard.readText()'), /### Review complete[\s\S]*Fixture complete/);

  const callRow = index => `document.querySelector('.toolrow[data-call="surface-call-${index}"]')`;
  const matchingCall = (await runtime.dispatch('session.show', { id: initial.sessionId })).turns.at(-1)
    .steps.flatMap(step => step.tools ?? []).find(tool => tool.name === 'file_search');
  assert.ok(matchingCall.result.detailResource);
  await evaluate(`${callRow(3)}.querySelector('.tool-disclosure').click()`);
  await evaluate(`${callRow(4)}.querySelector('.tool-disclosure').click()`);
  const nextOutputPage = `${callRow(4)}.querySelector('.tool-load-state:not([hidden]) button[aria-label="Next page"]:not(:disabled)')`;
  await until(() => evaluate(`Boolean(${nextOutputPage})`), 'externalized search offers another page');
  await until(() => evaluate(`(() => {
    if (${callRow(4)}.querySelectorAll('.tool-result-list .search-hit').length === 160) return true;
    ${nextOutputPage}?.click();
    return false;
  })()`), 'externalized search restores its matching rows after reading the pages');
  assert.ok(await evaluate(`(() => {
    const body = ${callRow(4)}.querySelector('.tool-body');
    const hit = body.querySelector('.search-hit');
    const output = body.querySelector('.tool-result');
    const summary = ${callRow(4)}.querySelector('.tool-summary-label');
    return !body.querySelector('.tool-raw') && output.scrollHeight > output.clientHeight
      && body.scrollHeight === body.clientHeight && hit.querySelector('mark').textContent === 'Preview hit'
      && hit.querySelector('.search-excerpt').textContent.startsWith('09:15:07 POST /upload Preview hit')
      && hit.scrollWidth === hit.clientWidth
      && getComputedStyle(body).backgroundColor === 'rgba(0, 0, 0, 0)'
      && getComputedStyle(body).borderInlineStartWidth === '0px'
      && Math.abs(summary.getBoundingClientRect().left - output.getBoundingClientRect().left) < 1;
  })()`), 'unframed tool output aligns with the summary text');
  await evaluate(`${callRow(4)}.querySelector('.tool-body').scrollIntoView({block:'center'})`);
  await shot('conversation-search-tool');
  const resultViewport = `${callRow(4)}.querySelector('.tool-result')`;
  const grab = await evaluate(`(() => {
    const view = ${resultViewport};
    view.scrollTop = 0;
    const bounds = view.getBoundingClientRect();
    const gutter = view.offsetWidth - view.clientWidth;
    return { x: bounds.right - gutter / 2, y: bounds.top + 13, gutter };
  })()`);
  assert.equal(grab.gutter, 10);
  const point = { x: grab.x, y: grab.y };
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  await shot('conversation-scrollbar-hover');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', button: 'left', buttons: 1, clickCount: 1, ...point });
  const end = { x: point.x, y: point.y + 50 };
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', button: 'left', buttons: 1, ...end });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', button: 'left', clickCount: 1, ...end });
  await until(() => evaluate(`${resultViewport}.scrollTop > 100`), 'the thin scrollbar thumb drags inside the tool output');
  await evaluate(`${resultViewport}.scrollTop = 0`);
  assert.equal(await evaluate(`Boolean(${callRow(4)}.querySelector('a[href*="resource"], .tool-raw, .tool-parameters'))`), false);
  await evaluate(`${callRow(5)}.querySelector('.tool-disclosure').click()`);
  assert.match(await evaluate(`${callRow(5)}.querySelector('.tool-item-link')?.textContent`), /matches\.txt/);
  await evaluate(`${callRow(6)}.querySelector('.tool-disclosure').click()`);
  assert.equal(await evaluate(`${callRow(6)}.querySelector('.tool-file-link').textContent`), 'Download fixture');
  assert.match(await evaluate(`${callRow(6)}.querySelector('.tool-output').textContent`), /Cookie installed/);
  await evaluate(`${callRow(7)}.querySelector('.tool-disclosure').click()`);
  assert.match(await evaluate(`${callRow(7)}.querySelector('.tool-result .tool-fields').textContent`), /sample1\.docx.*DOCX/u);
  assert.equal(await evaluate(`${callRow(8)}.querySelector('.tool-file-link').textContent`), 'Fixture child');
  assert.equal(await evaluate(`document.querySelectorAll('.toolrow[data-expanded]').length`), 1);
  await evaluate(`${callRow(4)}.querySelector('.tool-disclosure').click()`);
  await evaluate(`${callRow(4)}.querySelectorAll('.search-hit')[1].click()`);
  await until(() => evaluate(`document.querySelector(".editor-position")?.textContent === "Ln 2, Col ${hitPrefix.length + 1}"`),
    'an expanded conversation search result opens its file at the actual match');
  await openChat();
  await openActivity();
  await evaluate(`${callRow(9)}.querySelector('.tool-disclosure').click()`);
  assert.deepEqual(await evaluate(`(() => {
    const row = ${callRow(9)};
    return [row.dataset.operation, row.querySelector('.tool-name').textContent,
      ...[...row.querySelectorAll('.tool-change .tool-output')].map(change => change.textContent)];
  })()`), ['change', 'Modify file', 'Change this line.', 'Changed by the fixture.']);
  await evaluate(`${callRow(9)}.querySelector('.tool-file-link').click()`);
  await until(() => evaluate(`monaco.editor.getModels().some(model => model.getValue() === 'Changed by the fixture.\\n')`),
    'a modified file link opens the changed file in the editor');
  await openChat();
  console.log('Conversation uses shared Markdown, whole-turn copy, live terminal output, and typed tool details with file navigation');
  const edited = await runtime.dispatch('message.send', { session: initial.sessionId, mode: 'replace', text: 'Replace the opening message' });
  await runtime.sessions.waitRequest(edited.requestId, AbortSignal.timeout(7000), false);
  for (const file of ['run-effect.txt', 'notes-effect.txt']) assert.equal(readFileSync(join(home, file), 'utf8'), 'retained');
  await runtime.dispatch('browser.click', { ...page, selector: '#check' });
  assert.match((await runtime.dispatch('browser.read', page)).text, /retained/);
  assert.equal((await runtime.dispatch('session.show', { id: initial.sessionId })).turns.length, 1);
  console.log('Replacing a message retained its file, command and browser effects');

  const queued = await runtime.dispatch('message.send', { text: queuedFixture, workspace: workspace.id });
  const queuedSession = () => runtime.dispatch('session.show', { id: queued.sessionId });
  await until(async () => Boolean((await queuedSession()).activeTurnId),
    'the test turn is running while ordinary input can be queued');
  const activeQueuedTurn = (await queuedSession()).activeTurnId;
  await runtime.dispatch('session.stop', { id: queued.sessionId, turnId: runningTurn.id });
  assert.equal((await queuedSession()).activeTurnId, activeQueuedTurn);
  const queuedRow = selectorFor('session', queued.sessionId);
  await evaluate(`document.querySelector('#activity button[aria-label="Session tree"]').click()`);
  await until(() => evaluate(`Boolean(${queuedRow})`), 'queued fixture in the tree');
  await evaluate(`${queuedRow}.querySelector('.tree-label').click()`);
  await fillComposer('Send this once the active turn stops.');
  await evaluate(`document.querySelector('.composer-primary[data-action="queue"]').click()`);
  await until(async () => {
    const session = await runtime.dispatch('session.show', { id: queued.sessionId });
    return session.queue.some(input => input.text === 'Send this once the active turn stops.')
      && await evaluate(`!document.querySelector('.queue-stop').hidden && document.querySelector('.composer-primary').dataset.action === 'queue'`);
  }, 'regular input is queued through the primary button');
  await evaluate(`document.querySelector('.queue-stop').click()`);
  await until(async () => (await queuedSession()).queuePaused && await evaluate(`!!document.querySelector('.queue-count.paused')`), 'stop pauses pending messages');
  assert.equal((await queuedSession()).turns.length, 1);
  await fillComposer('Keep this draft');
  await evaluate(`document.querySelector('.queue-toggle').click(); document.querySelector('.queue-edit').click()`);
  await until(() => evaluate(`document.querySelector('.composer textarea').value === 'Send this once the active turn stops.'`), 'edit the paused item');
  await fillComposer('Unsent local changes');
  const queuedItem = (await queuedSession()).queue[0];
  await runtime.dispatch('message.queue', {
    session: queued.sessionId, action: 'edit', text: 'Edited elsewhere',
    target: { requestId: queuedItem.requestId, kind: 'queued', version: queuedItem.pendingVersion ?? 0 },
  });
  await until(() => evaluate(`document.querySelector('.queue-keep').getBoundingClientRect().width > 0
    && document.querySelector('.composer-primary').disabled`), 'stale edit is recoverable and cannot overwrite another client');
  await evaluate(`document.querySelector('.queue-keep').click()`);
  assert.equal(await evaluate(`document.querySelector('.composer textarea').value`), 'Keep this draft\nUnsent local changes');
  await evaluate(`document.querySelector('.queue-toggle').click(); document.querySelector('.queue-edit').click()`);
  await until(() => evaluate(`document.querySelector('.composer textarea').value === 'Edited elsewhere'`), 'reload the latest queued text');
  await fillComposer('Send this once the active turn stops.');
  await evaluate(`document.querySelector('.composer-primary[data-action="saveQueue"]').click()`);
  await until(async () => (await queuedSession()).queue[0].text === 'Send this once the active turn stops.'
    && await evaluate(`document.querySelector('.composer textarea').value === 'Keep this draft\\nUnsent local changes'
      && !document.querySelector('.queue-pause')?.disabled`), 'save restores the earlier draft and queue position');
  await evaluate(`document.querySelector('.queue-pause').click()`);
  await until(async () => {
    const session = await runtime.dispatch('session.show', { id: queued.sessionId });
    return session.turns[0].status === 'stopped' && session.turns[1]?.status === 'complete'
      && await evaluate(`document.querySelector('.composer-primary').dataset.action === 'send'`);
  }, 'resuming executes the queued turn once and returns to send');

  await fillComposer(retryText);
  await evaluate(`(() => {
    const fetchAction = window.fetch.bind(window);
    window.composerRequests = [];
    window.fetch = async (url, options) => {
      const message = url === '/api/action' && options?.body ? JSON.parse(options.body) : undefined;
      if (message?.action === 'message.receipt' && window.dropReceipt
        && message.args.requestId === window.composerRequests[0]) {
        window.dropReceipt = false;
        throw new TypeError('Fixture receipt lookup interrupted');
      }
      if (message?.action !== 'message.send' || message.args.text !== ${JSON.stringify(retryText)}) return fetchAction(url, options);
      window.composerRequests.push(message.args.requestId);
      const response = await fetchAction(url, options);
      if (window.composerRequests.length === 1) {
        await new Promise(resolve => { window.dropComposerResponse = resolve });
        window.dropReceipt = true;
        throw new TypeError('Fixture reply interrupted');
      }
      return response;
    };
    document.querySelector('.composer-primary').click();
  })()`);
  await until(() => evaluate(`Boolean(window.dropComposerResponse)`), 'submitted draft accepted at the server');
  assert.ok(await evaluate(`document.querySelector('.composer').dataset.phase === 'sending'
    && getComputedStyle(document.querySelector('.composer-edge'), '::after').animationName === 'composer-flash'
    && document.querySelector('.composer-primary').disabled`));
  await evaluate('window.dropComposerResponse()');
  await until(() => evaluate(`document.querySelector('.composer-primary').dataset.action === 'retry'`), 'retry appears in the primary slot');
  await resize(820, 695);
  await until(() => evaluate(`document.querySelectorAll('.dock').length > 1
    && document.querySelector('.composer-primary')?.dataset.action === 'retry'`), 'the retry stays available when the Dock is recreated');
  assert.equal(await evaluate(`document.querySelector('.composer textarea').value`), retryText);
  assert.ok(await evaluate(`document.querySelector('.composer-actions .composer-feedback:not([hidden])').textContent.includes('Draft kept')`));
  await shot('composer-retry');
  await evaluate(`document.querySelector('.composer-primary').click()`);
  await until(async () => Boolean(continueComposerReply)
    && await evaluate(`document.querySelector('.composer').dataset.phase === 'running'
      && document.querySelector('.composer textarea').value === ''
      && document.querySelector('.composer-feedback').hidden`), 'the accepted retry clears its draft and notice');
  const requests = await evaluate('window.composerRequests');
  assert.equal(typeof requests[0], 'string');
  assert.deepEqual(requests, [requests[0], requests[0]]);
  const viewed = await runtime.dispatch('session.show', { id: queued.sessionId });
  assert.equal(viewed.turns.filter(turn => turn.input.text === retryText).length, 1);
  const retryTurn = viewed.turns.find(turn => turn.input.text === retryText);
  const activeThought = `document.querySelector('.turn[data-turn="${retryTurn.id}"] .turn-activity')`;
  await until(() => evaluate(`${activeThought}?.hasAttribute('data-live')
    && ${activeThought}.querySelector('.activity-toggle').getAttribute('aria-expanded') === 'false'
    && !${activeThought}.querySelector('.assistant-thought') && !${activeThought}.parentElement.querySelector('.response')`),
    'reasoning is collected behind one activity control');
  const toggleThought = () => evaluate(`${activeThought}.querySelector('.activity-toggle').click()`);
  await evaluate(`window.streamedThought = ${activeThought}`);
  await toggleThought();
  assert.equal(await evaluate(`${activeThought}.querySelector('.assistant-thought-viewport').textContent`), liveReasoning);
  await until(() => evaluate(`(() => {
    const view = window.streamedThought.querySelector('.assistant-thought-viewport');
    return !window.streamedThought.querySelector('.tool-event-list').hidden && view.clientHeight === 240
      && view.scrollTop > 0 && view.scrollHeight - view.scrollTop - view.clientHeight < 2;
  })()`), 'expanded reasoning follows the live tail');
  await evaluate(`new Promise(resolve => {
    const view = window.streamedThought.querySelector('.assistant-thought-viewport');
    view.addEventListener('scroll', () => resolve(true), { once: true });
    view.scrollTop = 0;
  })`);
  continueComposerReply();
  await until(() => evaluate(`(() => {
    const panel = window.streamedThought;
    const viewport = panel.querySelector('.assistant-thought-viewport');
    return panel.isConnected && !panel.querySelector('.tool-event-list').hidden && viewport.clientHeight === 240
      && viewport.scrollTop === 0 && viewport.textContent === ${JSON.stringify(liveReasoning + lastReasoning)};
  })()`), 'streaming preserves the reading position when the user scrolls up');
  await toggleThought();
  assert.ok(await evaluate(`!window.streamedThought.querySelector('.assistant-thought')`));
  await toggleThought();
  assert.ok(await evaluate(`window.streamedThought.querySelector('.assistant-thought-viewport').textContent.endsWith('answer. 👩🏽‍💻')`));
  const borderAnimation = `getComputedStyle(document.querySelector('.composer-edge'), '::before').animationName`;
  assert.equal(await evaluate(borderAnimation), 'composer-sweep');
  await shot('composer-running');
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'reduce' }] });
  assert.equal(await evaluate(borderAnimation), 'none');
  assert.ok(await evaluate(`document.querySelector('.queue-stop').getBoundingClientRect().width > 0`));
  await call('Emulation.setEmulatedMedia', { features: [] });
  await until(() => evaluate(`document.querySelector('.stream strong')?.textContent === 'Visible while streaming'
    && document.querySelector('.stream .token.keyword')?.textContent === 'const'`), 'a streamed reply uses the shared Markdown renderer');
  await evaluate('window.streamedReply = document.querySelector(".stream")');
  finishComposerReply();
  await until(() => evaluate('!document.querySelector(".stream") && window.streamedReply.isConnected'), 'final reply retains its rendered Markdown');
  assert.ok(await evaluate(`window.streamedThought === ${activeThought} && !window.streamedThought.querySelector('.tool-event-list').hidden
    && !window.streamedThought.hasAttribute('data-live') && window.streamedThought.nextElementSibling === window.streamedReply`));
  const finalChat = await runtime.dispatch('session.show', { id: queued.sessionId });
  const finalStep = finalChat.turns.find(turn => turn.id === retryTurn.id).steps.at(-1);
  assert.equal(finalStep.text, liveReply);
  assert.equal(finalStep.reasoning, liveReasoning + lastReasoning);
  assert.ok(Number.isFinite(finalStep.reasoningDurationMs) && finalStep.reasoningDurationMs >= 0);
  assert.ok(await evaluate(`window.streamedThought.querySelector('.assistant-thought-label').textContent.startsWith('Thought for ')
    && getComputedStyle(window.streamedReply).backgroundColor === 'rgba(0, 0, 0, 0)'`));
  assert.equal(finalStep.continuation, undefined);
  await shot('conversation-reasoning');
  runtime.store.write(next => {
    const previous = next.sessions.find(session => session.id === queued.sessionId).turns.find(turn => turn.id === retryTurn.id).steps.at(-1);
    delete previous.reasoning;
    delete previous.reasoningDurationMs;
  });
  await openChat(first.id);
  await openChat(queued.sessionId);
  await until(() => evaluate(`${activeThought}?.querySelector('.tool-event-list').hidden
    && !${activeThought}.querySelector('.assistant-thought') && ${activeThought} !== window.streamedThought`),
    'reopened history defaults to one folded entry, including older stored continuations');
  await toggleThought();
  assert.equal(await evaluate(`${activeThought}.querySelector('.assistant-thought-viewport').textContent`), liveReasoning + lastReasoning);
  console.log('One activity control preserves the reading position and recovers stored reasoning');
  console.log('Composer attachments, model menu, status motion and idempotent retry verified');

  await resize(1280, 900);
  if (!(await dockId('sessions'))) await rail('sessions');
  const templateBody = 'Open with a concise plan.';
  await runtime.dispatch('template.save', { id: 'home-fixture', name: 'Home fixture', body: templateBody });
  await until(() => evaluate(`Boolean(${secondaryGroup})`), 'workspace group for a new chat');
  const beforeSend = new Set((await runtime.dispatch('session.list')).map(session => session.id));
  const draftContents = () => evaluate(`({
    text: document.querySelector('.composer textarea')?.value,
    attachments: [...document.querySelectorAll('.composer-attachment .attachment-name')].map(chip => chip.textContent),
  })`);
  await openHome(primaryGroup);
  await fillComposer('Primary workspace draft');
  await openChat();
  assert.notEqual((await draftContents()).text, 'Primary workspace draft');
  await evaluate(`${treeRow}.querySelector('.tree-more').click()`);
  assert.equal(await evaluate(`Boolean(document.querySelector('[role=menuitem][aria-label="New child chat"]'))`), false);
  await openHome(primaryGroup);
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), workspace.id);
  assert.equal((await draftContents()).text, 'Primary workspace draft');
  await fillComposer('Updated in the workspace home');
  await openHome(primaryGroup);
  assert.equal((await draftContents()).text, 'Updated in the workspace home');
  await openHome(secondaryGroup);
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), otherWorkspace.id);
  await evaluate('document.querySelector(".session-template-button").click()');
  await until(() => evaluate(`Boolean(document.querySelector('.template-picker:modal [data-template-id="home-fixture"]'))`),
    'chat home opens a modal template picker');
  await evaluate(`document.querySelector('[data-template-id="home-fixture"]').click()`);
  await fillComposer(homeInput);
  const homeAttachments = ['home-image.png', 'home-notes.txt'];
  const homePaths = homeAttachments.map(name => join(otherWorkspace.path, name));
  copyFileSync(join(home, 'fixture.png'), homePaths[0]);
  writeFileSync(homePaths[1], 'Notes for the home draft');
  await evaluate('document.querySelector(".composer-attach").click()');
  await evaluate(`document.querySelector('[role=menuitem][aria-label="Reference files"]').click()`);
  await until(() => evaluate(`Boolean(${pickerRow(homeAttachments[1])})`), 'home picker lists files from the selected workspace');
  for (const name of homeAttachments) {
    await evaluate(`${pickerRow(name)}.dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true }))`);
  }
  await evaluate(`${pickerAccept}.click()`);
  await until(async () => (await draftContents()).attachments.join() === homeAttachments.join(), 'home drafts include the image and text paths');
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('.composer-attachment')].map(chip => chip.dataset.hint)`),
    homePaths.map(path => realpathSync(path)));
  const homeDraft = { text: homeInput, attachments: homeAttachments };
  assert.equal((await runtime.dispatch('session.list')).length, beforeSend.size);
  await shot('chat-home-workspace');
  await evaluate(`(() => {
    const fetchAction = window.fetch.bind(window);
    window.fetch = (url, options) => {
      const message = url === '/api/action' && options?.body ? JSON.parse(options.body) : undefined;
      if (message?.action !== 'message.send' || message.args.text !== ${JSON.stringify(homeInput)}) return fetchAction(url, options);
      window.fetch = fetchAction;
      window.failedHomeRequest = message.args.requestId;
      window.homeReferencePayload = message.args.references;
      return Promise.reject(new TypeError('Fixture request interrupted'));
    };
    document.querySelector('.session-home .composer-primary').click();
  })()`);
  await until(() => evaluate('document.querySelector(".session-home .composer-primary").dataset.action === "retry"'), 'failed homepage send keeps its retry');
  const failedHomeRequest = await evaluate('window.failedHomeRequest');
  assert.deepEqual(await evaluate('window.homeReferencePayload'), homeAttachments.map((name, index) =>
    ({ kind: 'file', workspaceId: otherWorkspace.id, name, path: realpathSync(homePaths[index]) })));
  assert.equal((await runtime.dispatch('session.list')).length, beforeSend.size);
  await openHome(defaultGroup);
  assert.deepEqual(await draftContents(), { text: '', attachments: [] });
  await fillComposer('Default workspace draft');
  await choose('document.querySelector(".session-workspace-select")', otherWorkspace.id);
  assert.deepEqual(await draftContents(), homeDraft);
  await call('Page.reload', {});
  await until(() => evaluate('document.querySelector(".session-home .composer-primary")?.dataset.action === "retry"'), 'home draft still has its retry after reload');
  assert.deepEqual(await draftContents(), homeDraft);
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), otherWorkspace.id);
  await evaluate('document.querySelector(".session-home .composer-primary").click()');
  await until(() => evaluate(`${chatLabel} === ${JSON.stringify(homeTitle)} && !document.querySelector(".session-home")`),
    'sending creates the session and the independent summary updates its header');
  const createdHome = (await runtime.dispatch('session.list')).find(session => !beforeSend.has(session.id));
  assert.equal(createdHome.workspaceId, otherWorkspace.id);
  assert.equal(createdHome.systemPrompt, templateBody);
  await until(async () => (await runtime.dispatch('session.show', { id: createdHome.id })).turns.at(-1)?.status === 'complete',
    'the Agent finishes on the new chat');
  const sent = await runtime.dispatch('session.show', { id: createdHome.id });
  assert.equal(sent.turns[0].input.requestId, failedHomeRequest);
  assert.equal(sent.turns[0].input.text, homeInput);
  assert.deepEqual(sent.turns[0].input.references.map(ref => ref.path), homePaths.map(path => realpathSync(path)));
  assert.doesNotMatch(sent.turns[0].input.prompt, /Notes for the home draft/);
  assert.deepEqual(sent.resources, []);
  assert.deepEqual(await evaluate(`(() => {
    const row = document.querySelector('.user-row');
    const attachments = row.querySelector('.user-attachments');
    const bubble = row.querySelector('.user-bubble');
    const actions = row.querySelector('.user-actions');
    return [[...attachments.querySelectorAll('.conversation-attachment')].map(link => link.textContent),
      attachments.getBoundingClientRect().bottom <= bubble.getBoundingClientRect().top,
      bubble.getBoundingClientRect().bottom <= actions.getBoundingClientRect().top];
  })()`), [homeAttachments, true, true]);
  await shot('conversation-attachments');
  assert.equal((await runtime.dispatch('session.list')).length, beforeSend.size + 1);
  await openHome(secondaryGroup);
  assert.deepEqual(await draftContents(), { text: '', attachments: [] });
  await openHome(defaultGroup);
  assert.deepEqual(await draftContents(), { text: 'Default workspace draft', attachments: [] });
  console.log('Workspace homes keep separate text, image and file drafts across switching, failure and reload, and only send creates an Agent chat');

  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=Settings]');
  await setting('Model providers');
  await management('.management-controls button[aria-label="Add custom provider"]');
  await until(() => evaluate('Boolean(document.querySelector(".provider-form:modal .provider-model-edit-row"))'), 'open custom model fields');
  await evaluate(`(() => {
    const form = document.querySelector('.provider-form form');
    form.querySelector('input[type=text]').value = 'Team model fixture';
    form.querySelector('select').value = 'openai-chat';
    form.querySelector('input[type=url]').value = ${JSON.stringify(fixture + '/v1')};
    const add = form.querySelector('button[aria-label="Add model"]');
    add.click();
    add.click();
    const rows = form.querySelectorAll('.provider-model-edit-row');
    for (const [index, id, levels] of [[0, 'team-review', ' careful, Deep-Review, '],
      [1, 'team-speed', 'quick,long'], [2, 'team-default', '']]) {
      rows[index].querySelector('input').value = id;
      rows[index].querySelector('input[name=levels]').value = levels;
    }
  })()`);
  await shot('provider-custom-models');
  await evaluate('document.querySelector(".provider-form form").requestSubmit()');
  const customProvider = () => runtime.snapshot().providers.find(provider => provider.name === 'Team model fixture');
  await until(async () => customProvider()?.manualModels.length === 3 && await evaluate('Boolean(document.querySelector(".management-provider"))'),
    'save the custom provider with three models');
  await management('.management-controls button[aria-label="Edit models"]');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('.provider-model-edit-row input[name=levels]'), field => field.value)`),
    ['careful, Deep-Review', 'quick, long', '']);
  await evaluate(`(() => {
    const form = document.querySelector('.provider-form form');
    form.querySelectorAll('.provider-model-edit-row input[name=levels]')[1].value = 'fast-lane, extended';
    form.requestSubmit();
  })()`);
  await until(async () => customProvider()?.manualModels[1]?.thinking.levels?.[0] === 'fast-lane'
    && await evaluate('!document.querySelector(".provider-form[open]")'), 'edit only the second model’s levels');
  await management('.provider-selection .provider-use');
  await until(() => runtime.snapshot().activeProviderId === customProvider().id, 'activate the custom provider');
  await closeManagement();
  await until(() => evaluate(`${modelLabel} === 'team-review' && document.querySelector('.composer-thinking').textContent === 'careful'`),
    'the first configured model and level appear in the composer');
  const showEffort = () => evaluate(`document.querySelector('.composer-thinking').click()`);
  const effortLabels = () => evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.textContent)`);
  await showEffort();
  assert.deepEqual(await effortLabels(), ['careful', 'Deep-Review']);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('Deep-Review'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'Deep-Review'`), 'choose an arbitrary custom level');
  await showModels();
  await chooseModel('team-speed');
  await until(() => evaluate(`${modelLabel} === 'team-speed' && document.querySelector('.composer-thinking').textContent === 'fast-lane'`),
    'switching models selects its first configured level');
  await showEffort();
  assert.deepEqual(await effortLabels(), ['fast-lane', 'extended']);
  await showModels();
  await chooseModel('team-default');
  await until(() => evaluate(`${modelLabel} === 'team-default' && document.querySelector('.composer-thinking').disabled
    && document.querySelector('.composer-thinking').textContent === 'default'`), 'a model without levels uses only default');
  console.log('Custom provider model IDs and levels can be created, edited, and selected independently');

  const outdated = await runtime.dispatch('provider.set', { presetId: 'deepseek', url: fixture + '/v1' });
  await runtime.dispatch('provider.use', { id: outdated.id });
  const errorChat = await runtime.dispatch('session.new', { name: 'Outdated model catalog' });
  await openChat(errorChat.id);
  await until(() => evaluate(`${modelLabel} === 'deepseek-flash'`), 'the built-in default model is shown');
  const sendFromComposer = async input => {
    await fillComposer(input);
    await evaluate('document.querySelector(".composer-primary").click()');
  };
  const diagnostic = turnId => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(
    (turnId ? '.turn[data-turn="' + turnId + '"] ' : '') + '.turn-actions .turn-diagnostic[data-level=error] .turn-diagnostic-text',
  )})).at(-1)?.textContent ?? ''`);
  await sendFromComposer(rejectedModelInput);
  await until(async () => (await diagnostic()).includes(rejectedModelMessage),
    'the conversation shows the model rejection from the HTTP response');
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.textContent)`),
    ['default', 'none', 'low', 'high', 'max']);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('max'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'max'`), 'the catalog effort is selected');
  await sendFromComposer(rejectedEffortInput);
  await until(async () => (await diagnostic()).includes(rejectedEffortMessage),
    'the conversation shows the thinking rejection from the streaming response');
  const failedChat = await runtime.dispatch('session.show', { id: errorChat.id });
  assert.doesNotMatch(JSON.stringify(failedChat), /has been removed|is unsupported/u);
  const failedTurnId = failedChat.turns.at(-1).id;
  assert.match(await diagnostic(failedChat.turns[0].id), new RegExp(rejectedModelMessage, 'u'));
  assert.match(await diagnostic(failedTurnId), new RegExp(rejectedEffortMessage, 'u'));
  const retryButton = 'button[aria-label="Resume generation"]';
  const inlineRetry = `.turn[data-turn="${failedTurnId}"] .turn-actions ${retryButton}.message-action`;
  const retry = `document.querySelector(${JSON.stringify(inlineRetry)})`;
  await call('Page.reload', {});
  await until(() => evaluate('Boolean(document.querySelector("#activity [data-rail-view=sessions]"))'), 'the reloaded workbench is ready');
  await openChat(errorChat.id);
  await until(() => evaluate(`Boolean(${retry}?.querySelector('.icon'))`), 'the failed turn keeps its inline retry after reload');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(retryButton)}).length`), 1);
  assert.equal(await evaluate(`${retry}.textContent`), '');
  assert.equal(await evaluate(`${retry}.hasAttribute('data-hint')`), false);
  assert.equal(await diagnostic(failedTurnId), 'Turn failed', 'a reopened turn retains its outcome without the provider message');
  assert.doesNotMatch(await evaluate('document.querySelector(".messages").innerText'), /has been removed|is unsupported/u);
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('max'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'max'`), 'the rejected effort is selected again');
  await evaluate(`${retry}.click()`);
  await until(async () => (await diagnostic(failedTurnId)).includes(rejectedEffortMessage), 'a failed retry shows its error in the original turn');
  assert.equal(await evaluate(`${retry}.nextElementSibling?.classList.contains('turn-diagnostics')`), true);
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('default'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'default'`), 'a valid reasoning level is selected');
  await evaluate(`${retry}.click()`);
  await until(async () => {
    const chat = await runtime.dispatch('session.show', { id: errorChat.id });
    return chat.turns.length === 2 && chat.turns.at(-1).id === failedTurnId && chat.turns.at(-1).status === 'complete';
  }, 'resuming succeeds in the same turn');
  await until(async () => !(await diagnostic(failedTurnId))
    && await evaluate(`!document.querySelector(${JSON.stringify(retryButton)})`),
  'the completed turn clears both the inline retry and its diagnostic');
  assert.equal(modelDirectoryLookups, 0);
  await sendFromComposer(groupedToolInput);
  await until(() => evaluate(`${activityButton}?.textContent.includes('3 actions')
    && document.querySelector('.turn:last-child .response')?.textContent === 'Fixture complete'`),
    'one compact entry spans multiple requests in a turn');
  await openActivity();
  assert.ok(await evaluate(`(() => {
    const turn = document.querySelector('.turn:last-child');
    const lists = turn.querySelectorAll('.tool-event-list');
    return lists.length === 1 && !lists[0].querySelector('[aria-expanded]')
      && [...lists[0].children].map(el => el.dataset.call ?? el.className).join('/') === 'group-1/group-2/assistant-thought/group-3';
  })()`), 'reasoning and actions remain in chronological order without subgroups');
  await sendFromComposer(missingFileInput);
  await until(async () => {
    const chat = await runtime.dispatch('session.show', { id: errorChat.id });
    const last = chat.turns.at(-1);
    return last.input.text === missingFileInput && last.status === 'complete';
  }, 'the file tool failure is saved in the completed turn');
  const fileTurn = (await runtime.dispatch('session.show', { id: errorChat.id })).turns.at(-1);
  const fileTool = fileTurn.steps[0].tools[0];
  assert.equal(fileTool.result.ok, false);
  await openChat(first.id);
  await openChat(errorChat.id);
  const failedTool = `.turn[data-turn="${fileTurn.id}"] .toolrow[data-call="${fileTool.id}"][data-state="failed"]`;
  await until(() => evaluate(`${activityButton}?.closest('.turn-activity').hasAttribute('data-issues')`),
    'the folded summary calls attention to unsuccessful actions');
  await openActivity();
  assert.ok(await evaluate(`Boolean(document.querySelector(${JSON.stringify(failedTool)}))`));
  await evaluate(`document.querySelector(${JSON.stringify(failedTool + ' .tool-disclosure')}).click()`);
  assert.ok(await evaluate(`Boolean(document.querySelector(${JSON.stringify(failedTool + ' .tool-error')})?.textContent.trim())`));
  assert.equal(await diagnostic(fileTurn.id), '', 'the failed tool does not mark the completed turn as failed');
  await sendFromComposer(automaticRetryInput);
  const automaticRetryNotice = '.messages .turn:last-child .turn-actions .turn-diagnostic[data-level=info]';
  await until(() => Boolean(finishAutomaticRetry) && evaluate(`Boolean(document.querySelector(${JSON.stringify(automaticRetryNotice)}))`),
    'automatic retry shows its progress in the running turn');
  finishAutomaticRetry();
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(automaticRetryNotice)})`), 'automatic retry clears its progress on recovery');
  assert.equal(automaticRetryAttempts, 2);
  console.log('Local provider catalog, live model errors, a clean transcript on reopen, and same-turn recovery verified');

  const cliChat = await runtime.dispatch('session.new', { name: 'CLI diagnostics', workspace: workspace.id });
  const cliEnv = { ...process.env, MOKREW_DATA_DIR: data, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '', MOKREW_CLI_CONTEXT: 'diagnostics' };
  const execute = promisify(execFile);
  const cli = async (exit, ...args) => {
    const result = await execute(process.execPath, ['dist/tree/cli.js', ...args, '--json'], { env: cliEnv, timeout: 15_000 })
      .catch(error => { assert.equal(error.code, exit, error.stderr); return error });
    assert.equal(result.code ?? 0, exit);
    return JSON.parse(result.stdout);
  };
  await cli(0, 'workspace', 'use', workspace.id);
  await cli(0, 'session', 'use', cliChat.id);
  await cli(0, 'message', rejectedModelInput);
  const cliFailure = await cli(1, 'message', 'send');
  assert.match(cliFailure.diagnostic.message, new RegExp(rejectedModelMessage));
  assert.doesNotMatch(JSON.stringify(await cli(0, 'session', 'content')), /has been removed/u);
  const alternate = outdated.models.find(item => item.id !== 'deepseek-flash');
  assert.ok(alternate, 'the fixture provider offers a second model');
  await cli(0, 'session', 'model', 'use', alternate.id);
  assert.equal((await cli(0, 'session', 'retry')).turnId, cliFailure.turnId);
  assert.equal((await runtime.dispatch('session.show', { id: cliChat.id })).turns[0].model.modelId, alternate.id);

  const tuiChat = await runtime.dispatch('session.new', { name: 'TUI diagnostics', workspace: workspace.id });
  const preferences = join(runtime.store.paths.tui, encodeURIComponent(runtime.snapshot().tree) + '.json');
  mkdirSync(runtime.store.paths.tui, { recursive: true });
  writeFileSync(preferences, JSON.stringify({ page: 'conversation', session: tuiChat.id, workspace: workspace.id, lang: 'zh-CN' }));
  const launchTui = () => {
    screen?.dispose();
    tui = pty(process.execPath, ['dist/tree/cli.js', 'tui'], { cols: 130, rows: 25, name: 'xterm-256color', env: cliEnv });
    screen = tuiScreen(tui, 130, 25);
  };
  const exitTui = async () => {
    const completed = new Promise(resolve => tui.onExit(resolve));
    tui.write(':quit\r');
    const result = await Promise.race([completed, sleep(3000).then(() => { throw new Error('Diagnostic TUI did not exit') })]);
    assert.equal(result.exitCode, 0);
    tui = undefined;
  };
  launchTui();
  await screen.wait(value => value.includes(tuiChat.name), 'TUI diagnostic chat is open');
  await runtime.dispatch('message.send', { session: tuiChat.id, text: rejectedModelInput });
  await screen.wait(value => value.includes(rejectedModelMessage), 'TUI shows the live provider diagnostic');
  await exitTui();
  launchTui();
  await screen.wait(value => /Resume generation|继续生成/u.test(value), 'TUI can retry after reopening');
  assert.doesNotMatch(screen.text(), /has been removed/u);
  await exitTui();
  console.log('CLI and TUI verified live diagnostics, clean transcripts and retry state');

  if (!(await dockId('skills'))) await rail('skills');
  const skillDisclosure = '[...document.querySelectorAll(".skill-entry")].find(item => item.querySelector(".skill-entry-name")?.textContent === "Web reference fixture")?.querySelector(".skill-entry-disclosure")';
  await until(() => evaluate(`Boolean(${skillDisclosure})`), 'the skills library opens');
  await evaluate(`if (${skillDisclosure}.getAttribute('aria-expanded') === 'false') ${skillDisclosure}.click()`);
  const skillFile = join(browserSkill, 'outside-edit.md');
  writeFileSync(skillFile, 'Added outside Mokrew');
  await until(() => evaluate('Boolean(document.querySelector("[data-skill-file=\\\"outside-edit.md\\\"]"))'),
    'external skill package changes refresh an expanded branch');
  assert.equal(await evaluate(`${skillDisclosure}.getAttribute('aria-expanded')`), 'true');
  rmSync(skillFile);
  await until(() => evaluate('!document.querySelector("[data-skill-file=\\\"outside-edit.md\\\"]")'),
    'the skill library reflects an external deletion');
  await rail('skills');

  const customPrompt = await runtime.dispatch('template.save', {
    id: 'surface-prompt', name: 'Surface: prompt', language: 'en', body: 'Follow the surface prompt.',
  });
  await runtime.dispatch('template.save', {
    id: customPrompt.id, language: 'zh-CN', body: '按此模板执行。',
  });
  assert.equal(customPrompt.directoryName, 'Surface- prompt');
  await rail('templates');
  const bundledPrompt = 'document.querySelector(\'[data-prompt-id="mokrew-default"] [title="PROMPT.zh-CN.md"]\')';
  const customDirectory = 'document.querySelector(\'[data-prompt-id="surface-prompt"]\')';
  await until(() => evaluate(`Boolean(${bundledPrompt})`), 'system prompt sidebar lists the built-in language files');
  await until(() => evaluate(`${customDirectory}?.querySelectorAll('.prompt-versions li').length === 2`),
    'the sidebar lists both custom language files');
  assert.equal(await evaluate(`${bundledPrompt}.closest('.prompt-entry').querySelector('.prompt-directory-name').textContent`), 'default');
  assert.equal(await evaluate(`${customDirectory}.querySelector('.prompt-directory-name').textContent`), customPrompt.directoryName);
  assert.ok(await evaluate(`(() => {
    const bounds = Array.from(${customDirectory}.querySelectorAll('.prompt-language-row'), row => row.getBoundingClientRect());
    return bounds.length === 2 && bounds[0].height > 0 && bounds[1].height > 0 && bounds[1].top >= bounds[0].bottom;
  })()`));
  assert.ok(await evaluate(`Array.from(${customDirectory}.querySelectorAll('.prompt-language-name, .prompt-language-detail'),
    text => text.scrollWidth <= text.clientWidth).every(Boolean)`));
  await shot('system-prompt-library');
  const togglePromptDirectory = () => evaluate(`${customDirectory}.querySelector('.prompt-directory-toggle').click()`);
  const isPromptDirectoryFolded = () => evaluate(`${customDirectory}.querySelector('.prompt-directory-toggle').getAttribute('aria-expanded') === 'false'
    && ${customDirectory}.querySelector('.prompt-versions').hidden`);
  const searchPrompts = term => evaluate(`(() => {
    const search = document.querySelector('.prompt-toolbar input[type=search]');
    search.value = ${JSON.stringify(term)};
    search.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  const matchingFiles = () => evaluate(`Array.from(${customDirectory}.querySelectorAll('.prompt-language-row'), row => row.title)`);
  await togglePromptDirectory();
  assert.ok(await isPromptDirectoryFolded());
  const promptLanguageFile = join(dirname(customPrompt.path), 'PROMPT.fr.md');
  writeFileSync(promptLanguageFile, 'Un exemple écrit en dehors de Mokrew.');
  await until(async () => (await matchingFiles()).includes('PROMPT.fr.md'), 'external language files update the prompt library');
  assert.ok(await isPromptDirectoryFolded());
  rmSync(promptLanguageFile);
  await until(async () => !(await matchingFiles()).includes('PROMPT.fr.md'), 'external deletion updates prompt variants');
  await searchPrompts('PROMPT.ZH-CN.MD');
  assert.equal(await isPromptDirectoryFolded(), false);
  assert.deepEqual(await matchingFiles(), ['PROMPT.zh-CN.md']);
  const chineseLabel = await evaluate(`${customDirectory}.querySelector('.prompt-language-name').textContent`);
  await searchPrompts('Surface ' + chineseLabel);
  assert.deepEqual(await matchingFiles(), ['PROMPT.zh-CN.md']);
  await searchPrompts(customPrompt.directoryName);
  assert.equal(await evaluate("document.querySelectorAll('.prompt-entry').length"), 1);
  assert.deepEqual(await matchingFiles(), ['PROMPT.en.md', 'PROMPT.zh-CN.md']);
  await searchPrompts('no-such-prompt');
  assert.equal(await evaluate("document.querySelectorAll('.prompt-entry').length"), 0);
  assert.ok(await evaluate("Boolean(document.querySelector('.prompt-panel [role=status]')?.textContent)"));
  await searchPrompts('');
  assert.ok(await isPromptDirectoryFolded());
  await togglePromptDirectory();
  const attachedEditor = text => `monaco.editor.getEditors().find(editor => editor.getDomNode()?.isConnected
    && editor.getValue().includes(${JSON.stringify(text)}))`;
  const bundledEditor = attachedEditor('你是墨伴的任务执行者');
  await evaluate(`${bundledPrompt}.click()`);
  await until(() => evaluate(`Boolean(${bundledEditor}?.getOption(monaco.editor.EditorOption.readOnly))`),
    'built-in prompt opens as a read-only Markdown file');
  await evaluate(`${bundledEditor}.getDomNode().closest('.editor-pane').querySelector('.prompt-variables-button').click()`);
  await until(() => evaluate(`Array.from(document.querySelectorAll('.prompt-variable-list dt code'), entry => entry.textContent)
    .includes('{{ workspace.defaultCwd }}')`), 'prompt editor shows the variable catalogue for a read-only template');
  await evaluate("document.querySelector('.prompt-variable-heading button').click()");
  const customPromptButton = 'document.querySelector(\'[data-prompt-id="surface-prompt"] [title="PROMPT.en.md"]\')';
  if (await evaluate(`Boolean(document.querySelector('#activity [data-rail-view="templates"][aria-pressed="false"]'))`)) {
    await rail('templates');
  }
  await until(() => evaluate(`Boolean(${customPromptButton})`), 'system prompt sidebar lists the custom prompt');
  await evaluate(`${customPromptButton}.click()`);
  const customEditor = attachedEditor('Follow the surface prompt.');
  await until(() => evaluate(`${customEditor}?.getOption(monaco.editor.EditorOption.readOnly) === false`),
    'custom language file opens in the editable Markdown editor');
  await evaluate(`${customEditor}.getDomNode().closest('.editor-pane').querySelector('.prompt-variables-button').click()`);
  await until(() => evaluate(`document.querySelector('.prompt-variable-syntax')?.textContent.includes('{{#if workspace.virtual}}')`),
    'custom prompt editor shows the conditional syntax');
  await evaluate("document.querySelector('.prompt-variable-heading button').click()");
  await evaluate(`${customEditor}.setValue('Follow the surface prompt. Edited in the workbench.');`);
  await evaluate(`${customEditor}.getDomNode().closest('.editor-pane').querySelector('.editor-tools button:last-child').click()`);
  await until(() => readFileSync(customPrompt.path, 'utf8').includes('Edited in the workbench.'), 'custom prompt saves to its language file');
  console.log('System prompt library searches and folds directory rows, opens read-only bundled files, and saves custom language files');

  const riskFolder = join(home, 'approval-fixture-directory');
  mkdirSync(riskFolder);
  const riskChat = await runtime.dispatch('session.new', { name: 'Terminal approval fixture', workspace: workspace.id, permissionMode: 'full' });
  await openChat(riskChat.id);
  const riskRequest = await runtime.dispatch('message.send', { session: riskChat.id, text: riskFixture });
  const riskCard = 'document.querySelector("[data-approval-card]:not([hidden])")';
  await until(() => evaluate(`Boolean(${riskCard})`), 'full mode displays the high-risk terminal approval');
  const pendingRisk = () => runtime.sessions.status(riskRequest.requestId).turn.steps
    .flatMap(step => step.tools ?? []).find(tool => tool.state === 'permission')?.authorization?.id;
  const originalRisk = pendingRisk();
  assert.ok(originalRisk);
  await openChat(first.id);
  await until(() => evaluate(`!${riskCard} && document.querySelector('.composer textarea')?.disabled === false`),
    'an outstanding terminal review does not block another chat');
  assert.ok(await evaluate(`Boolean(${selectorFor('session', riskChat.id)}.querySelector('.tree-approval'))`));
  await openChat(riskChat.id);
  await until(() => evaluate(`Boolean(${riskCard}) && document.querySelector('.composer textarea').disabled`),
    'returning to the original conversation restores the one-time review');
  assert.equal(pendingRisk(), originalRisk);
  assert.ok(existsSync(riskFolder));
  assert.match(await evaluate(`${riskCard}.querySelector('.session-approval-title').textContent`), /允许运行这条命令|Allow this command/u);
  assert.match(await evaluate(`${riskCard}.querySelector('[data-approval-allow]').getAttribute('aria-label')`), /仅允许本次|Allow once/u);
  assert.ok(await evaluate(`${riskCard}.querySelector('.session-approval-command').textContent === ${JSON.stringify(riskCommand)}
    && ${riskCard}.querySelector('.session-approval-environment').textContent.includes(${JSON.stringify(home)})
    && ${riskCard}.querySelector('.session-approval-reason').textContent.trim()
    && !${riskCard}.querySelector('.session-approval-range, input')
    && ${riskCard}.closest('.session').querySelector('.composer').hidden`));
  await shot('conversation-command-approval');
  await evaluate(`${riskCard}.querySelector('[data-approval-allow]').click()`);
  const riskResult = await runtime.dispatch('message.wait', { requestId: riskRequest.requestId });
  assert.equal(riskResult.receipt.state, 'complete');
  assert.equal(existsSync(riskFolder), false);
  console.log('Full mode displays a one-time terminal approval and executes the command after confirmation');

  const other = await fetch(root + '/json/new?about%3Ablank', { method: 'PUT' }).then(result => result.json());
  await externalTool('window', { connectionId, action: 'close', windowId: opened.windowId });
  await runtime.dispatch('browser.external.disconnect', { browser: connectionId });
  const remaining = await fetch(root + '/json/list').then(result => result.json());
  assert.ok(remaining.some(page => page.id === target.id));
  assert.ok(remaining.some(page => page.id === other.id));
  console.log('Closing an owned external window and disconnecting preserves unrelated Chrome tabs');
} catch (error) {
  console.error(error);
  process.exitCode = 1;
} finally {
  continueComposerReply?.();
  finishComposerReply?.();
  finishAutomaticRetry?.();
  if (site) { site.close(); site.closeAllConnections() }
  screen?.dispose();
  tui?.kill();
  wire?.close();
  if (child && child.exitCode === null && child.signalCode === null) {
    const exited = once(child, 'exit');
    child.kill();
    await Promise.race([exited, sleep(2500)]);
    if (child.exitCode === null && child.signalCode === null) {
      child.kill('SIGKILL');
      await exited;
    }
  }
  await host.close();
  rmSync(home, { recursive: true, force: true });
}

async function until(check, label) {
  const deadline = Date.now() + 8000;
  let failure;
  while (Date.now() < deadline) {
    try { if (await check()) return } catch (error) { failure = error }
    await sleep(60);
  }
  throw new Error(label + ' was not observed', { cause: failure });
}
