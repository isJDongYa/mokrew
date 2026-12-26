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
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { checkWindowHeaders } from './check-window-headers.mjs';
import { checkRailMore } from './check-rail-more.mjs';
import { checkDockLayout } from './check-dock-layout.mjs';
import { installed } from './document-check.mjs';
import { checkTerminal, checkDiagnosticRetry } from './surfaces/terminal.mjs';
import { checkExplorer } from './surfaces/explorer.mjs';
import { checkDocumentWorkspace } from './surfaces/documents.mjs';
import { checkWorkspaceLayout } from './surfaces/layout.mjs';
import { checkConversation } from './surfaces/conversation.mjs';
import { checkProviders } from './surfaces/providers.mjs';
import { checkLibraries } from './surfaces/libraries.mjs';

const { Host } = await installed('tree/dist/transport.js');
const { changeWindowLayout, initialWindowLayout } = await installed('workbench/dist/window-layout.js');
const testSamples = process.env.MOKREW_TEST1_DIR;
if (!testSamples) throw new Error('Set MOKREW_TEST1_DIR to the document sample directory');

const home = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-surfaces-')));
const data = join(home, 'data');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(home, 'mokrew');
const host = await Host.open(data, { port: 0 });
const chrome = process.env.MOKREW_CHROME ?? (
  process.platform === 'darwin' ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' : '/usr/bin/google-chrome');
const profile = join(home, 'browser');
let child;
let wire;
let site;
const replies = { modelDirectoryLookups: 0, automaticRetryAttempts: 0 };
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
  const longSession = await runtime.dispatch('session.new', {
    name: '这是一个较长的会话名称，窄栏中应当只有一行并在末尾显示省略号', workspace: workspace.id,
  });
  for (let i = 2; i <= 19; i++) {
    await runtime.dispatch('session.new', { name: 'Paging fixture ' + i, workspace: workspace.id });
  }
  const specimens = [
    ['sample1.docx', '.office-page', '加粗'], ['sample1.xlsx', '.grid-table td[title="A1"]', '加粗'],
    ['sample1.pptx', '.slide-surface > .slide-shape', '替换文字'],
    ['SamplePDF-500kb-Text-Images-Links-9Pages.pdf', 'canvas.pdf-page', '适应宽度'],
  ];
  for (const [name] of specimens) {
    const source = name === 'sample1.docx'
      ? join(testSamples, '__echoink_document_fixtures__/docx/docx-42-northbank-inspection-reader.docx')
      : join(testSamples, 'files', name);
    copyFileSync(source, join(home, name));
  }
  writeFileSync(join(home, 'fixture.ts'), 'export const fixture = true;\n"ready".toUpperCase();\n'
    + '// Fixture text through the ordinary editor read endpoint.\n'.repeat(500)
    + 'export const lastLine = true;\n');
  const project = { runtime, host, home, data, workspace, otherWorkspace, first, nested };
  await checkTerminal(project, until, defaultId);

  if (!existsSync(chrome)) throw new Error('Chrome not found. Set MOKREW_CHROME for the browser fixture.');
  child = spawn(chrome, ['--headless=new', '--disable-background-networking', '--no-first-run', '--remote-debugging-port=0', '--user-data-dir=' + profile, 'about:blank'], { stdio: 'ignore' });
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
  const target = await until(async () => {
    const pages = await fetch(root + '/json/list').then(result => result.json());
    return pages.find(page => page.type === 'page' && page.webSocketDebuggerUrl);
  }, 'headless Chrome page');
  wire = new WebSocket(target.webSocketDebuggerUrl);
  await once(wire, 'open');
  let serial = 0;
  function call(method, params) {
    const id = ++serial;
    const origin = new Error(method + ' timed out');
    Error.captureStackTrace(origin,call);
    return new Promise((resolve, reject) => {
      const timeout = setTimeout(() => { wire.removeEventListener('message', answer); reject(origin) }, 15000);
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
  await evaluate(`localStorage.setItem(${JSON.stringify(layoutKey)}, '{}');
    localStorage.setItem(${JSON.stringify(layoutKey + '-presets')}, '[{"name":"invalid","layout":{}}]')`);
  await call('Page.reload');
  await until(() => evaluate(`Boolean(JSON.parse(localStorage.getItem(${JSON.stringify(layoutKey)}))?.partition)
    && !localStorage.getItem(${JSON.stringify(layoutKey + '-presets')})`), 'discard invalid layouts and start with default Docks');
  const resized = await checkDockLayout(evaluate, until, call, 2);
  await call('Page.reload');
  await checkDockLayout(evaluate, until, call, undefined, resized);
  await shot('dock-restored');
  await restoreLayout();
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
  await checkRailMore({ evaluate, call, until, shot });
  assert.equal(await dockId('archived'), centerDock);
  assert.equal(await dockId('session'), undefined);
  await rail('session');
  assert.equal(await dockId('archived'), undefined);
  assert.equal(await evaluate('document.querySelector("#activity [data-rail-view=more]").dataset.selected'), 'false');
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
  const longRow = selectorFor('session', longSession.id);
  assert.deepEqual(await evaluate(`(() => {
    const row = ${longRow};
    const label = row.querySelector('.tree-label');
    const text = label.querySelector('span:not(.icon)');
    const style = getComputedStyle(text);
    return [row.closest('.dock').clientWidth <= 240, row.offsetHeight === ${treeRow}.offsetHeight,
      text.scrollWidth > text.clientWidth, style.whiteSpace, style.textOverflow, label.getAttribute('aria-label')];
  })()`), [true, true, true, 'nowrap', 'ellipsis', longSession.name], 'narrow session names keep one row and the full accessible label');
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
  for (const [row, name] of [[longRow, longSession.name], [childRow, nested.name]]) {
    await evaluate(`${row}.querySelector('.tree-more').click()`);
    await evaluate(`document.querySelector('[role="menuitem"][aria-label="复制会话名称"]').click()`);
    assert.equal(await evaluate('navigator.clipboard.readText()'), name, 'copy the full chat name without identifiers');
    assert.equal(await evaluate(chatLabel), first.name, 'copying from the tree keeps the current chat open');
  }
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

  const web = { evaluate, call, until, shot, resize, dockId, rail, management, setting, backManagement, closeManagement,
    openFileTree, moveWindow, openLayouts, restoreLayout, pathPicker, pickerRow, pickerAccept, scrollbarPaint };
  const navigation = { choose, fileScope, searchScope, fileRow, leftDock, centerDock, openChat, openHome,
    primaryGroup, openTextEditor, bounds, treeRow, selectorFor, mockClipboard, secondaryGroup, defaultGroup, chatLabel };
  const markdown = await checkExplorer(web, project, navigation, {
    notes, guide, guidePath, nestedExponent, matrix, bracketedArray, shortFormula, wideFormula, previewCode, svg,
  });
  const rightDock = await checkDocumentWorkspace(web, project, navigation, specimens, markdown.maximizeEditor);
  await checkWorkspaceLayout(web, navigation, rightDock, nested);

  const connectionId = 'chrome';
  const externalTool = (name, input = {}, session = first.id) => runtime.dispatch('tool.invoke', {
    session, name: 'external_browser_' + name, input,
  });
  assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=browser]"))'), false);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=external-browser-tabs]"))'), false);
  await assert.rejects(runtime.dispatch('browser.open', { url: 'about:blank', session: first.id }, undefined, 'web'), /内置浏览器宿主/u);
  let sideEffectsPage;
  const rejectedModelInput = 'Send with an outdated model ID';
  const rejectedEffortInput = 'Send with an outdated thinking effort';
  const missingFileInput = 'Read the missing conversation fixture';
  const automaticRetryInput = 'Send while the provider is temporarily unavailable';
  const groupedToolInput = 'Show consecutive tools and a separate final check.';
  const rejectedModelMessage = 'Model deepseek-flash has been removed from this endpoint.';
  const rejectedEffortMessage = 'The reasoning_effort value max is unsupported for deepseek-flash.';
  site = createServer(async (req, res) => {
    if (req.url === '/v1/models') {
      replies.modelDirectoryLookups += 1;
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
        if (++replies.automaticRetryAttempts === 1) {
          res.writeHead(503, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: { message: 'Temporary model failure' } }));
          return;
        }
        await new Promise(resolve => { replies.finishAutomaticRetry = resolve });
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
        await new Promise(resolve => { replies.continueComposerReply = resolve });
        if (res.destroyed) return;
        res.write('data: ' + JSON.stringify({ choices: [{ delta: { reasoning_content: lastReasoning, content: liveReply }, finish_reason: null }] }) + '\n\n');
        await new Promise(resolve => { replies.finishComposerReply = resolve });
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

  const composer = await checkConversation(web, project, navigation, markdown, {
    page, fixture, previewCode, specimens, hitPrefix, queuedFixture, retryText, liveReasoning,
    lastReasoning, liveReply, homeInput, homeTitle,
  }, replies);
  const outdated = await checkProviders(web, project, openChat, composer, {
    fixture, rejectedModelInput, rejectedModelMessage, rejectedEffortInput, rejectedEffortMessage,
    groupedToolInput, missingFileInput, automaticRetryInput,
  }, replies);
  await checkDiagnosticRetry(project, rejectedModelInput, rejectedModelMessage, outdated);
  await checkLibraries(web, runtime, browserSkill);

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
    && ${riskCard}.closest('.session').querySelector('.composer').hidden
    && ${riskCard}.closest('.session').querySelectorAll('.composer-primary').length === 1
    && ${riskCard}.querySelector('.composer-primary[data-action="stop"]').offsetWidth > 0`));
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
  replies.continueComposerReply?.();
  replies.finishComposerReply?.();
  replies.finishAutomaticRetry?.();
  if (site) { site.close(); site.closeAllConnections() }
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
  const deadline = Date.now() + 16000;
  let failure;
  while (Date.now() < deadline) {
    try {
      const value = await check();
      if (value) return value;
    } catch (error) { failure = error }
    await sleep(60);
  }
  throw new Error(label + ' was not observed', { cause: failure });
}
