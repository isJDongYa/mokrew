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
import { execFile } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { promisify } from 'node:util';
import { windowsGitRoots } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/windows-git.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

const run = promisify(execFile);

async function isolated(t) {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-platform-tools-')));
  const project = join(root, '工具 工作区');
  mkdirSync(project);
  const saved = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
  let runtime;
  t.after(async () => {
    try { await runtime?.close() }
    finally {
      if (saved === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
      else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = saved;
      rmSync(root, { recursive: true, force: true, maxRetries: 5 });
    }
  });
  runtime = new RunningTree(join(root, 'runtime'));
  const workspace = await runtime.dispatch('workspace.add', { path: project });
  async function invoke(name, input) {
    let result = await runtime.dispatch('tool.invoke', { name, input, workspace: workspace.id });
    if (result.detailResource) result = JSON.parse(runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok, true, result.text);
    return result;
  }
  return { root, project, invoke };
}

test('Windows Git detection recognizes the current user installation', () => {
  assert.deepEqual(windowsGitRoots({
    ProgramFiles: 'C:\\Program Files', ProgramW6432: 'C:\\Program Files',
    'ProgramFiles(x86)': 'C:\\Program Files (x86)', LOCALAPPDATA: 'D:\\用户 资料\\Local',
  }), ['C:\\Program Files\\Git', 'C:\\Program Files (x86)\\Git', 'D:\\用户 资料\\Local\\Programs\\Git']);
  assert.deepEqual(windowsGitRoots({ LOCALAPPDATA: 'relative' }), []);
});

test('file paths and four native document tool flows work in a Unicode workspace', async t => {
  const { project, invoke } = await isolated(t);
  const text = '本机 文本.txt';
  await invoke('file_write', { path: text, mode: 'create', content: '第一行\r\n第二行\r\n' });
  const first = await invoke('file_read', { path: text, lines: 1 });
  assert.match(first.text, /第一行/u);
  assert.ok(first.page.nextCursor);
  assert.match((await invoke('file_read', { path: text, cursor: first.page.nextCursor })).text, /第二行/u);
  await invoke('file_move', { path: text, to: '已移动 文件.txt' });
  assert.equal(existsSync(join(project, text)), false);
  const image = '本机 图片.png';
  writeFileSync(join(project, image), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jAFkAAAAASUVORK5CYII=', 'base64'));
  assert.equal((await invoke('image_view', { path: image })).value.mime, 'image/png');

  const commands = {
    docx: { kind: 'word.insertParagraph', text: 'Portable paragraph' },
    pptx: { kind: 'presentation.addSlide', name: 'Portable slide' },
    pdf: { kind: 'pdf.duplicatePage', pageNumber: 1, position: 2 },
  };
  for (const format of ['docx', 'xlsx', 'pptx', 'pdf']) {
    const path = '输入 文件.' + format;
    await invoke('document_create', { path });
    const { value: original } = await invoke('document_open', { path });
    const { value: before } = await invoke('document_read', { id: original.id });
    const sheet = before.content.xlsx?.items[0]?.id;
    const command = commands[format] ?? { kind: 'sheet.setCell', sheet, cell: 'A1', value: 'Portable cell' };
    const edit = { id: original.id, revision: before.document.revision, command };
    if (format === 'pptx') {
      await assert.rejects(invoke('document_edit',edit), /只读模式/);
      edit.enterEdit = true;
    }
    await invoke('document_edit', edit);
    const output = '保存 文件.' + format;
    await invoke('document_save', { id: original.id, path: output });
    const { value: saved } = await invoke('document_open', { path: output });
    if (format === 'pdf') {
      assert.ok((await invoke('document_render', { id: saved.id, page: 2 })).resources.length);
      assert.ok((await invoke('document_render', { path: output, page: 2 })).resources.length);
    } else {
      const selector = format === 'xlsx' ? { xlsx: { scope: 'cell', sheetId: sheet, cell: 'A1' } } : {};
      const result = await invoke('document_read', { id: saved.id, ...selector });
      assert.match(JSON.stringify(result.value), /Portable (paragraph|cell|slide)/u);
      const onDisk = await invoke('document_read', { path: output, ...selector });
      assert.match(JSON.stringify(onDisk.value), /Portable (paragraph|cell|slide)/u);
    }
  }
});

test('Linux file_delete uses the GIO trash and preserves files when GIO cannot start',
  { skip: process.platform !== 'linux' }, async t => {
    const { root, project, invoke } = await isolated(t);
    const path = '回收 文件.txt';
    const source = join(project, path);
    const previous = { XDG_DATA_HOME: process.env.XDG_DATA_HOME, PATH: process.env.PATH };
    process.env.XDG_DATA_HOME = join(root, 'xdg');
    try {
      writeFileSync(source, 'recoverable');
      await invoke('file_delete', { path });
      assert.equal(existsSync(source), false);
      const trashed = join(process.env.XDG_DATA_HOME, 'Trash', 'files', path);
      assert.equal(readFileSync(trashed, 'utf8'), 'recoverable');
      renameSync(trashed, source);

      process.env.PATH = join(root, 'unavailable-programs');
      await assert.rejects(invoke('file_delete', { path }), /无法移到系统垃圾桶/u);
      assert.equal(readFileSync(source, 'utf8'), 'recoverable');
    } finally {
      for (const [key, value] of Object.entries(previous)) {
        if (value === undefined) delete process.env[key]; else process.env[key] = value;
      }
    }
  });

test('Windows file_delete moves an item into the actual Recycle Bin', { skip: process.platform !== 'win32' }, async t => {
  const { root, project, invoke } = await isolated(t);
  // Use the unique temporary directory name and contents to identify our item.
  // Windows may expand an 8.3 TEMP path when reporting the deleted-from folder.
  const path = basename(root);
  const source = join(project, path);
  const marker = 'recoverable-' + path;
  writeFileSync(source, marker);
  await invoke('file_delete', { path });
  assert.equal(existsSync(source), false);
  const powershell = join(process.env.SystemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  const restore = String.raw`
    $ErrorActionPreference = 'Stop'
    $bin = (New-Object -ComObject Shell.Application).NameSpace(10)
    $deadline = [DateTime]::UtcNow.AddSeconds(5)
    do {
      $item = $bin.Items() | Where-Object { $_.Name -eq $env:MOKREW_TEST_TRASH_NAME } | Select-Object -First 1
      if ($item) { break }
      Start-Sleep -Milliseconds 100
    } while ([DateTime]::UtcNow -lt $deadline)
    if (!$item) { throw 'Test item is missing from the Recycle Bin' }
    $value = [IO.File]::ReadAllText($item.Path)
    if ($value -cne $env:MOKREW_TEST_TRASH_MARKER) { throw 'Incorrect recycled file' }
    [Console]::Write($value)
    $item.InvokeVerb('undelete')
  `;
  const { stdout } = await run(powershell, ['-NoProfile', '-NonInteractive', '-Sta', '-EncodedCommand',
    Buffer.from(restore, 'utf16le').toString('base64')], {
    env: { ...process.env, MOKREW_TEST_TRASH_NAME: path, MOKREW_TEST_TRASH_MARKER: marker }, windowsHide: true,
  });
  assert.equal(stdout, marker);
  const deadline = Date.now() + 5000;
  while (!existsSync(source) && Date.now() < deadline) await delay(25);
  assert.equal(readFileSync(source, 'utf8'), marker);
});
