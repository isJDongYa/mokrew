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
import { tree } from './document-check.mjs';
// node_modules/.bin/electron scripts/check-xlsx-publication-ui.mjs <case> [--editor]
// Drive installed controls in an isolated renderer. Only the test process
// can open a workspace, submit AST commands and inspect output files.
import { app, BrowserWindow } from 'electron';
import assert from 'node:assert/strict';
import { copyFileSync, cpSync, mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { tmpdir } from 'node:os';
import { pathToFileURL } from 'node:url';
import { sheetDialogStyles } from './xlsx-dialog-styles.mjs';
import { publishedSheetBundle } from './xlsx-sheet-dialog.mjs';
import * as book from './xlsx-publication-cases/book.mjs';
import * as split from './xlsx-publication-cases/split.mjs';
import * as ocr from './xlsx-publication-cases/ocr.mjs';
import * as pictures from './xlsx-publication-cases/pictures.mjs';
import * as compress from './xlsx-publication-cases/compress.mjs';

const cases = { book, split, ocr, pictures, compress };
const key = process.argv[2];
assert.ok(Object.hasOwn(cases, key), 'Choose one of ' + Object.keys(cases).join(', '));
const scene = cases[key];
const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-publication-')));
const load = file => import(pathToFileURL(join(tree, 'node_modules/@mokrew', file)));
const evidence = process.env.MOKREW_CHECKLIST_SAVED;
app.setPath('userData', root);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'home');

function mount(controls, connect) {
  const app = {
    popups: new controls.Popups(document.querySelector('#overlays')),
    language: 'zh', localRuntime: true, tr: key => key,
    alert: message => { window.notice = message },
    act: fn => { Promise.resolve(fn()).catch(error => { window.failure = String(error) }) },
    api: (action, params, signal, keepalive, local) => new Promise((resolve, reject) => {
      if (window.request) throw new Error('Concurrent request');
      window.request = { action, params, local };
      window.deliver = (value, error) => {
        window.request = null;
        if (error) reject(new Error(error));
        else resolve(value);
      };
    }),
  };
  window.pickFolder = path => {
    const field = document.querySelector('.path-picker-toolbar input');
    field.value = path;
    field.form.requestSubmit();
  };
  connect({ ...controls, app });
}

async function main() {
  await app.whenReady();
  const { width = 860, height = 735 } = scene;
  const window = new BrowserWindow({ show: false, width, height,
    webPreferences: { sandbox: true, contextIsolation: true, backgroundThrottling: false } });
  const run = expression => window.webContents.executeJavaScript(expression).catch(async error => {
    const hint = await window.webContents.executeJavaScript('window.failure ?? document.querySelector("dialog[open]")?.textContent');
    throw new Error(expression.slice(0, 80) + ' failed. ' + hint, { cause: error });
  });
  let runtime;
  try {
    const module = await publishedSheetBundle(tree, { 'ui/dom': 'Popups', ...scene.controls });
    const html = join(root, 'fixture.html');
    writeFileSync(html, '<!doctype html><html lang="zh"><body><button>操作</button><div id="overlays"></div></body></html>');
    await window.loadFile(html);
    const { themeCss } = await load('workbench/dist/theme/theme.js');
    await window.webContents.insertCSS(themeCss());
    await window.webContents.insertCSS(await sheetDialogStyles(true));
    await run(module + '\n(' + mount + ')(sheetControls, ' + scene.mount + ')');
    if (evidence) mkdirSync(evidence, { recursive: true });
    if (key === 'pictures') {
      const files = await load('growth.desktop/dist/sheet-picture-export.js');
      await scene.check({ root, exec: run, ...files });
      return;
    }
    const { createXlsxDocumentSession: open, createEmptyXlsxDocumentSession: blank } =
      await load('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
    if (key === 'compress') {
      await scene.check({ open, blank, run, evidence });
      return;
    }
    const { RunningTree } = await load('tree/dist/startup.js');
    runtime = new RunningTree(join(root, 'state'));
    const project = join(root, 'content'), directory = join(project, 'outputs');
    const sheet = 'workbook:sheet:1', file = scene.file ?? 'xlsx-04-tables-validation-review.xlsx';
    const path = join(project, file);
    mkdirSync(directory, { recursive: true });
    if (scene.seed) scene.seed({ path, file, sheet, blank, project });
    else {
      assert.ok(process.env.MOKREW_TEST1_DIR, 'MOKREW_TEST1_DIR must point to the fixture workspace');
      copyFileSync(join(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__', 'xlsx', file), path);
    }
    const source = readFileSync(path);
    const { id: workspace } = await runtime.dispatch('workspace.add', { path: project, name: key });
    const api = (action, args) => runtime.dispatch(action, { workspace, homeWorkspace: workspace, ...args });
    const { id } = await api('document.open', { path, editor: process.argv.includes('--editor') });
    const initial = await api('document.mode', { id, edit: true });
    const pump = async (expression, options = {}) => {
      await run(expression);
      for (let i = 0; i < 1000; ++i) {
        const request = await run('window.request');
        if (!request) {
          assert.equal(await run('window.failure'), null);
          if (!options.ready || await run(options.ready)) return;
          await new Promise(done => setTimeout(done, 10));
          continue;
        }
        options.inspect?.(request);
        let value, error;
        try {
          value = await api(request.action, request.params);
          if (request.action === 'tool.invoke' && value.detailResource)
            value = JSON.parse(runtime.resources.bytes(value.detailResource).toString());
        } catch (failure) { error = String(failure) }
        await run('deliver(...' + JSON.stringify([value, error]) + ')');
      }
      throw new Error('Sheet operation did not finish ' + expression.slice(0, 120));
    };
    await scene.check({ window, run, api, initial, id, scope: { workspace, id }, workspace, pump,
      open, blank, project, directory, file, sheet, path, source, evidence });
    if (evidence) cpSync(project, join(evidence, 'project'), { recursive: true });
  } finally {
    window.destroy();
    await runtime?.close();
  }
}

const timeout = setTimeout(() => { console.error('Timed out', key); app.exit(1) }, 120000);
main().then(() => 0, error => { console.error(error); return 1 }).then(status => {
  clearTimeout(timeout);
  try { rmSync(root, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 }) }
  catch (error) { console.error(error); status = 1 }
  app.exit(status);
});
