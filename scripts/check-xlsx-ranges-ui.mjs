// Run from the worktree using node_modules/.bin/electron scripts/check-xlsx-ranges-ui.mjs.
// Load both the model and the controls from MOKREW_DOCUMENT_TREE. The renderer
// can only request workbook views and submit commands to the test process.
import { app, BrowserWindow } from 'electron';
import { build } from 'esbuild';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { sheetDialogStyles } from './xlsx-dialog-styles.mjs';
import { publishedSheetModule } from './xlsx-sheet-dialog.mjs';
import * as clear from './xlsx-range-cases/clear.mjs';
import * as duplicates from './xlsx-range-cases/duplicates.mjs';
import * as diagonal from './xlsx-range-cases/diagonal.mjs';
import * as fill from './xlsx-range-cases/fill.mjs';
import * as text from './xlsx-range-cases/text.mjs';

const profile = mkdtempSync(join(tmpdir(), 'mokrew-ranges-'));
app.setPath('userData', profile);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
app.on('window-all-closed', () => {});

function connect(controls, mount) {
  const { Popups, OfficeTools } = controls;
  window.failure = null;
  window.errors = [];
  const record = error => { window.failure = String(error); window.errors.push(window.failure); };
  window.addEventListener('error', event => record(event.message));
  window.addEventListener('unhandledrejection', event => record(event.reason));
  const app = {
    popups: new Popups(document.getElementById('overlays') ?? document.body),
    language: 'zh',
    tr: key => key,
    act(fn) {
      window.job = Promise.resolve(fn());
      window.job.catch(record);
    }
  };
  const read = request => new Promise(done => {
    window.request = request;
    window.deliver = value => { window.request = null; done(value); };
  });
  const tools = new OfficeTools(app, async command => { window.command = command; });
  mount({ ...controls, app, read, tools });
}

async function main() {
  await app.whenReady();
  const root = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  assert.ok(process.env.MOKREW_TEST1_DIR, 'MOKREW_TEST1_DIR must point to the fixture workspace');
  const file = 'xlsx-04-tables-validation-review.xlsx';
  const fixture = readFileSync(join(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__', 'xlsx', file));
  const engine = join(root, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession: open, createEmptyXlsxDocumentSession: blank } = await import(pathToFileURL(engine));
  const css = await sheetDialogStyles();
  const entries = {
    'ui/dom': 'Popups',
    'ui/office-ribbon': 'OfficeTools',
    'ui/sheet-range-tools': 'rangeOperations',
    'ui/worksheet-selection': 'newWorksheetSelection',
    'ui/sheet-fill-tools': 'sheetFillTools',
    'ui/sheet-diagonal-header': 'sheetDiagonalHeader',
    'ui/sheet-cell': 'applySheetCell',
    'sheet-layout': 'sheetAxes',
  };
  const { browser } = JSON.parse(readFileSync(join(root, 'tree-lock.json'), 'utf8'));
  const contents = Object.entries(entries).map(([module, symbol]) =>
    'export { ' + symbol + ' } from ' + JSON.stringify('./' + publishedSheetModule(browser, module)) + ';').join('\n');
  const bundle = await build({ stdin: { contents, resolveDir: root },
    globalName: 'sheetControls', format: 'iife', platform: 'browser', bundle: true, write: false });
  for (const [name, scene] of Object.entries({ clear, duplicates, diagonal, fill, text })) {
    const { width, height, body, mount, check } = scene;
    const window = new BrowserWindow({ show: false, width, height,
      webPreferences: { sandbox: true, contextIsolation: true, backgroundThrottling: false } });
    const run = script => window.webContents.executeJavaScript(script);
    const respond = async book => {
      let request;
      while ((request = await run('window.request'))) {
        await run('deliver(' + JSON.stringify(book.readWorkbookView(request)) + ')');
      }
      assert.equal(await run('window.failure'), null);
    };
    try {
      console.log('Checking', name);
      const html = '<!doctype html><html lang="zh-CN"><body>' + body + '</body></html>';
      await window.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(html));
      await window.webContents.insertCSS(css);
      await run(bundle.outputFiles[0].text + '\n(' + connect + ')(sheetControls, ' + mount + ')');
      await check({ run, respond, open, blank, file, fixture });
      assert.deepEqual(await run('window.errors'), []);
      assert.equal(await run('window.request ?? null'), null);
    } finally {
      window.destroy();
    }
  }
}

const timeout = setTimeout(() => { console.error('Range workflow timed out'); app.exit(1); }, 90_000);
main().then(() => 0, error => { console.error(error); return 1; }).then(code => {
  clearTimeout(timeout);
  try { rmSync(profile, { recursive: true, force: true, maxRetries: 5 }); }
  finally { app.exit(code); }
});
