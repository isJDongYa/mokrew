import { wordPrintOptions } from './word-print.js';
import { randomUUID } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { app, BrowserWindow, dialog, ipcMain, Menu, MenuItem, screen, shell } from 'electron';
import type { IpcMainInvokeEvent } from 'electron';
import { Host, connect, dataDirectory, storagePaths } from '@mokrew/tree/transport';
import { errorText } from '@mokrew/contracts/schema';
import { DesktopBrowser } from './browser-host.js';
import { macCheckSpelling, macWordSuggestions } from './word-spelling.js';

let owner: Host | undefined;
let window: BrowserWindow | undefined;
let closing = false;
const browser = new DesktopBrowser();
const desktopHostToken = randomUUID();

function prepareDesktopData(): void {
  if (app.commandLine.hasSwitch('user-data-dir')) return;
  const profile = storagePaths().desktop;
  mkdirSync(profile, { recursive: true, mode: 0o700 });
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
}

async function windowConnection(): Promise<{ url: string; token: string; local: boolean }> {
  const remote = process.env.MOKREW_RUNTIME_URL;
  if (remote) {
    const client = await connect(undefined, 'desktop');
    await client?.close();
    return { url: remote, token: process.env.MOKREW_RUNTIME_TOKEN!, local: false };
  }
  const directory = dataDirectory();
  const existing = await connect(directory, 'desktop');
  if (existing) {
    await existing.close();
    const address = JSON.parse(readFileSync(storagePaths(directory).address, 'utf8')) as { url?: string };
    if (!address.url) throw new Error('此运行端尚未开放 Web 入口');
    return { url: address.url, token: readFileSync(storagePaths(directory).connection, 'utf8').trim(), local: true };
  }
  // Workbench drafts and preferences are scoped to the browser origin.
  try {
    owner = await Host.open(directory, { browserHost: browser, desktopHostToken });
  } catch (error) {
    if (!(error instanceof Error && 'code' in error && error.code === 'EADDRINUSE')) throw error;
    owner = await Host.open(directory, { port: 0, browserHost: browser, desktopHostToken });
  }
  return { url: owner.address.url!, token: owner.token, local: true };
}

async function launch(): Promise<void> {
  const connection = await windowConnection();
  const origin = new URL(connection.url).origin;
  window = new BrowserWindow({
    title: 'mokrew', width: 1240, height: 830, minWidth: 440, minHeight: 340,
    show: false,
    backgroundColor: '#2f2f2f',
    webPreferences: {
      nodeIntegration: false, contextIsolation: true, sandbox: true,
      preload: fileURLToPath(new URL('../assets/desktop-preload.cjs', import.meta.url)),
    },
  });
  if (app.isPackaged && process.platform === 'darwin') {
    const menu = Menu.getApplicationMenu() ?? Menu.buildFromTemplate([{ role: 'appMenu' }, { role: 'editMenu' }, { role: 'windowMenu' }]);
    menu.append(new MenuItem({ label: '工具', submenu: [{ label: '安装命令行入口', click: () => { void installCli() } }] }));
    Menu.setApplicationMenu(menu);
  }
  const authorize = (event: IpcMainInvokeEvent): void => {
    if (event.sender !== window?.webContents || !event.senderFrame || event.senderFrame.parent
      || new URL(event.senderFrame.url).origin !== origin) {
      throw new Error('窗口身份无效');
    }
  };
  let presentationWindow: { frameName: string; displayId: number; expires: number } | undefined;
  ipcMain.handle('mokrew/presentation-displays', event => {
    authorize(event);
    const active = screen.getDisplayMatching(window!.getBounds()).id;
    return screen.getAllDisplays().map(({ id, label, bounds }) => ({ id, label, width: bounds.width, height: bounds.height, current: id === active }));
  });
  ipcMain.handle('mokrew/presentation-window', (event, displayId: unknown) => {
    authorize(event);
    if (typeof displayId !== 'number' || !screen.getAllDisplays().some(display => display.id === displayId)) {
      throw new Error('所选放映屏幕已断开');
    }
    const frameName = 'mokrew-presentation-' + randomUUID();
    presentationWindow = { displayId, frameName, expires: Date.now() + 5000 };
    return frameName;
  });
  ipcMain.handle('mokrew/connection', event => {
    authorize(event);
    return { token: connection.token, local: connection.local, browserHostToken: owner ? desktopHostToken : undefined };
  });
  ipcMain.handle('mokrew/word-spelling', (event, word: unknown, language: unknown) => {
    authorize(event);
    return macWordSuggestions(word, language);
  });
  ipcMain.handle('mokrew/check-spelling', (event, words: unknown, language: unknown) => {
    authorize(event);
    return macCheckSpelling(words,language);
  });
  let printing = false;
  const preparedPrintOutput = (scope: 'word' | 'pdf' | 'all') => window?.webContents.executeJavaScript(`
    (() => Boolean((${scope !== 'pdf'} && document.querySelector('.word-print-preview[open]')
      && document.body.querySelector(':scope > .word-print-export > .print-page > .word-print-paper'))
      || (${scope === 'all'} && document.querySelector('.spreadsheet-print-preview[open]')
        && document.body.querySelector(':scope > .sheet-print-export > .print-page > .sheet-paper-surface'))
      || (${scope === 'all'} && document.querySelector('.office-slide-print-preview[open]')
        && document.body.querySelector(':scope > .slide-print-export > .print-page > .office-slide-print-paper'))
      || (${scope !== 'word'} && document.querySelector('.pdf-print-preview[open]')
        && document.body.querySelector(':scope > .pdf-print-export > .print-page > .pdf-print-surface'))))()
  `) as Promise<boolean> | undefined;
  ipcMain.handle('mokrew/word-printers', async event => {
    authorize(event);
    return (await event.sender.getPrintersAsync()).map(({ name, displayName }) => ({ name, displayName }));
  });
  ipcMain.handle('mokrew/word-print', async (event, value: unknown, format: unknown) => {
    authorize(event);
    const scope = format === 'pdf' ? 'pdf' : 'word';
    if (printing) throw new Error('A print operation is already in progress.');
    printing = true;
    try {
      if (!await preparedPrintOutput(scope)) throw new Error('The document print preview is unavailable.');
      const opts = wordPrintOptions(value, await event.sender.getPrintersAsync());
      return await new Promise<boolean>((resolve, reject) => event.sender.print(opts, (success, reason) => {
        if (success || reason === 'Print job canceled') resolve(success);
        else reject(new Error(reason || 'Unable to print the selected pages.'));
      }));
    } finally { printing = false }
  });
  ipcMain.handle('mokrew/word-print-pdf', async event => {
    authorize(event);
    if (printing) throw new Error('A PDF export is already in progress.');
    printing = true;
    try {
      if (!await preparedPrintOutput('all')) throw new Error('The document print preview is unavailable.');
      return await event.sender.printToPDF({ printBackground: true, preferCSSPageSize: true });
    } finally { printing = false }
  });
  if (owner) browser.bind(window);
  ipcMain.handle('mokrew/browser-present', (event, id: unknown, area?: unknown) => {
    authorize(event);
    if (!owner || typeof id !== 'string') return;
    if (area === undefined) { browser.hide(id); return }
    if (!area || typeof area !== 'object') return;
    const { x, y, width, height } = area as Record<string, unknown>;
    if (typeof x !== 'number' || typeof y !== 'number' || typeof width !== 'number' || typeof height !== 'number'
      || ![x, y, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return;
    browser.present(id, { x, y, width, height });
  });
  window.webContents.on('will-navigate', (event, url) => {
    if (new URL(url).origin !== origin) event.preventDefault();
  });
  const openExternalLink = (url: string) => {
    try {
      if (['https:', 'http:', 'mailto:'].includes(new URL(url).protocol)) void shell.openExternal(url);
    } catch { /* A malformed link cannot open a native application. */ }
  };
  window.webContents.on('did-create-window', child => {
    child.webContents.on('will-navigate', (event, url) => { if (url !== 'about:blank') event.preventDefault() });
    child.webContents.setWindowOpenHandler(({ url }) => {
      openExternalLink(url);
      return { action: 'deny' };
    });
  });
  window.webContents.setWindowOpenHandler(({ url, frameName }) => {
    if (url === 'about:blank' && presentationWindow?.frameName === frameName) {
      const reservation = presentationWindow;
      presentationWindow = undefined;
      const display = screen.getAllDisplays().find(item => item.id === reservation.displayId);
      if (display && Date.now() <= reservation.expires) return { action: 'allow', overrideBrowserWindowOptions: {
        ...display.bounds, frame: false, backgroundColor: '#000000', show: !app.commandLine.hasSwitch('headless'),
        ...(process.platform === 'darwin' && !app.commandLine.hasSwitch('headless') ? { simpleFullscreen: true } : {}),
        webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true },
      } };
    }
    openExternalLink(url);
    return { action: 'deny' };
  });
  if (process.platform === 'darwin' && !app.commandLine.hasSwitch('headless')) {
    window.webContents.on('did-create-window', (audience, details) => {
      if (details.url === 'about:blank' && details.frameName.startsWith('mokrew-presentation-')) audience.setSimpleFullScreen(true);
    });
  }
  if (!app.commandLine.hasSwitch('headless')) window.once('ready-to-show', () => window?.show());
  const workbench = window;
  let flushed = false;
  let flushing = false;
  workbench.on('close', event => {
    if (flushed) return;
    event.preventDefault();
    if (flushing) return;
    flushing = true;
    const finish = setTimeout(close, 1500);
    function close() {
      if (flushed) return;
      flushed = true;
      clearTimeout(finish);
      if (!workbench.isDestroyed()) workbench.close();
    }
    void workbench.webContents.executeJavaScript('window.flushMokrewWorkbench?.()').then(close, close);
  });
  window.on('closed', () => { window = undefined });
  await window.loadURL(connection.url);
}

const desktopData = Promise.resolve().then(prepareDesktopData);
Promise.all([desktopData, app.whenReady()]).then(launch).catch(error => {
  if (app.commandLine.hasSwitch('headless')) process.stderr.write(errorText(error) + '\n');
  else dialog.showErrorBox('mokrew', errorText(error));
  app.quit();
});

async function installCli(): Promise<void> {
  try {
    const executable = app.getPath('exe');
    if (executable.startsWith('/Volumes/') || executable.includes('/AppTranslocation/')) {
      throw new Error('先将 Mokrew 拖到「应用程序」，再安装命令行入口。');
    }
    const { registerCli } = await import(pathToFileURL(join(app.getAppPath(), 'cli-registration.mjs')).href) as {
      registerCli(bin: string): string;
    };
    const directory = registerCli(join(process.resourcesPath, 'bin'));
    await dialog.showMessageBox({ message: '已安装 mokrew 和 mk', detail: `命令位于 ${directory}。在新终端中运行 mokrew 或 mokrew tui。` });
  } catch (error) {
    dialog.showErrorBox('安装命令行入口', errorText(error));
  }
}
app.on('window-all-closed', () => app.quit());
app.on('before-quit', event => {
  if (closing || !owner) return;
  event.preventDefault();
  closing = true;
  const flush = window?.webContents.executeJavaScript('window.flushMokrewWorkbench?.()').catch(() => undefined);
  void Promise.race([flush, delay(1500)]).then(() => owner?.close()).finally(() => app.quit());
});
