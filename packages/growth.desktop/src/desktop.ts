import { bindWordMenu } from './word-menu.js';
import {checkPictureExport,savePictureFiles} from './sheet-picture-export.js';
import {installSheetWindows} from './sheet-windows.js';
import { wordPrintOptions } from './word-print.js';
import { randomUUID } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { mkdirSync } from 'node:fs';
import { isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { app, BrowserWindow, dialog, ipcMain, Menu, MenuItem, screen, shell } from 'electron';
import type { IpcMainInvokeEvent } from 'electron';
import { storagePaths } from '@mokrew/tree/transport';
import { openInteractiveRuntime } from '@mokrew/tree/runtime-service';
import type { InteractiveRuntime } from '@mokrew/tree/runtime-service';
import { errorText } from '@mokrew/contracts/schema';
import { DesktopBrowser } from './browser-host.js';
import { macConvertChinese, macCheckSpelling, macCheckWordGrammar, macWordDictionaries, macWordSuggestions } from './word-spelling.js';

let runtime: InteractiveRuntime | undefined;
let window: BrowserWindow | undefined;
let localFileWindow: BrowserWindow | undefined;
let sheets:ReturnType<typeof installSheetWindows>|undefined;
let closing = false;
let finished = false;
const browser = new DesktopBrowser();
const pendingFiles = new Set<string>();
let notifyFiles: (() => void) | undefined;

function enqueueFiles(values: unknown): boolean {
  if (!Array.isArray(values) || closing) return false;
  const paths = values.filter((value): value is string =>
    typeof value === 'string' && isAbsolute(value) && !value.includes('\0'));
  for (const path of paths) pendingFiles.add(resolve(path));
  if (paths.length) notifyFiles?.();
  return paths.length > 0;
}

function fileArguments(args: string[], directory: string): string[] {
  const separator = args.indexOf('--');
  return separator === -1 ? args.filter(isAbsolute) : args.slice(separator + 1)
    .filter(path => path.length > 0 && !path.includes('\0')).map(path => resolve(directory, path));
}

const headless = app.commandLine.hasSwitch('headless');
function reveal(window: BrowserWindow): void {
  if (headless || window.isDestroyed()) return;
  if (window.isMinimized()) window.restore();
  window.show();
  window.focus();
}

const flushWindow = (window: BrowserWindow | undefined) => window && !window.isDestroyed()
  ? window.webContents.executeJavaScript('window.flushMokrewWorkbench?.()') : undefined;

function prepareDesktopData(): void {
  if (app.commandLine.hasSwitch('user-data-dir')) return;
  const profile = storagePaths().desktop;
  mkdirSync(profile, { recursive: true, mode: 0o700 });
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
}

async function launch(): Promise<void> {
  const scope = randomUUID();
  const connection = runtime = await openInteractiveRuntime('desktop', browser, scope);
  const url = connection.url;
  if (!url) throw new Error('此运行端尚未开放 Web 入口');
  const origin = new URL(url).origin;
  const createWorkbenchWindow = () => new BrowserWindow({
    title: 'mokrew', width: 1240, height: 830, minWidth: 440, minHeight: 340,
    show: false,
    backgroundColor: '#2f2f2f',
    webPreferences: {
      nodeIntegration: false, contextIsolation: true, sandbox: true,
      // On macOS a hidden window entering native full screen can surface on a
      // user Space and race an immediate exit. Keep HTML fullscreen in the renderer.
      disableHtmlFullscreenWindowResize: headless,
      preload: fileURLToPath(new URL('../assets/desktop-preload.cjs', import.meta.url)),
    },
  });
  const primary = window = createWorkbenchWindow();
  if (app.isPackaged && process.platform === 'darwin') {
    const menu = Menu.getApplicationMenu() ?? Menu.buildFromTemplate([{ role: 'appMenu' }, { role: 'editMenu' }, { role: 'windowMenu' }]);
    menu.append(new MenuItem({ label: '工具', submenu: [{ label: '安装命令行入口', click: () => { void installCli() } }] }));
    Menu.setApplicationMenu(menu);
  }
  const trustedFrame = (event: IpcMainInvokeEvent) => event.senderFrame && !event.senderFrame.parent
    && new URL(event.senderFrame.url).origin === origin;
  const authorize = (event: IpcMainInvokeEvent): BrowserWindow => {
    const owner = [window, localFileWindow,...(sheets?.children.keys()??[])].find(candidate => candidate && !candidate.isDestroyed() && candidate.webContents === event.sender);
    if (!owner || !trustedFrame(event)) {
      throw new Error('窗口身份无效');
    }
    return owner;
  };
  bindWordMenu(authorize,app.isPackaged?()=>{void installCli()}:undefined);
  const wordWindows=new Map<string,{owner:BrowserWindow;expires:number;child?:BrowserWindow;original?:Electron.Rectangle}>();
  ipcMain.handle('mokrew/word-window',(event,action:unknown,frame:unknown)=>{
    const owner=authorize(event);
    for(const [id,value] of wordWindows)if(!value.child&&value.expires<Date.now())wordWindows.delete(id);
    if(action==='reserve'){
      const id='mokrew-word-'+randomUUID();
      wordWindows.set(id,{owner,expires:Date.now()+5000});
      return id;
    }
    const view=typeof frame==='string'&&wordWindows.get(frame);
    if(!view||view.owner!==owner||!view.child||view.child.isDestroyed())throw new Error('未打开第二文档窗口');
    const child=view.child;
    const area=screen.getDisplayMatching(owner.getBounds()).workArea;
    const {x,y,width,height}=area;
    if(action==='reset'){
      if(view.original)owner.setBounds(view.original);
      view.original=undefined;
      child.setBounds({x:x+Math.round(width*.22),y:y+45,width:Math.round(width*.66),height:Math.max(340,height-100)});
    }else if(action==='tile'||action==='stack'||action==='cascade'){
      view.original??=owner.getBounds();
      const [minWidth, minHeight] = owner.getMinimumSize();
      const dx = action === 'tile' ? Math.max(minWidth!, Math.floor(width / 2)) : action === 'stack' ? 0 : 42;
      const dy = action === 'stack' ? Math.max(minHeight!, Math.floor(height / 2)) : action === 'tile' ? 0 : 42;
      owner.setBounds({ x, y, width: action === 'tile' ? dx : width - dx, height: action === 'stack' ? dy : height - dy });
      child.setBounds({ x: x + dx, y: y + dy, width: width - dx, height: height - dy });
    }else throw new Error('无效的窗口操作');
    return frame;
  });
  // The renderer can only request the visible selection inside a DOCX sheet.
  // Never enumerate displays, read another window, or accept caller-supplied desktop coordinates.
  ipcMain.handle('mokrew/word-clip',async event=>{
    authorize(event);
    const rect=await event.sender.executeJavaScript(`(()=>{
      const page=document.querySelector('.document-pane .document-body .office-page[data-word-section][data-word-clip]');
      if(!page)return null;
      const body=page.closest('.document-body').getBoundingClientRect(),paper=page.getBoundingClientRect();
      const [l,t,r,b]=JSON.parse(page.dataset.wordClip);
      const x=Math.ceil(Math.max(l,body.left,paper.left,0)),y=Math.ceil(Math.max(t,body.top,paper.top,0));
      return {x,y,width:Math.floor(Math.min(r,body.right,paper.right,innerWidth)-x),
        height:Math.floor(Math.min(b,body.bottom,paper.bottom,innerHeight)-y)};
    })()`) as Electron.Rectangle|null;
    if(!rect||!Object.values(rect).every(Number.isSafeInteger)||rect.width<3||rect.height<3||rect.width*rect.height>16000000)
      throw new Error('请在文档纸面内重新选择取景范围');
    authorize(event);
    const image=await event.sender.capturePage(rect);
    if(image.isEmpty())throw new Error('无法读取当前文档画面');
    return image.toPNG().toString('base64');
  });
  let presentationWindow: { owner: BrowserWindow; frameName: string; displayId: number; expires: number } | undefined;
  const terminalWindows = new Map<string, { child: BrowserWindow; owner: BrowserWindow }>();
  const fileReady = new Map<BrowserWindow, boolean>();
  let closingFiles: Promise<void> | undefined;
  const fileReceiver = () => fileReady.get(primary) ? primary : localFileWindow;
  const closeLocalFiles = async () => {
    if (closingFiles) return closingFiles;
    const child = localFileWindow;
    if (!child || child.isDestroyed()) return;
    closingFiles = (async () => {
      await flushWindow(child);
      if (!child.isDestroyed()) child.destroy();
    })().finally(() => { closingFiles = undefined; });
    return closingFiles;
  };
  ipcMain.handle('mokrew/presentation-displays', event => {
    const owner = authorize(event);
    const active = screen.getDisplayMatching(owner.getBounds()).id;
    return screen.getAllDisplays().map(({ id, label, bounds }) => ({ id, label, width: bounds.width, height: bounds.height, current: id === active }));
  });
  ipcMain.handle('mokrew/presentation-window', (event, displayId: unknown) => {
    const owner = authorize(event);
    if (typeof displayId !== 'number' || !screen.getAllDisplays().some(display => display.id === displayId)) {
      throw new Error('所选放映屏幕已断开');
    }
    const frameName = 'mokrew-presentation-' + randomUUID();
    presentationWindow = { owner, displayId, frameName, expires: Date.now() + 5000 };
    return frameName;
  });
  ipcMain.handle('mokrew/connection', event => {
    const terminal = [...terminalWindows.values()].find(item => item.child.webContents === event.sender);
    const owner = terminal && trustedFrame(event) ? terminal.owner : authorize(event);
    return { token: connection.token, local: connection.local,sheetWindow:sheets?.children.get(owner),
      browserHostToken: owner === primary ? connection.desktopHostToken : undefined,
      scope: owner === primary && connection.local ? scope : undefined };
  });
  ipcMain.handle('mokrew/file-window-prepare', async (event, local: unknown) => {
    const owner = authorize(event);
    fileReady.delete(owner);
    if (owner === primary && local === true) await closeLocalFiles();
  });
  ipcMain.handle('mokrew/file-window-ready', (event, local: unknown) => {
    if (typeof local !== 'boolean') throw new Error('文件编辑窗口状态无效');
    fileReady.set(authorize(event), local);
    notifyFiles?.();
  });
  ipcMain.handle('mokrew/open-local-files', (event, paths: unknown) => {
    authorize(event);
    if (connection.local) enqueueFiles(paths);
  });
  ipcMain.handle('mokrew/next-local-file', event => {
    const owner = authorize(event);
    return connection.local && owner === fileReceiver() && fileReady.get(owner) ? pendingFiles.values().next().value : undefined;
  });
  ipcMain.handle('mokrew/complete-local-file', (event, path: unknown) => {
    const owner = authorize(event);
    if (fileReady.get(owner) && typeof path === 'string') pendingFiles.delete(path);
  });
  ipcMain.handle('mokrew/terminal-window', async (event, id: unknown, activate: unknown) => {
    const owner = authorize(event);
    if (typeof id !== 'string' || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/u.test(id)) throw new Error('终端 ID 无效');
    const key = owner.id + ':' + id;
    const existing = terminalWindows.get(key)?.child;
    if (existing && !existing.isDestroyed()) {
      if (activate !== false) reveal(existing);
      return;
    }
    const child = new BrowserWindow({ title: 'Mokrew Terminal', width: 820, height: 510, minWidth: 360, minHeight: 220,
      show: false, backgroundColor: '#2f2f2f', webPreferences: {
        nodeIntegration: false, contextIsolation: true, sandbox: true,
        preload: fileURLToPath(new URL('../assets/desktop-preload.cjs', import.meta.url)),
      } });
    terminalWindows.set(key, { child, owner });
    child.on('closed', () => terminalWindows.delete(key));
    child.webContents.on('will-navigate', (navigation, destination) => {
      if (new URL(destination).origin !== origin) navigation.preventDefault();
    });
    child.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
    if (!headless) child.once('ready-to-show', () => activate === false ? child.showInactive() : child.show());
    const address = new URL(url);
    address.searchParams.set('terminal', id);
    try { await child.loadURL(address.href) }
    catch (error) { if (!child.isDestroyed()) child.destroy(); throw error }
  });
  ipcMain.handle('mokrew/word-dictionaries',event=>{
    authorize(event);
    return process.platform==='darwin' ? macWordDictionaries() : event.sender.session.getSpellCheckerLanguages();
  });
  ipcMain.handle('mokrew/word-spelling', (event, word: unknown, language: unknown) => {
    authorize(event);
    return macWordSuggestions(word, language);
  });
  ipcMain.handle('mokrew/convert-chinese',(event,values:unknown,traditional:unknown)=>{
    authorize(event);
    return macConvertChinese(values,traditional);
  });
  ipcMain.handle('mokrew/check-spelling', (event, words: unknown, language: unknown) => {
    authorize(event);
    return macCheckSpelling(words,language);
  });
  ipcMain.handle('mokrew/check-word-grammar', (event, texts: unknown, language: unknown) => {
    authorize(event);
    return macCheckWordGrammar(texts, language);
  });
  let printing = false;
  const preparedPrintOutput = (owner: BrowserWindow, scope: 'word' | 'pdf' | 'all') => owner.webContents.executeJavaScript(`
    (() => Boolean((${scope !== 'pdf'} && document.querySelector('.word-print-preview[open]')
      && document.body.querySelector(':scope > .word-print-export > .print-page > .word-print-paper'))
      || (${scope === 'all'} && document.querySelector('.spreadsheet-print-preview[open],.sheet-print-output[open]')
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
    const owner = authorize(event);
    const scope = format === 'pdf' ? 'pdf' : 'word';
    if (printing) throw new Error('A print operation is already in progress.');
    printing = true;
    try {
      if (!await preparedPrintOutput(owner, scope)) throw new Error('The document print preview is unavailable.');
      const opts = wordPrintOptions(value, await event.sender.getPrintersAsync());
      return await new Promise<boolean>((resolve, reject) => event.sender.print(opts, (success, reason) => {
        if (success || reason === 'Print job canceled') resolve(success);
        else reject(new Error(reason || 'Unable to print the selected pages.'));
      }));
    } finally { printing = false }
  });
  ipcMain.handle('mokrew/save-sheet-pictures',async(event,input:unknown)=>{
    const owner=authorize(event);
    const files=checkPictureExport(input);
    const {canceled,filePaths}=await dialog.showOpenDialog(owner,{properties:['openDirectory','createDirectory'],
      message:'导出 '+files.length+' 个文件，保留已有文件'});
    if(canceled||!filePaths[0])return;
    return savePictureFiles(filePaths[0],files);
  });
  ipcMain.handle('mokrew/word-print-pdf', async event => {
    const owner = authorize(event);
    if (printing) throw new Error('A PDF export is already in progress.');
    printing = true;
    try {
      if (!await preparedPrintOutput(owner, 'all')) throw new Error('The document print preview is unavailable.');
      return await event.sender.printToPDF({ printBackground: true, preferCSSPageSize: true });
    } finally { printing = false }
  });
  if (connection.desktopHostToken) browser.bind(primary);
  ipcMain.handle('mokrew/browser-present', (event, id: unknown, area?: unknown) => {
    if (authorize(event) !== primary || !connection.desktopHostToken || typeof id !== 'string') return;
    if (area === undefined) { browser.hide(id); return }
    if (!area || typeof area !== 'object') return;
    const { x, y, width, height } = area as Record<string, unknown>;
    if (typeof x !== 'number' || typeof y !== 'number' || typeof width !== 'number' || typeof height !== 'number'
      || ![x, y, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return;
    browser.present(id, { x, y, width, height });
  });
  const openExternalLink = (url: string) => {
    try {
      if (['https:', 'http:', 'mailto:'].includes(new URL(url).protocol)) void shell.openExternal(url);
    } catch { /* A malformed link cannot open a native application. */ }
  };
  const configureWorkbench = (owner: BrowserWindow): void => {
    const contents = owner.webContents;
    contents.on('did-start-navigation', (_event, _url, inPage, mainFrame) => {
      if (mainFrame && !inPage) fileReady.delete(owner);
    });
    contents.on('will-navigate', (event, destination) => {
      if (new URL(destination).origin !== origin) event.preventDefault();
    });
    contents.on('did-create-window', (child, details) => {
      const view=wordWindows.get(details.frameName);
      if(view&&view.owner===owner&&!view.child&&details.url==='about:blank'){
        view.child=child;
        child.once('closed',()=>{
          wordWindows.delete(details.frameName);
          if(view.original&&!owner.isDestroyed())owner.setBounds(view.original);
        });
      }
      child.webContents.on('will-navigate', (event, url) => { if (url !== 'about:blank') event.preventDefault() });
      child.webContents.setWindowOpenHandler(({ url }) => {
        openExternalLink(url);
        return { action: 'deny' };
      });
      if (process.platform === 'darwin' && !headless && details.url === 'about:blank'
        && details.frameName.startsWith('mokrew-presentation-')) child.setSimpleFullScreen(true);
    });
    contents.setWindowOpenHandler(({ url, frameName }) => {
      const view=wordWindows.get(frameName);
      if(url==='about:blank'&&view?.owner===owner&&!view.child&&view.expires>=Date.now()){
        view.expires=0;
        return {action:'allow',overrideBrowserWindowOptions:{
          width:840,height:780,minWidth:320,minHeight:240,show:!headless,
          webPreferences:{nodeIntegration:false,contextIsolation:true,sandbox:true},
        }};
      }
      if (url === 'about:blank' && presentationWindow?.owner === owner && presentationWindow.frameName === frameName) {
        const reservation = presentationWindow;
        presentationWindow = undefined;
        const display = screen.getAllDisplays().find(item => item.id === reservation.displayId);
        if (display && Date.now() <= reservation.expires) return { action: 'allow', overrideBrowserWindowOptions: {
          ...display.bounds, frame: false, backgroundColor: '#2f2f2f', show: !headless,
          ...(process.platform === 'darwin' && !headless ? { simpleFullscreen: true } : {}),
          webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true },
        } };
      }
      openExternalLink(url);
      return { action: 'deny' };
    });
    if (!headless) owner.once('ready-to-show', () => owner.show());
    owner.on('closed', () => {
      fileReady.delete(owner);
      for(const [id,view] of wordWindows)if(view.owner===owner){
        wordWindows.delete(id);
        if(view.child&&!view.child.isDestroyed())view.child.destroy();
      }
      if (presentationWindow?.owner === owner) presentationWindow = undefined;
      for (const terminal of terminalWindows.values()) {
        if (terminal.owner === owner && !terminal.child.isDestroyed()) terminal.child.destroy();
      }
    });
  };
  const fileWindowError = (error: unknown) => {
    if (headless) process.stderr.write(errorText(error) + '\n');
    else dialog.showErrorBox('Mokrew', errorText(error));
  };
  notifyFiles = () => {
    if (!pendingFiles.size || closing) return;
    if (!connection.local) {
      pendingFiles.clear();
      fileWindowError('本机运行端不可用，无法打开本机文件。');
      return;
    }
    if (fileReady.get(primary) === false && !localFileWindow) {
      const child = localFileWindow = createWorkbenchWindow();
      configureWorkbench(child);
      child.on('close', event => {
        if (finished) return;
        event.preventDefault();
        void closeLocalFiles().catch(fileWindowError);
      });
      child.once('closed', () => {
        if (localFileWindow === child) localFileWindow = undefined;
      });
      void child.loadURL(url).catch(error => {
        if (!child.isDestroyed()) { child.destroy(); fileWindowError(error) }
      });
    }
    const recipient = fileReceiver();
    if (recipient && fileReady.get(recipient) && !recipient.isDestroyed()) {
      reveal(recipient);
      recipient.webContents.send('mokrew/local-files-pending');
    }
  };
  sheets=installSheetWindows(primary,authorize,createWorkbenchWindow,async child=>{
    configureWorkbench(child);await child.loadURL(url);
  },flushWindow,reveal,headless,()=>finished);
  configureWorkbench(primary);
  primary.on('close', event => {
    if (finished) return;
    event.preventDefault();
    if(sheets?.children.size){void sheets.hidePrimary().catch(fileWindowError);return}
    void shutdown();
  });
  primary.on('session-end', () => { void shutdown(true) });
  primary.on('closed', () => { window = undefined });
  await primary.loadURL(url);
  notifyFiles();
}

app.on('open-file', (event, path) => {
  event.preventDefault();
  enqueueFiles([path]);
});
prepareDesktopData();
const launchFiles = fileArguments(process.argv.slice(process.defaultApp ? 2 : 1), process.cwd());
if (app.requestSingleInstanceLock({ files: launchFiles })) {
  enqueueFiles(launchFiles);
  app.on('second-instance', (_event, _args, _directory, data: unknown) => {
    const paths = data && typeof data === 'object' && 'files' in data ? data.files : undefined;
    if (!enqueueFiles(paths) && window && !closing) reveal(window);
  });
  void app.whenReady().then(launch).catch(error => {
    if (app.commandLine.hasSwitch('headless')) process.stderr.write(errorText(error) + '\n');
    else dialog.showErrorBox('mokrew', errorText(error));
    return shutdown();
  });
} else {
  finished = true;
  app.quit();
}

async function shutdown(system = false): Promise<void> {
  if (closing || finished) return;
  closing = true;
  const owner=BrowserWindow.getFocusedWindow();
  if (!system && !headless && owner && (owner===window || owner===localFileWindow) && owner.isVisible()) {
    try {
      const proceed=await owner.webContents.executeJavaScript('window.confirmMokrewWordExit?.()');
      if(proceed===false){closing=false;return}
    } catch(error) {
      closing=false;
      process.stderr.write(errorText(error)+'\n');
      return;
    }
  }
  if (!system && !headless && window && !window.isDestroyed() && await runtime?.exitAffectsOthers()) {
    const answer = await dialog.showMessageBox(window, { type: 'question', buttons: ['取消', '停止运行端并退出'],
      defaultId: 0, cancelId: 0, message: '退出桌面将停止它启动的运行端',
      detail: '正在运行的任务会中断，其他连接到此运行端的客户端会断开。' });
    if (answer.response !== 1) { closing = false; return }
  }
  try {
    const flush = Promise.allSettled([flushWindow(window), flushWindow(localFileWindow), ...[...(sheets?.children.keys()??[])].map(flushWindow)]);
    await Promise.race([flush, delay(1500)]);
    await runtime?.close();
  } catch (error) {
    process.stderr.write(errorText(error) + '\n');
  } finally {
    finished = true;
    app.quit();
  }
}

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
  if (finished) return;
  event.preventDefault();
  void shutdown();
});
