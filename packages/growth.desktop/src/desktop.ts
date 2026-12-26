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
import { isList } from '@mokrew/contracts/field-values';
import { finite, list, record } from './values.js';
import { optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { bindWordMenu } from './word-menu.js';
import { windowsMenuLanguage } from './windows-menu.js';
import {checkPictureExport,savePictureFiles} from './sheet-picture-export.js';
import {installOfficeWindows} from './office-windows.js';
import { installGrowthWindows } from './growth-windows.js';
import { spawn } from 'node:child_process';
import { installPresentationMenu } from './presentation-menu.js';
import { wordPrintOptions } from './word-print.js';
import { randomUUID } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { mkdirSync } from 'node:fs';
import { stat } from 'node:fs/promises';
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { app, BrowserWindow, desktopCapturer, dialog, ipcMain, Menu, MenuItem, nativeTheme, screen, shell, systemPreferences } from 'electron';
import type { IpcMainInvokeEvent } from 'electron';
import { storagePaths } from '@mokrew/tree/transport';
import { installedIdentity } from '@mokrew/tree/installation';
import { checkApplicationUpdate } from './updates.js';
import { openInteractiveRuntime } from '@mokrew/tree/runtime-service';
import type { InteractiveRuntime } from '@mokrew/tree/runtime-service';
import { errorText } from '@mokrew/contracts/schema';
import { DesktopBrowser } from './browser-host.js';
import { desktopOnboarding } from './onboarding.js';
import { macConvertChinese, macCheckSpelling, macCheckWordGrammar, macWordDictionaries, macWordSuggestions } from './word-spelling.js';

const readDocumentIdentity = reader(shape({ format: text, path: optional(text) }), 'document identity');

let runtime: InteractiveRuntime | undefined;
let window: BrowserWindow | undefined;
let localFileWindow: BrowserWindow | undefined;
let officeWindows:ReturnType<typeof installOfficeWindows>|undefined;
let closing = false;
let finished = false;
const browser = new DesktopBrowser();
const pendingFiles = new Set<string>();
let notifyFiles: (() => void) | undefined;

function enqueueFiles(values: unknown): boolean {
  if (!isList(values) || closing) return false;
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
  ? window.webContents.executeJavaScript('window.flushMokrewWorkbench?.()').then(() => {}) : undefined;

function prepareDesktopData(): void {
  if (app.commandLine.hasSwitch('user-data-dir')) return;
  const profile = storagePaths().desktop;
  mkdirSync(profile, { recursive: true, mode: 0o700 });
  app.setPath('userData', profile);
  app.setPath('sessionData', profile);
}

// AppKit can show the panel, including Save as PDF, without an installed
// printer. Pass the same paged document used for export over a private pipe.
function showSlidePrintPanel(owner: BrowserWindow, pdf: Uint8Array, sheets: number): Promise<boolean> {
  if (owner.isDestroyed()) throw new Error('The presentation window was closed.');
  return new Promise((resolve, reject) => {
    const helper = spawn(fileURLToPath(new URL('./print-slides-macos', import.meta.url)), [String(sheets)],
      { stdio: ['pipe', 'ignore', 'ignore'] });
    const cancel = () => helper.kill();
    owner.once('closed', cancel);
    helper.once('error', reject);
    helper.once('close', code => {
      owner.removeListener('closed', cancel);
      if (code === 0 || code === 1) resolve(code === 0);
      else reject(new Error('Could not print the prepared slide pages.'));
    });
    helper.stdin.on('error', reject);
    helper.stdin.end(pdf);
  });
}

async function launch(onboarding: ReturnType<typeof desktopOnboarding>): Promise<void> {
  const icon = fileURLToPath(new URL('../assets/mokrew.png', import.meta.url));
  if (process.platform === 'darwin') {
    if (!app.isPackaged) app.dock?.setIcon(icon);
  } else {
    app.on('browser-window-created', (_event, owner) => {
      owner.setIcon(icon);
      if (process.platform === 'win32') {
        // Retain native menu roles, accelerators and Alt access on every window.
        owner.setAutoHideMenuBar(true);
        owner.setMenuBarVisibility(false);
      }
    });
  }
  const scope = randomUUID();
  const connection = runtime = await openInteractiveRuntime('desktop', browser, scope);
  const url = connection.url;
  if (!url) throw new Error('此运行端尚未开放 Web 入口');
  const origin = new URL(url).origin;
  const trustedFrame = (event: IpcMainInvokeEvent) => event.senderFrame && !event.senderFrame.parent
    && new URL(event.senderFrame.url).origin === origin;
  const openExternalLink = (url: string) => {
    try {
      if (['https:', 'http:', 'mailto:'].includes(new URL(url).protocol)) void shell.openExternal(url);
    } catch { /* A malformed link cannot open a native application. */ }
  };
  const webPreferences = {
    nodeIntegration: false, contextIsolation: true, sandbox: true,
    // Hidden test windows still depend on animation frames and layout updates.
    backgroundThrottling: !headless,
    // On macOS a hidden window entering native full screen can surface on a
    // user Space and race an immediate exit. Keep HTML fullscreen in the renderer.
    disableHtmlFullscreenWindowResize: headless,
  };
  // Create the workbench only after setup. Files opened during setup stay queued.
  if (connection.local && onboarding.show) {
    const area = screen.getDisplayNearestPoint(screen.getCursorScreenPoint()).workArea;
    const width = Math.min(920, area.width);
    const height = Math.min(600, area.height);
    const guide = window = new BrowserWindow({
      title: 'mokrew', width, height,
      x: area.x + Math.floor((area.width - width) / 2),
      y: area.y + Math.floor((area.height - height) / 2),
      show: false, frame: false, autoHideMenuBar: true, hasShadow: false,
      transparent: true, backgroundColor: '#00000000', thickFrame: false, roundedCorners: false,
      resizable: false, maximizable: false, fullscreenable: false,
      webPreferences: { ...webPreferences, preload: fileURLToPath(new URL('../assets/onboarding-preload.cjs', import.meta.url)) },
    });
    const { webContents } = guide;
    const completed = Promise.withResolvers<void>();
    webContents.on('will-navigate', event => event.preventDefault());
    webContents.setWindowOpenHandler(({ url }) => {
      openExternalLink(url);
      return { action: 'deny' };
    });
    webContents.ipc.handle('mokrew/connection', event => {
      if (!trustedFrame(event)) throw new Error('窗口身份无效');
      return { token: connection.token, local: true, browserHostToken: connection.desktopHostToken };
    });
    webContents.ipc.handle('mokrew/onboarding-ready', event => {
      if (trustedFrame(event) && !closing) reveal(guide);
    });
    webContents.ipc.handle('mokrew/onboarding-complete', event => {
      if (!trustedFrame(event) || closing) throw new Error('窗口身份无效');
      onboarding.complete();
      completed.resolve();
    });
    guide.on('close', event => {
      if (finished) return;
      event.preventDefault();
      void shutdown();
    });
    guide.on('session-end', () => { void shutdown(true) });
    await guide.loadURL(url);
    await completed.promise;
    if (closing || finished) return;
  }
  const createWorkbenchWindow = () => new BrowserWindow({
    title: 'mokrew', width: 1240, height: 830, minWidth: 440, minHeight: 340,
    show: false,
    backgroundColor: '#2f2f2f',
    webPreferences: {
      ...webPreferences,
      preload: fileURLToPath(new URL('../assets/desktop-preload.cjs', import.meta.url)),
    },
  });
  // Create the next window before destroying the guide to avoid window-all-closed.
  const primary = createWorkbenchWindow();
  window?.destroy();
  window = primary;
  if (process.platform === 'win32') {
    const localize = windowsMenuLanguage(Menu);
    ipcMain.handle('mokrew/window-appearance', (event, chinese: unknown, theme: unknown) => {
      if (primary.isDestroyed() || event.sender !== primary.webContents || !trustedFrame(event)) return;
      if (typeof chinese !== 'boolean' || (theme !== 'light' && theme !== 'dark' && theme !== 'system')) return;
      nativeTheme.themeSource = theme;
      localize(chinese);
    });
  }
  if (app.isPackaged && process.platform === 'darwin') {
    const menu = Menu.getApplicationMenu() ?? Menu.buildFromTemplate([{ role: 'appMenu' }, { role: 'editMenu' }, { role: 'windowMenu' }]);
    menu.append(new MenuItem({ label: '工具', submenu: [{ label: '安装命令行入口', click: () => { void installCli() } }] }));
    Menu.setApplicationMenu(menu);
  }
  const authorize = (event: IpcMainInvokeEvent): BrowserWindow => {
    const owner = [window, localFileWindow,...(officeWindows?.children.keys()??[])].find(candidate => candidate && !candidate.isDestroyed() && candidate.webContents === event.sender);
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
      delete view.original;
      child.setBounds({x:x+Math.round(width*.22),y:y+45,width:Math.round(width*.66),height:Math.max(340,height-100)});
    }else if(action==='tile'||action==='stack'||action==='cascade'){
      view.original??=owner.getBounds();
      const [minWidth = 0, minHeight = 0] = owner.getMinimumSize();
      const dx = action === 'tile' ? Math.max(minWidth, Math.floor(width / 2)) : action === 'stack' ? 0 : 42;
      const dy = action === 'stack' ? Math.max(minHeight, Math.floor(height / 2)) : action === 'tile' ? 0 : 42;
      owner.setBounds({ x, y, width: action === 'tile' ? dx : width - dx, height: action === 'stack' ? dy : height - dy });
      child.setBounds({ x: x + dx, y: y + dy, width: width - dx, height: height - dy });
    }else throw new Error('无效的窗口操作');
    return frame;
  });
  // The renderer can only request the visible selection inside a DOCX sheet.
  // Never enumerate displays, read another window, or accept caller-supplied desktop coordinates.
  ipcMain.handle('mokrew/word-clip',async event=>{
    authorize(event);
    const rect: unknown = await event.sender.executeJavaScript(`(()=>{
      const page=document.querySelector('.document-pane .document-body .office-page[data-word-section][data-word-clip]');
      if(!page)return null;
      const body=page.closest('.document-body').getBoundingClientRect(),paper=page.getBoundingClientRect();
      const [l,t,r,b]=JSON.parse(page.dataset.wordClip);
      const x=Math.ceil(Math.max(l,body.left,paper.left,0)),y=Math.ceil(Math.max(t,body.top,paper.top,0));
      return {x,y,width:Math.floor(Math.min(r,body.right,paper.right,innerWidth)-x),
        height:Math.floor(Math.min(b,body.bottom,paper.bottom,innerHeight)-y)};
    })()`);
    if(!record(rect) || !finite(rect.x) || !finite(rect.y) || !finite(rect.width) || !finite(rect.height)
      || !Object.values(rect).every(Number.isSafeInteger) || rect.width<3 || rect.height<3 || rect.width*rect.height>16000000)
      throw new Error('请在文档纸面内重新选择取景范围');
    authorize(event);
    const image=await event.sender.capturePage({ x: rect.x, y: rect.y, width: rect.width, height: rect.height });
    if(image.isEmpty())throw new Error('无法读取当前文档画面');
    return image.toPNG().toString('base64');
  });
  let presentationWindow: { owner: BrowserWindow; frameName: string; displayId: number; expires: number } | undefined;
  const terminalWindows = new Map<string, { child: BrowserWindow; owner: BrowserWindow }>();
  const fileReady = new Map<BrowserWindow, boolean>();
  let promptingRestart = false;
  ipcMain.handle('mokrew/growth-restart', async (event, revision: unknown, english: unknown) => {
    if (authorize(event) !== primary || !connection.local || !fileReady.get(primary)
      || !finite(revision) || !Number.isSafeInteger(revision) || typeof english !== 'boolean') {
      throw new Error('只能在本机主窗口确认扩展重启');
    }
    if (closing || finished || promptingRestart || headless) return;
    promptingRestart = true;
    try {
      if (!connection.prepareGrowthRestart) {
        await dialog.showMessageBox(primary, { type: 'info', message: english ? 'Changes saved' : '扩展变更已保存',
          detail: english ? 'Restart the runtime from the client that started it. Your session will resume then.'
            : '此运行端由其他入口启动。请从原入口重启运行端，之后会话将继续。' });
        return;
      }
      const plan = await connection.prepareGrowthRestart(revision);
      const answer = await dialog.showMessageBox(primary, {
        type: 'question', defaultId: 0, cancelId: 0, noLink: true,
        buttons: english ? ['Later', 'Restart now'] : ['稍后重启', '立即重启'],
        message: english ? 'Restart Mokrew to apply extension changes?' : '重启 Mokrew 使扩展变更生效？',
        detail: plan.ids.join(', ') + '\n\n' + (english
          ? 'Mokrew will save your workbench and resume pending verification. Running terminal processes may stop and other clients will disconnect. Choose Later to keep working and apply changes on the next runtime start.'
          : '将保存工作台，重启后继续验证。正在执行的终端命令可能中断，其他客户端会断开连接。选择「稍后重启」将保留当前状态，变更在下次启动运行端时生效。'),
      });
      if (answer.response !== 1 || closing || finished || !fileReady.get(primary)) return;
      await shutdown(false, async () => {
        if (!fileReady.get(primary)) throw new Error('运行端已切换，已取消重启');
        await plan.stop();
      });
    } finally { promptingRestart = false }
  });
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
  // Only the requesting workbench's main frame can consume this short-lived
  // intent. A separate native confirmation precedes either video source.
  type Capture = {
    mode:'capture'; expires:number; token:string; hidden:boolean; cancelled:boolean; hideWindow:boolean;
    restore?: ReturnType<typeof setTimeout>;
  };
  const recordingIntent = new WeakMap<BrowserWindow, { mode: 'show' | 'screen'; expires: number } | Capture>();
  const capturing = new WeakMap<BrowserWindow,Capture>();
  function finishCapture(owner:BrowserWindow,capture:Capture) {
    if (capturing.get(owner)!==capture) return;
    capturing.delete(owner);
    if(recordingIntent.get(owner)===capture) recordingIntent.delete(owner);
    clearTimeout(capture.restore);
    if(capture.hidden && !owner.isDestroyed()) {owner.show();owner.focus()}
  }
  ipcMain.handle('mokrew/presentation-recording', (event, mode: unknown) => {
    const owner = authorize(event);
    if (mode !== 'show' && mode !== 'screen') throw new Error('无效的录制来源');
    recordingIntent.set(owner, { mode, expires: Date.now() + 5000 });
  });
  primary.webContents.session.setDisplayMediaRequestHandler((request, respond) => {
    const owner = [primary, localFileWindow,...(officeWindows?.children.keys()??[])].find(candidate => candidate && !candidate.isDestroyed()
      && candidate.webContents.mainFrame === request.frame);
    const valid = () => owner && !owner.isDestroyed() && request.frame && !request.frame.detached
      && owner.webContents.mainFrame === request.frame && !request.frame.parent
      && request.frame.url.startsWith(origin + '/');
    const intent = owner && recordingIntent.get(owner);
    if (owner) recordingIntent.delete(owner);
    if (!owner || !intent || !valid() || intent.expires < Date.now() || !request.userGesture
      || request.audioRequested || !request.videoRequested) { respond(null); return }
    void (async () => {
      if (intent.mode==='capture') {
        if (process.platform==='darwin') {
          const status=systemPreferences.getMediaAccessStatus('screen');
          if (status==='denied'||status==='restricted') {
            // macOS can report denied before this application has asked for
            // access for the first time. Never request it implicitly.
            const blocked=status==='restricted';
            const result=await dialog.showMessageBox(owner,{
              type:'warning', title:'屏幕截图', message:blocked?'系统已限制屏幕录制':'尚未获得屏幕录制权限',
              detail:(intent.hideWindow?'截取时将暂时隐藏当前窗口。':'截图会包含当前窗口。')+
                (blocked?'请联系设备管理员。':'如已拒绝，请在系统设置的隐私与安全性中允许屏幕录制。'),
              buttons:blocked?['取消']:['取消','请求系统权限'],defaultId:0,cancelId:0,noLink:true,
            });
            if (blocked||result.response!==1||!valid()||capturing.get(owner)!==intent) {
              intent.cancelled=true;
              return null;
            }
          }
        }
        // Display labels and dimensions do not contain screenshots. Obtain a
        // video source only after the user explicitly chooses a display.
        const displays=screen.getAllDisplays();
        const choice=await dialog.showMessageBox(owner,{
          type:'question', title:'屏幕截图',message:'允许截取一次所选屏幕？',
          detail:(intent.hideWindow?'截取时将暂时隐藏当前窗口。':'截图会包含当前窗口。')+
            '截取后可选择区域或识别文字，确认插入前不会更改文稿。',
          buttons:['取消',...displays.map((d,i)=>(d.label||'屏幕 '+(i+1))+' ('+d.size.width+' × '+d.size.height+')')],
          defaultId:0,cancelId:0,noLink:true,
        });
        const selected=displays[choice.response-1];
        if (!selected) {intent.cancelled=true;return null}
        const validCapture=()=>valid() && capturing.get(owner)===intent &&
          screen.getAllDisplays().some(d=>d.id===selected.id);
        if (!validCapture())return null;
        const sources=await desktopCapturer.getSources({types:['screen'],thumbnailSize:{width:0,height:0},fetchWindowIcons:false});
        const video=sources.find(source=>source.display_id===String(selected.id)) ??
          (sources.length===1 && displays.length===1 && !sources[0]?.display_id ? sources[0] : undefined);
        if(!video || !validCapture())return null;
        if(intent.hideWindow) {
          intent.hidden=true;
          owner.hide();
          intent.restore=setTimeout(()=>finishCapture(owner,intent),9000);
        }
        await delay(intent.hideWindow?350:150);
        return validCapture()?{video}:null;
      }
      const show = intent.mode === 'show';
      const sources = show ? [] : await desktopCapturer.getSources({ types: ['screen'], thumbnailSize: { width: 0, height: 0 } });
      if (!valid() || !show && !sources.length) return null;
      const choice = await dialog.showMessageBox(owner, {
        type: 'question', title: show ? '演讲实录' : '屏幕录制',
        message: show ? '允许录制此窗口中的放映区域？' : '选择要分享的屏幕',
        detail: show ? '停止放映时结束录制，可预览、保存或放弃。' : '下一步会预览整个所选屏幕。确认区域并开始后才会录制。',
        buttons: show ? ['取消', '允许录制放映'] : ['取消', ...sources.map(source => {
          const display = screen.getAllDisplays().find(item=>String(item.id)===source.display_id);
          return display ? (display.label || source.name)+' ('+display.size.width+' × '+display.size.height+')' : source.name;
        })],
        cancelId: 0, defaultId: 0, noLink: true,
      });
      if (!valid() || choice.response < 1) return null;
      if (show) return request.frame ? { video: request.frame } : null;
      const video = sources[choice.response - 1];
      if (!video || video.display_id && !screen.getAllDisplays().some(item=>String(item.id)===video.display_id)) return null;
      return {video};
    })().then(respond, () => respond(null));
  });
  ipcMain.handle('mokrew/capture-screen', (event,hideWindow:unknown)=>{
    const owner=authorize(event);
    if (typeof hideWindow!=='boolean' || !owner.isFocused())return;
    const prior=capturing.get(owner);
    if (prior) {
      if (prior.expires>Date.now())return;
      finishCapture(owner,prior);
    }
    const capture:Capture={mode:'capture',token:randomUUID(),expires:Date.now()+5000,hideWindow,hidden:false,cancelled:false};
    recordingIntent.set(owner,capture);
    capturing.set(owner,capture);
    return capture.token;
  });
  ipcMain.handle('mokrew/capture-screen-end',(event,token:unknown)=>{
    const owner=authorize(event);
    const capture=capturing.get(owner);
    if (!capture || token!==capture.token)return;
    finishCapture(owner,capture);
    if (capture.cancelled)return 'cancelled';
    if (process.platform==='darwin' && ['denied','restricted'].includes(systemPreferences.getMediaAccessStatus('screen'))) {
      throw new Error('无法截取屏幕，请在系统设置中检查屏幕录制权限。');
    }
    return 'closed';
  });
  ipcMain.handle('mokrew/reveal-word-file', async (event, id: unknown) => {
    const owner = authorize(event);
    if (!connection.local || !fileReady.get(owner) || typeof id !== 'string' || !id) throw new Error('当前窗口不能查看本机路径');
    // Only the local document session can supply a path to the system file browser.
    const doc = await connection.client.call('document.status', { id }).then(readDocumentIdentity);
    if (doc.format !== 'docx') throw new Error('请输入文字文稿标识');
    if (!doc.path) return 'unsaved';
    if (!isAbsolute(doc.path) || !/^\.do[ct][xm]$/iu.test(extname(doc.path)) ||
        !await stat(doc.path).then(file => file.isFile(), () => false)) return 'missing';
    if (!fileReady.get(owner) || authorize(event) !== owner) throw new Error('窗口已关闭');
    shell.showItemInFolder(doc.path);
    return 'shown';
  });
  const choosingPresentationPath = new Set<BrowserWindow>();
  ipcMain.handle('mokrew/presentation-save-path', async (event, candidate: unknown, chinese: unknown) => {
    const owner = authorize(event);
    if (!connection.local || !fileReady.get(owner) || choosingPresentationPath.has(owner)) throw new Error('当前窗口不能选择本机路径');
    if (typeof candidate !== 'string' || !isAbsolute(candidate) || candidate.includes('\0')
      || !/^\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(extname(candidate))) throw new Error('演示文稿另存路径无效');
    const extension = extname(candidate).slice(1).toLowerCase();
    choosingPresentationPath.add(owner);
    try {
      const result = await dialog.showSaveDialog(owner, {
        title: chinese === true ? '演示文稿另存为' : 'Save Presentation As',
        message: chinese === true ? '请选择新文件名，已有的其他文件不会被覆盖。' : 'Choose a new name. Other existing files will not be overwritten.',
        defaultPath: candidate,
        filters: [{ name: extension.toUpperCase(), extensions: [extension] }],
        properties: ['createDirectory', 'showOverwriteConfirmation'],
      });
      if (result.canceled || !result.filePath || !fileReady.get(owner) || authorize(event) !== owner) return null;
      if (extname(result.filePath).toLowerCase() !== '.' + extension) throw new Error('另存路径须使用相同格式');
      // The workbench still authorizes and saves the document via its original owner and revision.
      return { directory: dirname(result.filePath), name: basename(result.filePath) };
    } finally {
      choosingPresentationPath.delete(owner);
    }
  });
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
  const presentationMenu=installPresentationMenu(installCli);
  ipcMain.handle('mokrew/presentation-menu',(event,payload:unknown)=>presentationMenu(authorize(event),payload));
  ipcMain.handle('mokrew/check-application-update', event => {
    authorize(event);
    return checkApplicationUpdate(installedIdentity(), app.getPath('userData'));
  });
  ipcMain.handle('mokrew/connection', event => {
    const terminal = [...terminalWindows.values()].find(item => item.child.webContents === event.sender);
    const owner = terminal && trustedFrame(event) ? terminal.owner : authorize(event);
    return { token: connection.token, local: connection.local,officeWindow:officeWindows?.children.get(owner),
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
  ipcMain.handle('mokrew/reveal-workbook',async(event,scope:unknown)=>{
    const owner=authorize(event);
    if(headless||!connection.local||!fileReady.get(owner)||!record(scope))return false;
    const {id,workspace,session,homeWorkspace}=scope;
    if(typeof id!=='string'||[workspace,session,homeWorkspace].some(x=>x!==undefined&&typeof x!=='string'))return false;
    // Resolve the opened file through the owning runtime, never a renderer-provided filesystem path.
    const current=await connection.client.call('document.status',{id,workspace,session,homeWorkspace}).then(readDocumentIdentity);
    if(!fileReady.get(owner)||owner.isDestroyed()||authorize(event)!==owner||current.format!=='xlsx'||
        !current.path||!isAbsolute(current.path)||extname(current.path).toLowerCase()!=='.xlsx')return false;
    shell.showItemInFolder(current.path);
    return true;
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
  const preparedPrintOutput = (owner: BrowserWindow, scope: 'word' | 'pdf' | 'slide' | 'all') => owner.webContents.executeJavaScript(`
    (() => Boolean((${scope === 'word' || scope === 'all'} && document.querySelector('.word-print-preview[open]')
      && document.body.querySelector(':scope > .word-print-export > .print-page > .word-print-paper'))
      || (${scope === 'all'} && document.querySelector('.spreadsheet-print-preview[open],.sheet-print-output[open]')
        && document.body.querySelector(':scope > .sheet-print-export > .print-page > .sheet-paper-surface'))
      || (${scope === 'all'} && document.querySelector('dialog.pptx-publish[open][data-exporting]')
        && document.body.querySelector(':scope > .slide-print-export > .print-page > .office-slide-print-paper'))
      || (${scope === 'slide' || scope === 'all'} && document.querySelector('.office-slide-print-preview[open]')
        && document.body.querySelector(':scope > .slide-print-export > .print-page > .office-slide-print-paper'))
      || (${scope === 'pdf' || scope === 'all'} && document.querySelector('.pdf-print-preview[open]')
        && document.body.querySelector(':scope > .pdf-print-export > .print-page > .pdf-print-surface'))))()
  `).then((ready: unknown) => ready === true);
  ipcMain.handle('mokrew/word-printers', async event => {
    authorize(event);
    return (await event.sender.getPrintersAsync()).map(({ name, displayName }) => ({ name, displayName }));
  });
  ipcMain.handle('mokrew/word-print', async (event, value: unknown, format: unknown) => {
    const owner = authorize(event);
    const scope = format === 'pdf' || format === 'slide' ? format : 'word';
    if (printing) throw new Error('A print operation is already in progress.');
    printing = true;
    try {
      if (!await preparedPrintOutput(owner, scope)) throw new Error('The document print preview is unavailable.');
      const opts = wordPrintOptions(value, await event.sender.getPrintersAsync());
      if (scope === 'slide') {
        const sizes: unknown = await event.sender.executeJavaScript(`
          Array.from(document.querySelectorAll('body > .slide-print-export > .print-page'), sheet =>
            [parseFloat(sheet.style.width), parseFloat(sheet.style.minHeight)])
        `);
        const validSizes = list((row: unknown): row is [number, number] =>
          isList(row) && row.length === 2 && row.every(finite));
        if (!validSizes(sizes)) throw new Error('The slide print preview has invalid paper sizes.');
        const paper = sizes[0];
        if (!paper || !paper.every(side => Number.isFinite(side) && side > 0)
          || sizes.some(([width,height]) => width !== paper[0] || height !== paper[1])) {
          throw new Error('The slide print preview has no consistent paper size.');
        }
        if (process.platform === 'darwin' && !opts.silent) {
          const pdf = await event.sender.printToPDF({ printBackground: true, preferCSSPageSize: true });
          return await showSlidePrintPanel(owner, pdf, sizes.length);
        }
        const micronsPerPixel = 25_400 / 96;
        opts.pageSize = { width: Math.round(paper[0] * micronsPerPixel), height: Math.round(paper[1] * micronsPerPixel) };
      }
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
    if (!record(area)) return;
    const { x, y, width, height } = area;
    if (typeof x !== 'number' || typeof y !== 'number' || typeof width !== 'number' || typeof height !== 'number'
      || ![x, y, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return;
    browser.present(id, { x, y, width, height });
  });
  const configureWorkbench = (owner: BrowserWindow): void => {
    const contents = owner.webContents;
    const growthWindows = installGrowthWindows(owner, event => !closing && !finished && authorize(event) === owner, headless);
    let openingAudience: { frameName: string; displayId: number } | undefined;
    contents.on('did-start-navigation', (_event, _url, inPage, mainFrame) => {
      if (mainFrame && !inPage) fileReady.delete(owner);
    });
    contents.on('will-navigate', (event, destination) => {
      if (new URL(destination).origin !== origin) event.preventDefault();
    });
    contents.on('did-create-window', (child, details) => {
      if (growthWindows.attach(child, details)) return;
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
      if (details.frameName !== openingAudience?.frameName || details.url !== 'about:blank') return;
      const { displayId } = openingAudience;
      openingAudience = undefined;
      const disconnect = (_event: Electron.Event, display: Electron.Display) => {
        if (display.id === displayId && !child.isDestroyed()) child.close();
      };
      screen.on('display-removed', disconnect);
      child.once('closed', () => screen.off('display-removed', disconnect));
      const screenForAudience = screen.getAllDisplays().find(display => display.id === displayId);
      if (!screenForAudience) child.close();
      else if (!headless) {
        child.setBounds(screenForAudience.bounds);
        child.show();
        if (process.platform === 'darwin') child.setSimpleFullScreen(true);
      }
    });
    contents.setWindowOpenHandler(details => {
      const growth = growthWindows.open(details);
      if (growth) return growth;
      const { url, frameName } = details;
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
        if (display && Date.now() <= reservation.expires) {
          openingAudience = { frameName, displayId: display.id };
          return { action: 'allow', overrideBrowserWindowOptions: {
            ...display.bounds, frame: false, backgroundColor: '#2f2f2f', show: false,
            webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true },
          } };
        }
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
      void child.loadURL(url).catch((error: unknown) => {
        if (!child.isDestroyed()) { child.destroy(); fileWindowError(error) }
      });
    }
    const recipient = fileReceiver();
    if (recipient && fileReady.get(recipient) && !recipient.isDestroyed()) {
      reveal(recipient);
      recipient.webContents.send('mokrew/local-files-pending');
    }
  };
  officeWindows=installOfficeWindows(primary,authorize,createWorkbenchWindow,async child=>{
    configureWorkbench(child);await child.loadURL(url);
  },flushWindow,reveal,headless,()=>finished);
  configureWorkbench(primary);
  primary.on('close', event => {
    if (finished) return;
    event.preventDefault();
    if(officeWindows?.children.size){void officeWindows.hidePrimary().catch(fileWindowError);return}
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
  const onboarding = desktopOnboarding(app.getPath('userData'), process.env.MOKREW_ONBOARDING ?? (headless ? '0' : 'auto'));
  enqueueFiles(launchFiles);
  app.on('second-instance', (_event, _args, _directory, data: unknown) => {
    const paths = data && typeof data === 'object' && 'files' in data ? data.files : undefined;
    if (!enqueueFiles(paths) && window && !closing) reveal(window);
  });
  void app.whenReady().then(() => launch(onboarding)).catch((error: unknown) => {
    if (app.commandLine.hasSwitch('headless')) process.stderr.write(errorText(error) + '\n');
    else dialog.showErrorBox('mokrew', errorText(error));
    return shutdown();
  });
} else {
  finished = true;
  app.quit();
}

async function shutdown(system = false, restart?: () => Promise<void>): Promise<void> {
  if (closing || finished) return;
  closing = true;
  const owner=BrowserWindow.getFocusedWindow();
  const wordChildren=[...(officeWindows?.children??[])].filter(([,frame])=>frame.kind==='word').map(([w])=>w);
  const targets=new Set([owner,...wordChildren,...(wordChildren.length || restart ? [window,localFileWindow] : [])]);
  if (!system && !headless) for(const target of targets) {
    if(!target||target.isDestroyed()||target!==window&&target!==localFileWindow&&!wordChildren.includes(target))continue;
    if(!target.isVisible()&&!wordChildren.length&&!restart)continue;
    try {
      if(!target.isFocused())reveal(target);
      const proceed: unknown = await target.webContents.executeJavaScript('window.confirmMokrewWordExit?.()');
      if(proceed===false){closing=false;return}
    } catch(error) {
      closing=false;
      process.stderr.write(errorText(error)+'\n');
      return;
    }
  }
  if (restart) {
    try {
      // Restart is optional. Never use the best-effort quit timeout for a requested restart.
      const windows = [window, localFileWindow, ...(officeWindows?.children.keys() ?? [])];
      await Promise.all(windows.map(async target => {
        if (!target || target.isDestroyed()) return;
        await target.webContents.executeJavaScript('window.flushMokrewWorkbench(true)').then(() => {});
      }));
      await restart();
      app.relaunch();
      finished = true;
      app.quit();
    } catch (error) {
      closing = false;
      throw error;
    }
    return;
  }
  if (!system && !headless && window && !window.isDestroyed() && await runtime?.exitAffectsOthers()) {
    const answer = await dialog.showMessageBox(window, { type: 'question', buttons: ['取消', '停止运行端并退出'],
      defaultId: 0, cancelId: 0, message: '退出桌面将停止它启动的运行端',
      detail: '正在运行的任务会中断，其他连接到此运行端的客户端会断开。' });
    if (answer.response !== 1) { closing = false; return }
  }
  try {
    const flush = Promise.allSettled([flushWindow(window), flushWindow(localFileWindow), ...[...(officeWindows?.children.keys()??[])].map(flushWindow)]);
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
    const registration: unknown = await import(pathToFileURL(join(app.getAppPath(), 'cli-registration.mjs')).href);
    if (!record(registration) || typeof registration.registerCli !== 'function') throw new Error('命令行入口不可用');
    const directory: unknown = registration.registerCli(join(process.resourcesPath, 'bin'));
    if (typeof directory !== 'string') throw new Error('无效的命令行安装目录');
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
