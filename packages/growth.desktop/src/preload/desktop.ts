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
import { contextBridge, ipcRenderer, webFrame, webUtils } from 'electron';
import type { IpcRendererEvent } from 'electron';
import type { DesktopBridge, DesktopUpdate, DesktopTab, WordWindow, WordWindowRequest } from '@mokrew/contracts/desktop-bridge';
import { connection, notify, request } from './ipc.js';
import { finite, flag, optionalText, record, text } from '../values.js';
import { displays, grammar, pictures, printers, reveal, savePath, sheetPosition, sheetWindows, spelling, strings, wordWindows } from './replies.js';

if (process.platform === 'win32') {
  const appearance = notify<[chinese: boolean, theme: string]>('mokrew/window-appearance');
  window.addEventListener('DOMContentLoaded', () => {
    const root = document.documentElement;
    const sync = () => {
      const theme = root.dataset.themePreference;
      if (theme) void appearance(root.lang.startsWith('zh'), theme);
    };
    new MutationObserver(sync).observe(root, { attributeFilter: ['lang', 'data-theme-preference'] });
    sync();
  }, { once: true });
}

type Locate = [action: 'locate', tab: Partial<DesktopTab>];
type Manage = WordWindowRequest<DesktopTab>;
const locate = request<Locate, boolean>('mokrew/word-workspace', flag);
const manage = request<Manage, WordWindow[]>('mokrew/word-workspace', wordWindows);
function wordWorkspace(...args: Locate): Promise<boolean>;
function wordWorkspace(...args: Manage): Promise<WordWindow[]>;
function wordWorkspace(...args: Locate | Manage) {
  return args[0] === 'locate' ? locate(...args) : manage(...args);
}

function listen(channel: string, handle: (...args: unknown[]) => void) {
  const listener = (_event: IpcRendererEvent, ...args: unknown[]) => handle(...args);
  ipcRenderer.on(channel, listener);
  return () => { ipcRenderer.removeListener(channel, listener); };
}

const validWord = (word: unknown): word is string =>
  typeof word === 'string' && word.length <= 128 && /^\p{L}[\p{L}\p{M}\p{N}'’\-]*$/u.test(word);
const suggestions = request<[word: string, language: string], string[]>('mokrew/word-spelling', strings);
const spell = request('mokrew/check-spelling', spelling);
const startCapture = request<[hide: boolean], string | undefined>('mokrew/capture-screen', optionalText);
const endCapture = request('mokrew/capture-screen-end',
  (value): value is 'closed' | 'cancelled' | undefined => value === undefined || value === 'closed' || value === 'cancelled');

// Chromium exposes grabFrame on ImageCapture. Some DOM type libraries only include the photo APIs.
function canGrabFrame(capture: ImageCapture): capture is ImageCapture & { grabFrame(): Promise<ImageBitmap> } {
  return 'grabFrame' in capture && typeof capture.grabFrame === 'function';
}

const bridge: DesktopBridge<DesktopTab> = {
  connection,
  checkApplicationUpdate: request<[], DesktopUpdate>('mokrew/check-application-update', (value): value is DesktopUpdate =>
    record(value) && text(value.version) && (value.build === undefined || finite(value.build))
    && (value.status === undefined || value.status === 'dev' || value.status === 'stable')
    && text(value.result) && ['current', 'available', 'unknown', 'offline', 'unavailable'].includes(value.result)
    && (value.update === undefined || record(value.update) && text(value.update.version)
      && (value.update.status === 'dev' || value.update.status === 'stable'))),
  wordWorkspace,
  onWordWorkspace: (update, activate) => {
    listen('mokrew/word-links', links => { if (wordWindows(links)) update(links); });
    listen('mokrew/word-activate', resource => { if (resource === null || text(resource)) activate(resource); });
  },
  sheetWindow: request('mokrew/sheet-window', sheetWindows),
  onSheetScroll: (scroll, link) => {
    const position = listen('mokrew/sheet-scroll', value => { if (sheetPosition(value)) scroll(value); });
    const state = listen('mokrew/sheet-links', value => { if (sheetWindows(value)) link(value); });
    return () => { position(); state(); };
  },
  ...(process.platform === 'darwin' ? {
    setPresentationMenu: notify('mokrew/presentation-menu'),
    onPresentationCommand: callback => listen('mokrew/presentation-command', (token, id) => {
      if (text(token) && text(id)) callback(token, id);
    }),
    publishWordMenu: notify('mokrew/word-menu'),
    onWordMenu: handler => listen('mokrew/word-menu-command', (token, version, index) => {
      if (text(token) && finite(version) && finite(index)) handler(token, version, index);
    }),
    convertChinese: request('mokrew/convert-chinese', strings),
    checkWordGrammar: request('mokrew/check-word-grammar', grammar),
  } : {}),
  localFilePath: file => webUtils.getPathForFile(file),
  revealWorkbook: request('mokrew/reveal-workbook', flag),
  openLocalFiles: notify('mokrew/open-local-files'),
  prepareFileWindow: notify('mokrew/file-window-prepare'),
  fileWindowReady: notify('mokrew/file-window-ready'),
  restartGrowth: notify('mokrew/growth-restart'),
  reserveGrowthWindow: request<[], string>('mokrew/growth-window',
    (value): value is string => text(value) && /^mokrew-growth-[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/u.test(value)),
  onLocalFiles: handler => { listen('mokrew/local-files-pending', () => handler()); },
  nextLocalFile: request('mokrew/next-local-file', optionalText),
  completeLocalFile: notify('mokrew/complete-local-file'),
  wordDictionaries: request('mokrew/word-dictionaries', strings),
  wordSuggestions: async (word, language) => {
    if (!validWord(word)) return [];
    return process.platform === 'darwin' ? suggestions(word, language) : webFrame.getWordSuggestions(word).slice(0, 12);
  },
  checkSpelling: async (words, language) => {
    if (!Array.isArray(words) || words.length > 96 || !words.every(validWord)) throw new Error('Invalid spelling request');
    return process.platform === 'darwin' ? spell(words, language)
      : words.filter(word => webFrame.isWordMisspelled(word)).map(word => ({ word, suggestions: webFrame.getWordSuggestions(word).slice(0, 12) }));
  },
  spellingLanguageOverride: process.platform === 'darwin',
  wordPrinters: request('mokrew/word-printers', printers),
  wordPrint: request('mokrew/word-print', flag),
  wordWindow: request('mokrew/word-window', text),
  wordClip: request('mokrew/word-clip', text),
  saveSheetPictures: request('mokrew/save-sheet-pictures', pictures),
  wordPrintPdf: request('mokrew/word-print-pdf', value => value instanceof Uint8Array),
  captureScreen: async hide => {
    const token = await startCapture(hide);
    if (!token) return;
    let stream: MediaStream | undefined;
    let frame: ImageBitmap | undefined;
    let timer: ReturnType<typeof setTimeout> | undefined;
    let image: Promise<Blob> | undefined;
    let cancelled: boolean;
    try {
      // The stream never crosses the preload bridge. Release it even when the display disconnects.
      stream = await navigator.mediaDevices.getDisplayMedia({ video: true, audio: false });
      const [track] = stream.getVideoTracks();
      if (!track) throw new Error('无法读取屏幕视频轨道');
      const capture = new ImageCapture(track);
      if (!canGrabFrame(capture)) throw new Error('无法读取屏幕画面');
      frame = await Promise.race([
        capture.grabFrame(),
        new Promise<never>((_, reject) => { timer = setTimeout(() => reject(new Error('截屏超时')), 6000); }),
      ]);
      const scale = Math.min(1, 4096 / Math.max(frame.width, frame.height));
      const canvas = new OffscreenCanvas(Math.round(frame.width * scale), Math.round(frame.height * scale));
      const context = canvas.getContext('2d');
      if (!context) throw new Error('无法初始化截屏画布');
      context.drawImage(frame, 0, 0, canvas.width, canvas.height);
      image = canvas.convertToBlob({ type: 'image/png' });
    } catch {
      image = undefined;
    } finally {
      clearTimeout(timer);
      frame?.close();
      stream?.getTracks().forEach(track => track.stop());
      cancelled = await endCapture(token) === 'cancelled';
    }
    if (cancelled) return;
    if (!image) throw new Error('无法获取所选屏幕，请检查系统录屏权限或显示器连接。');
    return new Uint8Array(await (await image).arrayBuffer());
  },
  presentationRecording: notify('mokrew/presentation-recording'),
  revealWordFile: request('mokrew/reveal-word-file', reveal),
  presentationSavePath: request('mokrew/presentation-save-path', savePath),
  presentationDisplays: request('mokrew/presentation-displays', displays),
  presentationWindow: request('mokrew/presentation-window', text),
  terminalWindow: notify('mokrew/terminal-window'),
  presentBrowser: notify('mokrew/browser-present'),
};
contextBridge.exposeInMainWorld('mokrew', bridge);
