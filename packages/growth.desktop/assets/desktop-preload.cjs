const { contextBridge, ipcRenderer, webFrame, webUtils } = require('electron');
contextBridge.exposeInMainWorld('mokrew', {
  connection: () => ipcRenderer.invoke('mokrew/connection'),
  sheetWindow: (action, arg) => ipcRenderer.invoke('mokrew/sheet-window',action,arg),
  onSheetScroll: (scroll,link) => {
    const position=(_,value)=>scroll(value), state=(_,value)=>link(value);
    ipcRenderer.on('mokrew/sheet-scroll',position);
    ipcRenderer.on('mokrew/sheet-links',state);
    return ()=>{ipcRenderer.removeListener('mokrew/sheet-scroll',position);ipcRenderer.removeListener('mokrew/sheet-links',state)};
  },
  localFilePath: file => webUtils.getPathForFile(file),
  openLocalFiles: paths => ipcRenderer.invoke('mokrew/open-local-files', paths),
  prepareFileWindow: local => ipcRenderer.invoke('mokrew/file-window-prepare', local),
  fileWindowReady: local => ipcRenderer.invoke('mokrew/file-window-ready', local),
  onLocalFiles: handler => { ipcRenderer.on('mokrew/local-files-pending', () => handler()) },
  nextLocalFile: () => ipcRenderer.invoke('mokrew/next-local-file'),
  completeLocalFile: path => ipcRenderer.invoke('mokrew/complete-local-file', path),
  ...(process.platform === 'darwin' ? {
    publishWordMenu: (token,version,rows) => ipcRenderer.invoke('mokrew/word-menu',token,version,rows),
    onWordMenu: handler => {
      const listener=(_event,token,version,index)=>handler(token,version,index);
      ipcRenderer.on('mokrew/word-menu-command',listener);
      return ()=>ipcRenderer.removeListener('mokrew/word-menu-command',listener);
    },
  } : {}),
  wordDictionaries: () => ipcRenderer.invoke('mokrew/word-dictionaries'),
  wordSuggestions: async (word, language) => {
    if (typeof word !== 'string' || word.length > 128 || !/^\p{L}[\p{L}\p{M}\p{N}'’\-]*$/u.test(word)) return [];
    return process.platform === 'darwin'
      ? ipcRenderer.invoke('mokrew/word-spelling', word, language)
      : webFrame.getWordSuggestions(word).slice(0, 12);
  },
  checkSpelling: async (words, language) => {
    const valid = word => typeof word === 'string' && word.length <= 128 && /^\p{L}[\p{L}\p{M}\p{N}'’\-]*$/u.test(word);
    if (!Array.isArray(words) || words.length > 96 || !words.every(valid)) throw new Error('Invalid spelling request');
    return process.platform === 'darwin'
      ? ipcRenderer.invoke('mokrew/check-spelling', words, language)
      : words.filter(word => webFrame.isWordMisspelled(word)).map(word => ({word,suggestions:webFrame.getWordSuggestions(word).slice(0,12)}));
  },
  convertChinese: process.platform==='darwin' ? (values,traditional)=>ipcRenderer.invoke('mokrew/convert-chinese',values,traditional) : undefined,
  spellingLanguageOverride: process.platform === 'darwin',
  ...(process.platform === 'darwin' ? { checkWordGrammar: (texts, language) => ipcRenderer.invoke('mokrew/check-word-grammar', texts, language) } : {}),
  wordPrinters: () => ipcRenderer.invoke('mokrew/word-printers'),
  wordPrint: (settings, format) => ipcRenderer.invoke('mokrew/word-print', settings, format),
  wordWindow: (action,frame) => ipcRenderer.invoke('mokrew/word-window',action,frame),
  wordClip: () => ipcRenderer.invoke('mokrew/word-clip'),
  saveSheetPictures: files => ipcRenderer.invoke('mokrew/save-sheet-pictures',files),
  wordPrintPdf: () => ipcRenderer.invoke('mokrew/word-print-pdf'),
  presentationDisplays: () => ipcRenderer.invoke('mokrew/presentation-displays'),
  presentationWindow: displayId => ipcRenderer.invoke('mokrew/presentation-window', displayId),
  terminalWindow: (id, activate) => ipcRenderer.invoke('mokrew/terminal-window', id, activate),
  presentBrowser: (id, bounds) => ipcRenderer.invoke('mokrew/browser-present', id, bounds),
});
