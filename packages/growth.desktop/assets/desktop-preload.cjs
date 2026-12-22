const { contextBridge, ipcRenderer, webFrame, webUtils } = require('electron');
contextBridge.exposeInMainWorld('mokrew', {
  connection: () => ipcRenderer.invoke('mokrew/connection'),
  completeOnboarding: () => ipcRenderer.invoke('mokrew/onboarding-complete'),
  wordWorkspace: (action,arg)=>ipcRenderer.invoke('mokrew/word-workspace',action,arg),
  onWordWorkspace: (update,activate)=>{
    ipcRenderer.on('mokrew/word-links',(_,links)=>update(links));
    ipcRenderer.on('mokrew/word-activate',(_,resource)=>activate(resource));
  },
  sheetWindow: (action, arg) => ipcRenderer.invoke('mokrew/sheet-window',action,arg),
  onSheetScroll: (scroll,link) => {
    const position=(_,value)=>scroll(value), state=(_,value)=>link(value);
    ipcRenderer.on('mokrew/sheet-scroll',position);
    ipcRenderer.on('mokrew/sheet-links',state);
    return ()=>{ipcRenderer.removeListener('mokrew/sheet-scroll',position);ipcRenderer.removeListener('mokrew/sheet-links',state)};
  },
  ...(process.platform==='darwin'?{
    setPresentationMenu: value=>ipcRenderer.invoke('mokrew/presentation-menu',value),
    onPresentationCommand: callback=>{
      const listener=(_event,token,id)=>callback(token,id);
      ipcRenderer.on('mokrew/presentation-command',listener);
      return ()=>ipcRenderer.removeListener('mokrew/presentation-command',listener);
    },
  }:{}),
  localFilePath: file => webUtils.getPathForFile(file),
  revealWorkbook: scope => ipcRenderer.invoke('mokrew/reveal-workbook',scope),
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
  captureScreen: async hide => {
    const token = await ipcRenderer.invoke('mokrew/capture-screen',hide);
    if (!token) return;
    let stream, frame, timer, image, cancelled;
    try {
      // The stream never crosses the preload bridge. Stop it after one frame,
      // including on a decode error or when the chosen display disconnects.
      stream = await navigator.mediaDevices.getDisplayMedia({video:true,audio:false});
      const [track] = stream.getVideoTracks();
      frame = await Promise.race([
        new ImageCapture(track).grabFrame(),
        new Promise((_,reject)=>{ timer=setTimeout(()=>reject(new Error('截屏超时')),6000) }),
      ]);
      const scale = Math.min(1,4096/Math.max(frame.width,frame.height));
      const canvas = new OffscreenCanvas(Math.round(frame.width*scale),Math.round(frame.height*scale));
      canvas.getContext('2d').drawImage(frame,0,0,canvas.width,canvas.height);
      image = canvas.convertToBlob({type:'image/png'});
    } catch {
      image = undefined;
    } finally {
      clearTimeout(timer);
      frame?.close();
      stream?.getTracks().forEach(track=>track.stop());
      cancelled = await ipcRenderer.invoke('mokrew/capture-screen-end',token)==='cancelled';
    }
    if (cancelled) return;
    if (!image)throw new Error('无法获取所选屏幕，请检查系统录屏权限或显示器连接。');
    return new Uint8Array(await (await image).arrayBuffer());
  },
  presentationRecording: mode => ipcRenderer.invoke('mokrew/presentation-recording', mode),
  revealWordFile: id => ipcRenderer.invoke('mokrew/reveal-word-file', id),
  presentationSavePath: (path, chinese) => ipcRenderer.invoke('mokrew/presentation-save-path', path, chinese),
  presentationDisplays: () => ipcRenderer.invoke('mokrew/presentation-displays'),
  presentationWindow: displayId => ipcRenderer.invoke('mokrew/presentation-window', displayId),
  terminalWindow: (id, activate) => ipcRenderer.invoke('mokrew/terminal-window', id, activate),
  presentBrowser: (id, bounds) => ipcRenderer.invoke('mokrew/browser-present', id, bounds),
});
