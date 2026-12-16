const { contextBridge, ipcRenderer, webFrame, webUtils } = require('electron');
contextBridge.exposeInMainWorld('mokrew', {
  connection: () => ipcRenderer.invoke('mokrew/connection'),
  ...(process.platform==='darwin'?{
    setPresentationMenu: value=>ipcRenderer.invoke('mokrew/presentation-menu',value),
    onPresentationCommand: callback=>{
      const listener=(_event,token,id)=>callback(token,id);
      ipcRenderer.on('mokrew/presentation-command',listener);
      return ()=>ipcRenderer.removeListener('mokrew/presentation-command',listener);
    },
  }:{}),
  localFilePath: file => webUtils.getPathForFile(file),
  openLocalFiles: paths => ipcRenderer.invoke('mokrew/open-local-files', paths),
  prepareFileWindow: local => ipcRenderer.invoke('mokrew/file-window-prepare', local),
  fileWindowReady: local => ipcRenderer.invoke('mokrew/file-window-ready', local),
  onLocalFiles: handler => { ipcRenderer.on('mokrew/local-files-pending', () => handler()) },
  nextLocalFile: () => ipcRenderer.invoke('mokrew/next-local-file'),
  completeLocalFile: path => ipcRenderer.invoke('mokrew/complete-local-file', path),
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
  spellingLanguageOverride: process.platform === 'darwin',
  wordPrinters: () => ipcRenderer.invoke('mokrew/word-printers'),
  wordPrint: (settings, format) => ipcRenderer.invoke('mokrew/word-print', settings, format),
  wordPrintPdf: () => ipcRenderer.invoke('mokrew/word-print-pdf'),
  presentationCapture: async hide => {
    const token = await ipcRenderer.invoke('mokrew/presentation-capture',hide);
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
      cancelled = await ipcRenderer.invoke('mokrew/presentation-capture-end',token)==='cancelled';
    }
    if (cancelled) return;
    if (!image)throw new Error('无法获取所选屏幕，请检查系统录屏权限或显示器连接。');
    return new Uint8Array(await (await image).arrayBuffer());
  },
  presentationRecording: mode => ipcRenderer.invoke('mokrew/presentation-recording', mode),
  presentationSavePath: (path, chinese) => ipcRenderer.invoke('mokrew/presentation-save-path', path, chinese),
  presentationDisplays: () => ipcRenderer.invoke('mokrew/presentation-displays'),
  presentationWindow: displayId => ipcRenderer.invoke('mokrew/presentation-window', displayId),
  terminalWindow: id => ipcRenderer.invoke('mokrew/terminal-window', id),
  presentBrowser: (id, bounds) => ipcRenderer.invoke('mokrew/browser-present', id, bounds),
});
