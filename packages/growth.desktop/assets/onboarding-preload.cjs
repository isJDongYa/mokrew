const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('mokrew', {
  connection: () => ipcRenderer.invoke('mokrew/connection'),
  onboarding: {
    ready: () => ipcRenderer.invoke('mokrew/onboarding-ready'),
    complete: () => ipcRenderer.invoke('mokrew/onboarding-complete'),
  },
});
