const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('desktop', {
  getState: () => ipcRenderer.invoke('desktop:state'),
  update: patch => ipcRenderer.invoke('desktop:update', patch),
  openSystemSettings: kind => ipcRenderer.invoke('desktop:system-settings', kind),
  requestMedia: () => ipcRenderer.invoke('desktop:request-media'),
  testNotification: () => ipcRenderer.invoke('desktop:test-notification'),
  diagnostics: () => ipcRenderer.invoke('desktop:diagnostics'),
  meetingDiagnostics: () => ipcRenderer.invoke('desktop:meeting-diagnostics'),
  openBaralLabs: () => ipcRenderer.invoke('desktop:open-baral-labs'),
});
