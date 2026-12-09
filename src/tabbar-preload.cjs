const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('tabbar', {
  ready: () => ipcRenderer.send('tabbar:ready'),
  action: (action, id) => ipcRenderer.send('tabbar:action', action, id),
  onState: callback => ipcRenderer.on('tabbar:state', (_event, state) => callback(state)),
  onHint: callback => ipcRenderer.on('tabbar:hint', (_event, message) => callback(message)),
  onQuitWarning: callback => ipcRenderer.on('tabbar:quit-warning', (_event, visible) => callback(visible)),
});
