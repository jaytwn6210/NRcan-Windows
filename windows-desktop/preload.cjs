const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('desktopWordFiles', {
  choose: () => ipcRenderer.invoke('word:choose'),
  read: filePath => ipcRenderer.invoke('word:read', filePath),
  write: request => ipcRenderer.invoke('word:write', request),
  isDesktop: true
});

contextBridge.exposeInMainWorld('desktopApp', {
  getInfo: () => ipcRenderer.invoke('app:info'),
  checkForUpdates: () => ipcRenderer.invoke('update:check'),
  downloadUpdate: () => ipcRenderer.invoke('update:download'),
  onUpdateStatus: callback => {
    const listener = (_event, status) => callback(status);
    ipcRenderer.on('update:status', listener);
    return () => ipcRenderer.removeListener('update:status', listener);
  }
});

contextBridge.exposeInMainWorld('desktopProjects', {
  list: () => ipcRenderer.invoke('project:list'),
  load: id => ipcRenderer.invoke('project:load', id),
  save: project => ipcRenderer.invoke('project:save', project)
});

contextBridge.exposeInMainWorld('desktopReports', {
  save: request => ipcRenderer.invoke('report:save', request)
});
