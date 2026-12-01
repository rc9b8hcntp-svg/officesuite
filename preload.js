const { contextBridge, ipcRenderer, webUtils } = require('electron');
const call = (channel) => (...args) => ipcRenderer.invoke(channel, ...args);

contextBridge.exposeInMainWorld('officeAPI', {
  init: call('app:init'),
  create: call('app:new'),
  openDialog: call('file:open'),
  openPath: call('file:openPath'),
  pathFor: (file) => webUtils.getPathForFile(file),
  save: call('file:save'),
  setDirty: (dirty) => ipcRenderer.send('file:dirty', !!dirty),
  recents: call('file:recents'),
  print: call('print:run'),
  pdf: call('print:pdf'),
  fullscreen: call('window:fullscreen'),
  openLink: call('link:open'),
  version: call('app:version'),
  checkUpdate: call('update:check'),
  downloadUpdate: call('update:download'),
  onUpdateProgress: (cb) => ipcRenderer.on('update:progress', (_e, p) => cb(p)),
  // La fenêtre se ferme et l'utilisateur a choisi « Enregistrer »
  onSaveAndClose: (cb) => ipcRenderer.on('app:saveAndClose', () => cb()),
  close: () => ipcRenderer.send('window:close'),
});
