const { app, BrowserWindow, ipcMain, Menu, shell, dialog } = require('electron');
const path = require('path');
const fs = require('fs');
const { checkForUpdate } = require('./updater');
const { downloadFile } = require('./downloader');

// Dépôt GitHub des mises à jour : fixe, l'interface ne peut pas le changer
const UPDATE_REPO = 'rc9b8hcntp-svg/officesuite';
const ICON_PATH = path.join(__dirname, 'build', 'icon.png');
const ASSET_URL = /^https:\/\/github\.com\/[\w.-]+\/[\w.-]+\/releases\/download\/[^/\s]+\/[\w.+-]+\.(msi|dmg)$/i;
const TYPE_BY_EXT = { docx: 'word', txt: 'word', html: 'word', htm: 'word', xlsx: 'excel', xlsm: 'excel', csv: 'excel', pptx: 'ppt' };
const FILTERS = {
  docx: 'Document Word', xlsx: 'Classeur Excel', pptx: 'Présentation PowerPoint',
  txt: 'Texte brut', html: 'Page web', csv: 'CSV (séparateur point-virgule)',
};
const MAX_SIZE = 100 * 1024 * 1024;

app.setAppUserModelId('fr.maxence.officesuite');

// État de chaque fenêtre. Le chemin du fichier est choisi ici, jamais par la page.
const states = new Map(); // webContents.id -> { type, filePath, imported, dirty, forceClose }
let lastAsset = null;
let downloading = false;

const recentsFile = () => path.join(app.getPath('userData'), 'recents.json');
function readRecents() {
  try {
    const list = JSON.parse(fs.readFileSync(recentsFile(), 'utf8'));
    return Array.isArray(list) ? list.filter((p) => typeof p === 'string' && fs.existsSync(p)) : [];
  } catch (e) { return []; }
}
function addRecent(filePath) {
  const list = [filePath, ...readRecents().filter((p) => p !== filePath)].slice(0, 15);
  try {
    fs.mkdirSync(path.dirname(recentsFile()), { recursive: true });
    fs.writeFileSync(recentsFile(), JSON.stringify(list), 'utf8');
  } catch (e) { /* pas grave */ }
  app.addRecentDocument(filePath);
}

const extOf = (p) => path.extname(p).slice(1).toLowerCase();
const isSupported = (p) => typeof p === 'string' && Object.prototype.hasOwnProperty.call(TYPE_BY_EXT, extOf(p));

function createWindow(type, filePath) {
  const win = new BrowserWindow({
    width: 1280, height: 820, minWidth: 760, minHeight: 520,
    title: 'Office Suite', backgroundColor: '#eef0f3', icon: ICON_PATH,
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  const id = win.webContents.id;
  states.set(id, { type, filePath: filePath || null, imported: !!filePath, dirty: false, forceClose: false });
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  win.on('close', (e) => {
    const st = states.get(id);
    if (!st || !st.dirty || st.forceClose) return;
    const choice = dialog.showMessageBoxSync(win, {
      type: 'question', buttons: ['Enregistrer', 'Ne pas enregistrer', 'Annuler'], defaultId: 0, cancelId: 2,
      message: 'Enregistrer les modifications avant de fermer ?',
    });
    if (choice === 1) return;
    e.preventDefault();
    if (choice === 0) win.webContents.send('app:saveAndClose');
  });
  win.on('closed', () => states.delete(id));
  win.loadFile(path.join(__dirname, 'src', 'index.html'));
  return win;
}

// Ouvre un fichier : réutilise l'accueil, sinon nouvelle fenêtre (ou celle qui a déjà ce fichier)
function openFile(filePath, fromWin) {
  if (!isSupported(filePath) || !fs.existsSync(filePath)) return false;
  for (const w of BrowserWindow.getAllWindows()) {
    const st = states.get(w.webContents.id);
    if (st && st.filePath === filePath) { w.show(); w.focus(); return true; }
  }
  const type = TYPE_BY_EXT[extOf(filePath)];
  const st = fromWin && states.get(fromWin.webContents.id);
  if (st && st.type === 'home') {
    Object.assign(st, { type, filePath, imported: true });
    fromWin.reload();
  } else createWindow(type, filePath);
  return true;
}

const winOf = (e) => BrowserWindow.fromWebContents(e.sender);

ipcMain.handle('app:init', (e) => {
  const st = states.get(e.sender.id);
  if (!st) return { type: 'home' };
  if (!st.filePath) return { type: st.type, file: null };
  try {
    if (fs.statSync(st.filePath).size > MAX_SIZE) throw new Error('fichier de plus de 100 Mo');
    const data = fs.readFileSync(st.filePath);
    addRecent(st.filePath);
    return { type: st.type, file: { name: path.basename(st.filePath), ext: extOf(st.filePath), data } };
  } catch (err) {
    st.filePath = null;
    return { type: st.type, file: null, error: err.message };
  }
});

ipcMain.handle('app:new', (e, type) => {
  if (!['word', 'excel', 'ppt'].includes(type)) return;
  const st = states.get(e.sender.id);
  if (st && st.type === 'home') { st.type = type; winOf(e).reload(); } else createWindow(type);
});

ipcMain.handle('file:open', async (e) => {
  const r = await dialog.showOpenDialog(winOf(e), {
    properties: ['openFile'],
    filters: [{ name: 'Documents', extensions: Object.keys(TYPE_BY_EXT) }],
  });
  if (!r.canceled && r.filePaths[0]) openFile(r.filePaths[0], winOf(e));
});
ipcMain.handle('file:openPath', (e, p) => openFile(p, winOf(e)));
ipcMain.handle('file:recents', () => readRecents().map((p) => ({ path: p, name: path.basename(p), ext: extOf(p), dir: path.dirname(p) })));

ipcMain.on('file:dirty', (e, dirty) => {
  const st = states.get(e.sender.id);
  if (!st) return;
  st.dirty = dirty;
  const win = winOf(e);
  if (win) win.setDocumentEdited(dirty);
});

// Demande où enregistrer si nécessaire. Renvoie le chemin retenu sans rien écrire.
ipcMain.handle('file:save', async (e, { ext, data, saveAs, suggested }) => {
  const st = states.get(e.sender.id);
  if (!st || !FILTERS[ext]) return { ok: false };
  let target = st.filePath;
  if (saveAs || !target || extOf(target) !== ext) {
    const base = target ? path.basename(target, path.extname(target)) : String(suggested || 'Sans titre').replace(/[\\/:*?"<>|]/g, '_');
    const r = await dialog.showSaveDialog(winOf(e), {
      defaultPath: path.join(target ? path.dirname(target) : app.getPath('documents'), `${base}.${ext}`),
      filters: [{ name: FILTERS[ext], extensions: [ext] }],
    });
    if (r.canceled || !r.filePath) return { ok: false, canceled: true };
    target = r.filePath;
  }
  try {
    // Avant d'écraser un fichier venu d'ailleurs, on garde l'original : certaines
    // mises en forme avancées ne sont pas reprises par la suite.
    let backup = null;
    if (st.imported && target === st.filePath && fs.existsSync(target)) {
      backup = target.replace(/(\.\w+)$/, ' (original)$1');
      if (!fs.existsSync(backup)) fs.copyFileSync(target, backup);
    }
    const tmp = target + '.tmp';
    fs.writeFileSync(tmp, Buffer.from(data));
    fs.renameSync(tmp, target);
    // Les formats d'export (txt, html, csv) ne remplacent pas le document en cours
    if (['docx', 'xlsx', 'pptx'].includes(ext)) { st.filePath = target; st.imported = false; }
    addRecent(target);
    return { ok: true, name: path.basename(target), backup: backup && path.basename(backup) };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

ipcMain.handle('print:run', (e) => new Promise((resolve) => {
  e.sender.print({ printBackground: true }, (ok) => resolve(ok));
}));
ipcMain.handle('print:pdf', async (e, name) => {
  const r = await dialog.showSaveDialog(winOf(e), {
    defaultPath: path.join(app.getPath('documents'), `${String(name || 'document').replace(/[\\/:*?"<>|]/g, '_')}.pdf`),
    filters: [{ name: 'PDF', extensions: ['pdf'] }],
  });
  if (r.canceled || !r.filePath) return { ok: false, canceled: true };
  try {
    fs.writeFileSync(r.filePath, await e.sender.printToPDF({ printBackground: true, preferCSSPageSize: true }));
    return { ok: true };
  } catch (err) { return { ok: false, error: err.message }; }
});

ipcMain.handle('window:fullscreen', (e, on) => { const w = winOf(e); if (w) w.setFullScreen(!!on); });
ipcMain.on('window:close', (e) => {
  const st = states.get(e.sender.id);
  if (st) st.forceClose = true;
  const w = winOf(e);
  if (w) w.close();
});
ipcMain.handle('link:open', (_e, url) => {
  if (typeof url === 'string' && /^(https?:|mailto:)/i.test(url)) shell.openExternal(url);
});

// ---------- Mises à jour (Releases GitHub, comme Mes Devoirs) ----------
ipcMain.handle('app:version', () => app.getVersion());
ipcMain.handle('update:check', async () => {
  const r = await checkForUpdate(UPDATE_REPO, app.getVersion());
  lastAsset = r.asset || null;
  return r;
});
ipcMain.handle('update:download', async (e) => {
  if (!lastAsset || !ASSET_URL.test(lastAsset.url)) return { ok: false, reason: 'no-asset' };
  if (downloading) return { ok: false, reason: 'busy' };
  downloading = true;
  try {
    const dest = path.join(app.getPath('temp'), 'OfficeSuite-update', path.basename(lastAsset.name));
    const r = await downloadFile({
      url: lastAsset.url, dest, expectedSize: lastAsset.size, sha256: lastAsset.sha256,
      onProgress: (p) => { if (!e.sender.isDestroyed()) e.sender.send('update:progress', p); },
    });
    if (!r.ok) return r;
    if (await shell.openPath(dest)) return { ok: false, reason: 'launch' };
    setTimeout(() => app.quit(), 2000); // les documents non enregistrés sont demandés à la fermeture
    return { ok: true };
  } finally { downloading = false; }
});

// ---------- Démarrage ----------
const fileFromArgv = (argv) => argv.slice(1).find((a) => !a.startsWith('-') && isSupported(a) && fs.existsSync(a));
let pendingOpen = null; // macOS : fichier double-cliqué avant que l'appli soit prête
app.on('open-file', (e, p) => {
  e.preventDefault();
  if (app.isReady()) openFile(p); else pendingOpen = p;
});

if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', (_e, argv) => {
    const f = fileFromArgv(argv);
    if (f) openFile(path.resolve(f)); else createWindow('home');
  });
  app.whenReady().then(() => {
    // Sur Mac, le menu système est nécessaire pour copier/coller ; ailleurs le ruban suffit
    Menu.setApplicationMenu(process.platform === 'darwin'
      ? Menu.buildFromTemplate([{ role: 'appMenu' }, { role: 'editMenu' }, { role: 'windowMenu' }]) : null);
    const f = pendingOpen || fileFromArgv(process.argv);
    if (f) openFile(path.resolve(f)); else createWindow('home');
    app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) createWindow('home'); });
  });
  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
}
