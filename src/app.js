'use strict';
// Démarrage : accueil, puis l'un des trois logiciels, avec le menu Fichier commun.
(async () => {
  const { h, dialog, toast, menu } = UI;
  const api = window.officeAPI;
  const TYPES = {
    word: { name: 'Texte', long: 'Document', ext: 'docx', app: () => WordApp, files: '.docx' },
    excel: { name: 'Tableur', long: 'Classeur', ext: 'xlsx', app: () => ExcelApp, files: '.xlsx' },
    ppt: { name: 'Présentation', long: 'Présentation', ext: 'pptx', app: () => SlidesApp, files: '.pptx' },
  };
  const byExt = (ext) => ({ docx: 'word', txt: 'word', html: 'word', htm: 'word', xlsx: 'excel', xlsm: 'excel', csv: 'excel', pptx: 'ppt' })[ext];
  const icon = (type) => h('span.app-icon.' + type, { 'aria-hidden': 'true' }, h('i'), h('i'), h('i'));
  const root = document.getElementById('app');
  const info = await api.init();
  document.body.dataset.type = info.type;

  // Déposer un fichier sur la fenêtre l'ouvre
  addEventListener('dragover', (e) => { if (e.dataTransfer.types.includes('Files')) e.preventDefault(); });
  addEventListener('drop', (e) => {
    const file = e.dataTransfer.files[0];
    if (!file || !byExt(file.name.split('.').pop().toLowerCase())) return;
    e.preventDefault();
    api.openPath(api.pathFor(file));
  });

  async function updates() {
    const version = await api.version();
    toast('Recherche d’une mise à jour…');
    const r = await api.checkUpdate();
    if (r.status !== 'available') {
      const messages = { 'up-to-date': `Tu as la dernière version (${version}).`, 'no-release': 'Aucune version publiée pour le moment.', network: 'Pas de connexion à GitHub. Vérifie ta connexion puis réessaie.' };
      toast(messages[r.status] || 'La recherche de mise à jour a échoué.');
      return;
    }
    const ok = await dialog(`Version ${r.latest} disponible`, [], { ok: r.asset ? 'Télécharger et installer' : 'Fermer', message: r.notes || `Tu as la version ${version}.` });
    if (!ok || !r.asset) return;
    const res = await api.downloadUpdate();
    toast(res.ok ? 'Installeur ouvert, l’application va se fermer.' : 'Le téléchargement a échoué. Réessaie plus tard.');
  }
  api.onUpdateProgress((p) => { if (p.total) toast(`Téléchargement : ${Math.round((p.received / p.total) * 100)} %`); });

  // ---------- Accueil ----------
  if (info.type === 'home') {
    const recents = await api.recents();
    const version = await api.version();
    root.append(h('main.home', {},
      h('header', {}, h('h1', {}, 'Office Suite'), h('button.btn', { type: 'button', onclick: () => api.openDialog() }, 'Ouvrir un fichier')),
      h('div.launchers', {}, Object.entries(TYPES).map(([type, t]) => h('button.launcher.' + type, { type: 'button', onclick: () => api.create(type) }, icon(type), h('strong', {}, t.name), h('span', {}, `Nouveau fichier ${t.files}`)))),
      h('section', {}, h('h2', {}, 'Fichiers récents'),
        recents.length ? h('ul.recents', {}, recents.map((f) => h('li', {}, h('button', { type: 'button', onclick: () => api.openPath(f.path) }, icon(byExt(f.ext)), h('span', {}, h('b', {}, f.name), h('small', {}, f.dir))))))
          : h('p.empty', {}, 'Les fichiers que tu ouvres ou enregistres apparaîtront ici. Tu peux aussi déposer un fichier sur cette fenêtre.')),
      h('footer', {}, h('span', {}, `Version ${version}`), h('button.link', { type: 'button', onclick: updates }, 'Rechercher une mise à jour'))));
    addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'o') { e.preventDefault(); api.openDialog(); } });
    return;
  }

  // ---------- Logiciel ----------
  const type = TYPES[info.type];
  let dirty = false, name = `${type.long} sans titre`, revision = 0;
  const title = h('span.doc-name');
  const state = h('span.doc-state');
  const showTitle = () => { title.textContent = name; state.textContent = dirty ? 'Modifications non enregistrées' : ''; document.title = `${dirty ? '• ' : ''}${name} - Office Suite`; };
  const setDirty = (d) => { if (d) revision++; if (d !== dirty) { dirty = d; api.setDirty(d); showTitle(); } };
  const baseName = () => name.replace(/\.\w+$/, '');

  async function save(ext = type.ext, saveAs = false) {
    try {
      const rev = revision;
      const data = await editor.save(ext, baseName());
      const r = await api.save({ ext, data, saveAs, suggested: baseName() });
      if (!r.ok) { if (!r.canceled) toast(`Enregistrement impossible : ${r.error || 'erreur inconnue'}. Essaie « Enregistrer sous ».`); return false; }
      if (ext === type.ext) { name = r.name; if (revision === rev) { dirty = false; api.setDirty(false); } showTitle(); }
      toast(r.backup ? `Enregistré. L’original est conservé : ${r.backup}` : `Enregistré : ${r.name}`);
      return true;
    } catch (e) {
      console.error(e);
      toast(`Enregistrement impossible : ${e.message}`);
      return false;
    }
  }

  const printRoot = document.getElementById('print-root');
  async function output(pdf) {
    printRoot.replaceChildren(editor.print());
    await Promise.all(Array.from(printRoot.querySelectorAll('img'), (i) => i.decode().catch(() => {})));
    const r = pdf ? await api.pdf(baseName()) : await api.print();
    if (pdf && r.ok) toast('PDF créé.');
    if (pdf && r.error) toast(`PDF impossible : ${r.error}`);
    printRoot.replaceChildren();
  }

  const labels = { docx: 'Word (.docx)', xlsx: 'Excel (.xlsx)', pptx: 'PowerPoint (.pptx)', txt: 'Texte brut (.txt)', html: 'Page web (.html)', csv: 'CSV, feuille active (.csv)' };
  const fileMenu = (e) => {
    const r = e.currentTarget.getBoundingClientRect();
    menu(r.left, r.bottom + 4, [
      ...Object.entries(TYPES).map(([k, t]) => ({ label: `Nouveau : ${t.name}`, hint: k === info.type ? 'Ctrl+N' : '', action: () => api.create(k) })),
      { label: 'Ouvrir…', hint: 'Ctrl+O', action: () => api.openDialog() }, '-',
      { label: 'Enregistrer', hint: 'Ctrl+S', action: () => save() }, { label: 'Enregistrer sous…', hint: 'Ctrl+Maj+S', action: () => save(type.ext, true) },
      ...editor.formats.slice(1).map((ext) => ({ label: `Exporter : ${labels[ext]}`, action: () => save(ext, true) })),
      { label: 'Exporter : PDF', action: () => output(true) }, { label: 'Imprimer…', hint: 'Ctrl+P', action: () => output(false) }, '-',
      { label: 'Rechercher une mise à jour', action: updates },
    ]);
  };

  const body = h('div.editor.' + info.type);
  root.append(h('div.titlebar', {}, icon(info.type), h('button.file-btn', { type: 'button', onclick: fileMenu }, 'Fichier'),
    h('button.save-btn', { type: 'button', title: 'Enregistrer (Ctrl+S)', onclick: () => save() }, 'Enregistrer'), title, state, h('span.spacer'), h('span.app-name', {}, type.name)), body);
  const editor = type.app().mount(body, { changed: () => setDirty(true), openLink: api.openLink, fullscreen: api.fullscreen });
  window.currentEditor = editor;

  addEventListener('keydown', (e) => {
    if (document.querySelector('.backdrop, .show')) return;
    const k = e.key.toLowerCase();
    if (e.ctrlKey || e.metaKey) {
      if (k === 's') { e.preventDefault(); save(type.ext, e.shiftKey); }
      else if (k === 'o') { e.preventDefault(); api.openDialog(); }
      else if (k === 'n') { e.preventDefault(); api.create(info.type); }
      else if (k === 'p') { e.preventDefault(); output(false); }
    }
    editor.key(e);
  }, true);
  document.addEventListener('office:save', () => save());
  api.onSaveAndClose(async () => { if (await save()) api.close(); });

  if (info.file) {
    try {
      const warnings = await editor.open(new Uint8Array(info.file.data), info.file.ext);
      name = info.file.name;
      if (warnings.length) {
        await dialog('Fichier ouvert, avec des limites', [], { cancel: null, ok: 'J’ai compris', message: `Ces éléments ne sont pas repris et disparaîtront à l’enregistrement : ${warnings.join(', ')}. Au premier enregistrement, une copie « (original) » du fichier est gardée à côté.` });
      }
    } catch (e) {
      console.error(e);
      await dialog('Impossible d’ouvrir ce fichier', [], { cancel: null, ok: 'Fermer', message: `${e.message} Le fichier n’a pas été modifié.` });
      api.close(); // évite d'écraser le fichier illisible avec un document vide
      return;
    }
  } else if (info.error) toast(`Ouverture impossible : ${info.error}`);
  dirty = false;
  api.setDirty(false);
  showTitle();
})();
