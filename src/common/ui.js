'use strict';
// Petite boîte à outils d'interface partagée par les trois logiciels.
const UI = (() => {
  // h('div.classe', {attributs}, enfants…)
  function h(spec, attrs, ...children) {
    const [tag, ...classes] = spec.split('.');
    const el = document.createElement(tag || 'div');
    if (classes.length) el.className = classes.join(' ');
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v === null || v === undefined || v === false) continue;
      if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else if (k === 'style') el.style.cssText = v;
      else if (k in el && k !== 'list') el[k] = v;
      else el.setAttribute(k, v);
    }
    el.append(...children.flat().filter((c) => c !== null && c !== undefined && c !== false));
    return el;
  }

  let openMenu = null;
  function closeMenu() { if (openMenu) { openMenu.remove(); openMenu = null; } }
  // items : [{label, action, hint, disabled}] ou '-' pour un séparateur
  function menu(x, y, items) {
    closeMenu();
    const el = h('div.menu', { onmousedown: (e) => e.preventDefault() });
    for (const it of items) {
      if (it === '-') el.append(h('hr'));
      else el.append(h('button', { type: 'button', disabled: it.disabled, onclick: () => { closeMenu(); it.action(); } },
        h('span', {}, it.label), it.hint ? h('kbd', {}, it.hint) : null));
    }
    document.body.append(el);
    el.style.left = Math.max(4, Math.min(x, innerWidth - el.offsetWidth - 4)) + 'px';
    el.style.top = Math.max(4, Math.min(y, innerHeight - el.offsetHeight - 4)) + 'px';
    openMenu = el;
  }
  document.addEventListener('pointerdown', (e) => { if (openMenu && !openMenu.contains(e.target)) closeMenu(); }, true);

  // Fenêtre de dialogue. fields : [{name, label, type, value, options}] ; renvoie les valeurs ou null.
  function dialog(title, fields = [], { ok = 'Valider', cancel = 'Annuler', message, extra } = {}) {
    return new Promise((resolve) => {
      const inputs = {};
      const body = fields.map((f) => {
        let input;
        if (f.type === 'select') {
          input = h('select', {}, f.options.map((o) => {
            const [v, l] = Array.isArray(o) ? o : [o, o];
            return h('option', { value: v }, l);
          }));
        } else if (f.type === 'textarea') input = h('textarea', { rows: f.rows || 5 });
        else input = h('input', { type: f.type || 'text' });
        if (f.type === 'checkbox') input.checked = !!f.value;
        else if (f.value !== undefined) input.value = f.value;
        inputs[f.name] = input;
        return h('label.field' + (f.type === 'checkbox' ? '.check' : ''), {}, h('span', {}, f.label), input);
      });
      const values = () => Object.fromEntries(Object.entries(inputs).map(([k, i]) => [k, i.type === 'checkbox' ? i.checked : i.value]));
      const previous = document.activeElement;
      const done = (v) => { back.remove(); if (previous && previous.focus) previous.focus(); resolve(v); };
      const form = h('form.dialog', { onsubmit: (e) => { e.preventDefault(); done(values()); } },
        h('h2', {}, title), message ? h('p', {}, message) : null, extra || null, body,
        h('div.actions', {},
          cancel ? h('button.btn', { type: 'button', onclick: () => done(null) }, cancel) : null,
          h('button.btn.primary', { type: 'submit' }, ok)));
      const back = h('div.backdrop', { onkeydown: (e) => { e.stopPropagation(); if (e.key === 'Escape') done(null); } }, form);
      document.body.append(back);
      const first = form.querySelector('input,select,textarea') || form.querySelector('.primary');
      first.focus();
      if (first.select) first.select();
    });
  }

  let toastTimer;
  function toast(text) {
    let el = document.querySelector('.toast');
    if (!el) { el = h('div.toast', { role: 'status' }); document.body.append(el); }
    el.textContent = text;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.remove(), 4000);
  }

  // Ruban : tabs = { 'Accueil': [ [groupe, [éléments]] ] }
  function ribbon(tabs) {
    const names = Object.keys(tabs);
    const bar = h('div.tabs', { role: 'tablist' });
    const panels = h('div.panels');
    const show = (n) => {
      bar.querySelectorAll('button').forEach((b) => b.setAttribute('aria-selected', b.dataset.tab === n));
      panels.querySelectorAll('.panel').forEach((p) => { p.hidden = p.dataset.tab !== n; });
    };
    for (const n of names) {
      bar.append(h('button', { type: 'button', role: 'tab', 'data-tab': n, onclick: () => show(n) }, n));
      panels.append(h('div.panel', { 'data-tab': n }, tabs[n].map(([label, items]) =>
        h('div.group', { 'aria-label': label }, h('div.items', {}, items.map(control)), h('small', {}, label)))));
    }
    const root = h('div.ribbon', {}, bar, panels);
    show(names[0]);
    return root;
  }

  // Icônes du ruban : tracés SVG 24×24, trait de la couleur du texte.
  // Plusieurs tracés dans une icône sont séparés par « | ».
  const P = {
    undo: 'M9 14L4 9l5-5|M4 9h10a6 6 0 0 1 0 12h-3', redo: 'M15 14l5-5-5-5|M20 9H10a6 6 0 0 0 0 12h3',
    bold: 'M7 5h6a3.5 3.5 0 0 1 0 7H7z|M7 12h7a3.5 3.5 0 0 1 0 7H7z', italic: 'M10 5h8|M6 19h8|M15 5L9 19',
    underline: 'M7 4v7a5 5 0 0 0 10 0V4|M5 21h14', strike: 'M5 12h14|M16 7a4 4 0 0 0-4-2c-2.5 0-4 1.2-4 3|M8 17a4.5 4.5 0 0 0 4.5 2c2.3 0 4-1.2 4-3',
    sup: 'M4 19L12 9|M12 19L4 9|M16 8c0-2 4-2 4 0 0 1.5-4 3-4 4h4', sub: 'M4 15L12 5|M12 15L4 5|M16 20c0-2 4-2 4 0 0 1.5-4 3-4 4h4',
    textcolor: 'M6 17L12 4l6 13|M8.5 12h7|M5 21h14', fillcolor: 'M5 11l7-7 7 7-7 7z|M19 15c1 1.5 2 2.7 2 4a2 2 0 0 1-4 0c0-1.300 1-2.500 2-4z',
    eraser: 'M4 16l9-9a2 2 0 0 1 3 0l3 3a2 2 0 0 1 0 3l-6 6H8z|M8 20h12|M9 11l5 5',
    bullets: 'M9 6h11|M9 12h11|M9 18h11|M4.500 6h.01|M4.500 12h.01|M4.500 18h.01', numbered: 'M10 6h10|M10 12h10|M10 18h10|M4 5l1.500-1v4|M4 14h3l-3 3h3',
    outdent: 'M20 6H10|M20 12h-6|M20 18H10|M8 9l-4 3 4 3', indent: 'M4 6h10|M4 12h6|M4 18h10|M16 9l4 3-4 3',
    alignL: 'M4 6h16|M4 10h10|M4 14h16|M4 18h10', alignC: 'M4 6h16|M7 10h10|M4 14h16|M7 18h10', alignR: 'M4 6h16|M10 10h10|M4 14h16|M10 18h10', justify: 'M4 6h16|M4 10h16|M4 14h16|M4 18h16',
    spacing: 'M10 6h10|M10 12h10|M10 18h10|M5 4v16|M3 6l2-2 2 2|M3 18l2 2 2-2',
    search: 'M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14z|M20 20l-4-4', replace: 'M4 7h12l-3-3|M20 17H8l3 3|M4 17v-2|M20 7v2',
    pagebreak: 'M4 9V4h16v5|M4 15v5h16v-5|M3 12h3|M10 12h4|M18 12h3', toc: 'M4 6h16|M8 11h12|M8 15h12|M4 19h16|M4 11h.01|M4 15h.01',
    table: 'M4 5h16v14H4z|M4 10h16|M4 14h16|M10 5v14|M15 5v14', image: 'M4 5h16v14H4z|M4 16l5-5 4 4 3-3 4 4|M9 9.500h.01', link: 'M10 14a4 4 0 0 0 5.700 0l3-3a4 4 0 0 0-5.700-5.700l-1 1|M14 10a4 4 0 0 0-5.700 0l-3 3a4 4 0 0 0 5.700 5.700l1-1',
    hr: 'M3 12h18|M7 7l5-3 5 3|M7 17l5 3 5-3', calendar: 'M4 6h16v14H4z|M4 10h16|M8 3v4|M16 3v4', headerfooter: 'M4 4h16v16H4z|M4 8h16|M4 16h16',
    rowAbove: 'M4 12h16v8H4z|M12 3v6|M9 6h6|M4 16h16', rowBelow: 'M4 4h16v8H4z|M12 15v6|M9 18h6|M4 8h16', colLeft: 'M12 4h8v16h-8z|M3 12h6|M6 9v6|M16 4v16', colRight: 'M4 4h8v16H4z|M15 12h6|M18 9v6|M8 4v16',
    trash: 'M5 7h14|M10 7V4h4v3|M7 7l1 13h8l1-13|M10 11v6|M14 11v6', merge: 'M4 5h16v14H4z|M4 12h5|M20 12h-5|M9 9l3 3-3 3|M15 9l-3 3 3 3',
    tableDel: 'M4 5h16v14H4z|M4 10h16|M10 5v14|M14 13l5 5|M19 13l-5 5', pageSetup: 'M6 3h9l4 4v14H6z|M15 3v4h4|M9 13h7|M9 17h7',
    comment: 'M4 5h16v11H11l-4 4v-4H4z|M8 9h8|M8 12h5', panel: 'M4 5h16v14H4z|M14 5v14|M16.500 9h2|M16.500 12h2', footnote: 'M6 4h8l4 4v12H6z|M9 15h6|M9 18h4|M9 9h3',
    track: 'M4 20l1-4 11-11 3 3L8 19z|M14 7l3 3|M4 20h16', next: 'M5 12h14|M13 6l6 6-6 6', prev: 'M19 12H5|M11 6l-6 6 6 6',
    acceptAll: 'M4 12l5 5L20 6|M4 19h16', rejectAll: 'M6 6l12 12|M18 6L6 18',
    dbload: 'M5 6c0-1.500 3.100-3 7-3s7 1.500 7 3-3.100 3-7 3-7-1.500-7-3z|M5 6v6c0 1.500 3.100 3 7 3|M5 12v6c0 1.500 3.100 3 7 3s7-1.500 7-3v-2|M19 8v8|M16 13l3 3 3-3',
    field: 'M8 4H5v16h3|M16 4h3v16h-3|M10 9h4|M10 12h4|M10 15h4', eye: 'M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12z|M12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z',
    mailmerge: 'M3 6h14v10H3z|M3 6l7 6 7-6|M17 12h4|M19 10l2 2-2 2', outline: 'M4 5h16|M8 10h12|M12 15h8|M4 20h16', stats: 'M5 20V10|M12 20V4|M19 20v-7',
    spell: 'M4 16l4-10 4 10|M5.500 13h5|M14 14l3 3 5-6', wrap: 'M4 6h16|M4 12h13a3 3 0 0 1 0 6h-4|M15 15l-2 3 2 3|M4 18h5',
    sigma: 'M18 5H6l6 7-6 7h12', chart: 'M4 4v16h16|M8 16v-5|M12 16V7|M16 16v-8', fx: 'M10 4C7 4 7 7 7 9v6c0 2-1 5-4 5|M4 11h7|M14 12l6 7|M20 12l-6 7',
    pivot: 'M4 5h16v14H4z|M4 10h16|M9 5v14|M13 13h5|M13 16h3', sortAZ: 'M5 4l3 6M11 4L8 10M6 8h4|M5 14h6l-6 6h6|M17 4v16|M14 17l3 3 3-3', sortZA: 'M5 14l3 6M11 14l-3 6M6 18h4|M5 4h6L5 10h6|M17 4v16|M14 17l3 3 3-3',
    filter: 'M4 5h16l-6 8v6l-4-2v-4z', dup: 'M8 8h12v12H8z|M4 16V4h12', split: 'M12 4v16|M4 8h5|M15 8h5|M4 16h5|M15 16h5|M6 6L4 8l2 2|M18 6l2 2-2 2',
    target: 'M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18z|M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8z|M12 12h.01', lock: 'M6 11h12v9H6z|M8 11V8a4 4 0 0 1 8 0v3',
    cellLock: 'M4 5h10v9H4z|M4 9.500h10|M9 5v9|M14 17h7v4h-7z|M15.500 17v-1.500a2 2 0 0 1 4 0V17',
    cond: 'M4 5h16v14H4z|M4 10h16|M10 10v9|M13 14h4', condOff: 'M4 5h16v14H4z|M4 10h16|M10 10v9|M14 13l5 5|M19 13l-5 5',
    dropdown: 'M4 7h16v10H4z|M14 11l2.500 3 2.500-3', names: 'M4 7l8-4 8 4v10l-8 4-8-4z|M9 12h6', freeze: 'M4 5h16v14H4z|M4 10h16|M10 5v14|M4 5l3 3', unfreeze: 'M4 5h16v14H4z|M4 10h16|M10 5v14|M14 13l5 5|M19 13l-5 5',
    decAdd: 'M4 18h.01|M8 8a3 3 0 0 1 6 0v3a3 3 0 0 1-6 0z|M17 12v6|M14 15h6', decSub: 'M4 18h.01|M8 8a3 3 0 0 1 6 0v3a3 3 0 0 1-6 0z|M14 15h6',
    newSlide: 'M4 5h13v11H4z|M7 19h13V9|M10.500 8v5|M8 10.500h5', textbox: 'M4 5h16v14H4z|M8 9h8|M12 9v7', shapes: 'M4 12a8 8 0 1 0 16 0 8 8 0 0 0-16 0|M12 4l5 12H7z',
    line: 'M5 19L19 5', arrow: 'M5 19L19 5|M10 5h9v9', video: 'M4 6h12v12H4z|M16 10l5-3v10l-5-3', audio: 'M4 10v4h4l5 4V6L8 10z|M16 9a4 4 0 0 1 0 6|M18.500 6.500a8 8 0 0 1 0 11',
    number: 'M8 4L6 20|M18 4l-2 16|M4 9h16|M3 15h16', plusRow: 'M4 5h16v7H4z|M4 8.500h16|M12 14v7|M8.500 17.500h7', minusRow: 'M4 5h16v7H4z|M4 8.500h16|M8.500 17.500h7',
    gradient: 'M4 4h16v16H4z|M4 9h16M4 14h16|M4 19h16', shadow: 'M4 4h12v12H4z|M8 20h12V8', front: 'M9 9h11v11H9z|M4 4h11v5', back: 'M4 4h11v11H4z|M9 20h11V9',
    align: 'M4 4v16|M8 6h12|M8 14h7', rotate: 'M20 12a8 8 0 1 1-3-6.200|M20 4v5h-5', palette: 'M12 3a9 9 0 1 0 0 18c1.500 0 2-1 1.500-2.200S13 17 15 17h2a4 4 0 0 0 4-4c0-5-4-10-9-10z|M7.500 11h.01|M10 7.500h.01|M15 8h.01',
    anim: 'M5 4l14 8-14 8z|M3 20h3', play: 'M7 4l13 8-13 8z', playcur: 'M5 5l10 7-10 7z|M19 5v14', help: 'M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18z|M9.500 9.500a2.500 2.500 0 1 1 3.500 2.300c-.7.400-1 .9-1 1.700|M12 17h.01',
    copy: 'M8 8h12v12H8z|M4 16V4h12', cut: 'M6 7a2 2 0 1 0 0-.01|M6 17a2 2 0 1 0 0-.01|M8 8l12 10|M8 16L20 6', paste: 'M7 5H5v16h14V5h-2|M9 3h6v4H9z',
    eyeOff: 'M4 4l16 16|M10 6c.6-.1 1.300-.2 2-.2 6 0 10 6.200 10 6.200a17 17 0 0 1-3 3.600|M6.500 7.500A17 17 0 0 0 2 12s4 7 10 7c1.500 0 2.800-.4 4-1', rename: 'M4 20h4L19 9l-4-4L4 16z|M13 7l4 4',
    noFill: 'M12 4a8 8 0 1 0 0 16 8 8 0 0 0 0-16z|M6.500 17.500l11-11', diagram: 'M9 3h6v5H9z|M3 16h6v5H3z|M15 16h6v5h-6z|M12 8v4|M6 16v-4h12v4', minusCol: 'M4 5h16v14H4z|M10 5v14|M14 12h4',
    moveL: 'M20 12H6|M11 6l-6 6 6 6', moveR: 'M4 12h14|M13 6l6 6-6 6', dot: 'M12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z',
  };
  const ICON_OF = {
    '↶': 'undo', '↷': 'redo', G: 'bold', I: 'italic', S: 'underline', ab: 'strike', 'x²': 'sup', 'x₂': 'sub', A: 'textcolor', '▮': 'fillcolor', '⌫': 'eraser',
    '• ≡': 'bullets', '1. ≡': 'numbered', '⇤': 'outdent', '⇥': 'indent', '⯇≡': 'alignL', '≡': 'alignC', '≡⯈': 'alignR', '☰': 'justify',
    Rechercher: 'search', 'Rechercher et remplacer': 'replace', 'Saut de page': 'pagebreak', 'Table des matières': 'toc', Tableau: 'table', Image: 'image', Lien: 'link', Ligne: 'line', Date: 'calendar',
    'En-tête et pied': 'headerfooter', 'En-tête et pied de page': 'headerfooter', '+ au-dessus': 'rowAbove', '+ en dessous': 'rowBelow', '+ à gauche': 'colLeft', '+ à droite': 'colRight',
    Supprimer: 'trash', 'Fusionner à droite': 'merge', Fusionner: 'merge', Remplissage: 'fillcolor', 'Supprimer le tableau': 'tableDel', 'Format et marges': 'pageSetup',
    'Nouveau commentaire': 'comment', Commentaire: 'comment', 'Volet de révision': 'panel', 'Note de bas de page': 'footnote', 'Suivi des modifications': 'track', Suivante: 'next',
    'Accepter tout': 'acceptAll', 'Refuser tout': 'rejectAll', 'Charger les données': 'dbload', 'Insérer un champ': 'field', Aperçu: 'eye', '◀': 'prev', '▶': 'next',
    Plan: 'outline', Statistiques: 'stats', Correcteur: 'spell', 'Sans fond': 'noFill', 'Renvoi à la ligne': 'wrap', '+,0': 'decAdd', '−,0': 'decSub', 'Σ Somme': 'sigma',
    Graphique: 'chart', Fonction: 'fx', 'Tableau de synthèse': 'pivot', 'Trier A→Z': 'sortAZ', 'Trier Z→A': 'sortZA', Filtre: 'filter', Doublons: 'dup', Convertir: 'split', 'Valeur cible': 'target',
    'Protéger la feuille': 'lock', Verrouillage: 'cellLock', 'Mise en forme conditionnelle': 'cond', 'Retirer les règles': 'condOff', 'Liste déroulante': 'dropdown', Noms: 'names',
    'Figer les volets': 'freeze', 'Libérer les volets': 'unfreeze', '+ Diapositive': 'newSlide', Dupliquer: 'dup', 'Zone de texte': 'textbox', Formes: 'shapes', Flèche: 'arrow',
    Diagramme: 'diagram', Vidéo: 'video', Son: 'audio', 'Numéro et pied de page': 'number', '+ ligne': 'plusRow', '− ligne': 'minusRow', '+ colonne': 'colRight', '− colonne': 'minusCol',
    Sans: 'noFill', Contour: 'shapes', Dégradé: 'gradient', Ombre: 'shadow', 'Modifier le graphique': 'chart', 'Premier plan': 'front', 'Arrière-plan': 'back', Aligner: 'align', '↻ 90°': 'rotate',
    Couleur: 'palette', Partout: 'anim', '▶ Depuis le début': 'play', '▶ Diapositive actuelle': 'playcur', Aide: 'help',
  };
  function icon(it) {
    const key = ICON_OF[it.label] || ICON_OF[it.title];
    const d = P[key] || P.dot;
    const NS = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(NS, 'svg');
    for (const [k, v] of Object.entries({ viewBox: '0 0 24 24', width: 16, height: 16, fill: 'none', stroke: 'currentColor', 'stroke-width': 1.8, 'stroke-linecap': 'round', 'stroke-linejoin': 'round', 'aria-hidden': 'true', class: 'ricon' })) svg.setAttribute(k, v);
    for (const seg of d.split('|')) { const p = document.createElementNS(NS, 'path'); p.setAttribute('d', seg); svg.append(p); }
    return svg;
  }
  // Un libellé sans mot (↶, ≡, G…) devient une icône ; le texte reste lisible pour les lecteurs d'écran
  const glyphOnly = (l) => !/[A-Za-zÀ-ÿ]{3,}/.test(l);
  const content = (it) => [icon(it), it.label];
  const cls = (it) => 'rbtn' + (glyphOnly(it.label) ? ' iconly' : '');

  const keepSelection = (e) => e.preventDefault();
  function control(it) {
    if (it instanceof Node) return it;
    if (it.options) {
      const sel = h('select.rsel', { title: it.title, 'aria-label': it.title, style: it.width ? `width:${it.width}px` : '', id: it.id,
        onchange: () => { it.action(sel.value); if (it.reset) sel.value = ''; } },
      it.options.map((o) => { const [v, l] = Array.isArray(o) ? o : [o, o]; return h('option', { value: v }, l); }));
      if (it.value !== undefined) sel.value = it.value;
      return sel;
    }
    if (it.color) {
      const input = h('input', { type: 'color', value: it.color, 'aria-label': it.title, onchange: () => it.action(input.value) });
      return h('span.colorctl', { title: it.title },
        h('button', { className: cls(it), type: 'button', onmousedown: keepSelection, onclick: () => it.action(input.value), style: it.style },
          ...content(it)), input);
    }
    return h('button', { className: cls(it), type: 'button', title: it.title || it.label, id: it.id, style: it.style, onmousedown: keepSelection,
      onclick: (e) => {
        if (it.menu) { const r = e.currentTarget.getBoundingClientRect(); menu(r.left, r.bottom + 2, it.menu); } else it.action();
      } }, ...content(it), it.menu ? ' ▾' : '');
  }

  function pickFile(accept) {
    return new Promise((resolve) => {
      const input = h('input', { type: 'file', accept, onchange: () => resolve(input.files[0] || null) });
      input.click();
    });
  }
  const readDataURL = (file) => new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
  const imageSize = (src) => new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ w: img.naturalWidth || 300, h: img.naturalHeight || 200 });
    img.onerror = () => resolve({ w: 300, h: 200 });
    img.src = src;
  });
  async function pickImage() {
    const file = await pickFile('image/png,image/jpeg,image/gif,image/bmp');
    if (!file) return null;
    const src = await readDataURL(file);
    return { src, ...(await imageSize(src)) };
  }

  function setPageStyle(css) {
    let s = document.getElementById('page-style');
    if (!s) { s = h('style', { id: 'page-style' }); document.head.append(s); }
    s.textContent = css;
  }

  return { h, menu, closeMenu, dialog, toast, ribbon, pickFile, pickImage, readDataURL, imageSize, setPageStyle };
})();
