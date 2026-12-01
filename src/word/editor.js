'use strict';
// Traitement de texte
const WordApp = (() => {
  const { h, dialog, toast, ribbon } = UI;
  const { EQ, parseCSV, SHAPES } = WordExtras;
  const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Trebuchet MS', 'Garamond', 'Cambria', 'Courier New', 'Consolas', 'Comic Sans MS', 'Segoe UI'];
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
  const SYMBOLS = '€ £ ¥ © ® ™ ° ± × ÷ ≠ ≤ ≥ ≈ ∞ √ ∑ π α β γ δ λ µ Ω ½ ¼ ¾ ² ³ « » “ ” … – — • → ← ↑ ↓ ⇒ ✓ ✗ ★ ☐ ☑ É È À Ç Œ œ'.split(' ');
  const PAPERS = { A4: [210, 297], A3: [297, 420], A5: [148, 210], Lettre: [216, 279] };

  // Nettoie le HTML venu de l'extérieur (collage, fichier .html)
  function sanitize(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    doc.querySelectorAll('script,style,iframe,object,embed,form,input,button,meta,link,base,svg,video,audio,template').forEach((e) => e.remove());
    for (const el of doc.body.querySelectorAll('*')) {
      for (const a of Array.from(el.attributes)) {
        const n = a.name.toLowerCase();
        const keep = ['style', 'colspan', 'rowspan', 'alt', 'width', 'height', 'color', 'face', 'size'].includes(n)
          || (n === 'href' && /^(https?:|mailto:|#)/i.test(a.value)) || (n === 'src' && /^data:image\//i.test(a.value))
          || (n === 'class' && /^(title|subtitle|tab|pagebreak|toc)$/.test(a.value));
        if (!keep) el.removeAttribute(a.name);
      }
      if (el.getAttribute('style') && /url\s*\(|position\s*:|expression/i.test(el.getAttribute('style'))) el.removeAttribute('style');
    }
    return doc.body.innerHTML;
  }

  function mount(container, api) {
    let meta = { page: { ...DOCX.DEFAULT_PAGE }, header: '', footer: '', pageNumbers: false, base: { font: 'Calibri', size: 11, line: 1.15, after: 8 }, columns: 1, comments: [] };
    let zoom = 1;
    let savedRange = null;

    const body = h('div.doc-body', { contentEditable: 'true', spellcheck: true, lang: 'fr', 'aria-label': 'Contenu du document' });
    const headerEl = h('div.doc-hf.top');
    const footerEl = h('div.doc-hf.bottom');
    const notesEl = h('div.doc-notes', { hidden: true, contenteditable: 'false' });
    const paper = h('div.paper', {}, headerEl, body, notesEl, footerEl);
    const review = h('aside.review', { 'aria-label': 'Révision', hidden: true });
    const status = h('div.statusbar');
    const outline = h('nav.outline', { 'aria-label': 'Plan du document', hidden: true });
    const stage = h('div.doc-stage', {}, paper);

    // ---------- Historique ----------
    // Un seul historique pour la frappe et les opérations sur la structure (tableaux, styles…)
    let past = [], future = [], lastStep = 0, lastKind = '';
    const nodePath = (n) => { const path = []; while (n && n !== body) { path.unshift(Array.prototype.indexOf.call(n.parentNode.childNodes, n)); n = n.parentNode; } return path; };
    const atPath = (path) => path.reduce((n, i) => n?.childNodes[i], body);
    const capture = () => {
      const r = savedRange;
      return { html: body.innerHTML, caret: r && body.contains(r.startContainer) ? [nodePath(r.startContainer), r.startOffset, nodePath(r.endContainer), r.endOffset] : null };
    };
    function remember(kind = '') {
      const now = Date.now();
      // Les frappes rapprochées forment une seule étape
      if (kind && kind === lastKind && now - lastStep < 700) { lastStep = now; return; }
      lastKind = kind; lastStep = now;
      const state = capture();
      if (past.length && past[past.length - 1].html === state.html) return;
      past.push(state);
      if (past.length > 100) past.shift();
      future = [];
    }
    function travel(from, to) {
      let state = from.pop();
      while (state && state.html === body.innerHTML) state = from.pop();
      if (!state) return;
      to.push(capture());
      body.innerHTML = state.html;
      savedRange = null;
      if (state.caret) {
        const [a, ao, z, zo] = state.caret;
        try { const r = document.createRange(); r.setStart(atPath(a), ao); r.setEnd(atPath(z), zo); savedRange = r; } catch (e) { /* curseur perdu : sans gravité */ }
      }
      lastKind = '';
      restore();
      changed();
    }
    const undo = () => travel(past, future);
    const redo = () => travel(future, past);
    body.addEventListener('beforeinput', (e) => {
      if (e.inputType === 'historyUndo') { e.preventDefault(); undo(); }
      else if (e.inputType === 'historyRedo') { e.preventDefault(); redo(); }
      else remember(/^(insertText|delete)/.test(e.inputType) ? 'typing' : '');
    });

    // Chrome peut imbriquer une liste ou un tableau dans un paragraphe : on remet à plat
    function normalize() {
      for (const p of Array.from(body.querySelectorAll('p'))) {
        if (!p.querySelector(':scope > ul, :scope > ol, :scope > table, :scope > p, :scope > div')) continue;
        const s = getSelection();
        const keep = s.rangeCount && p.contains(s.anchorNode) ? [s.anchorNode, s.anchorOffset] : null;
        p.replaceWith(...p.childNodes);
        if (keep && keep[0] !== p && keep[0].isConnected) s.collapse(keep[0], keep[1]);
      }
    }
    // Insère des blocs (tableau, saut de page…) après le bloc où se trouve le curseur
    function insertBlocks(html) {
      restore();
      remember();
      const tpl = document.createElement('template');
      tpl.innerHTML = html;
      const nodes = Array.from(tpl.content.childNodes);
      let at = getSelection().anchorNode;
      if (at === body) at = body.childNodes[getSelection().anchorOffset - 1] || body.lastChild;
      while (at && at.parentNode !== body) at = at.parentNode;
      if (!at) body.append(...nodes);
      else {
        at.after(...nodes);
        if (at.nodeName === 'P' && !at.textContent && !at.querySelector('img,table')) at.remove();
      }
      // Le curseur va dans le premier tableau inséré, sinon après le dernier bloc
      const table = nodes.find((n) => n.nodeName === 'TABLE');
      const r = document.createRange();
      r.selectNodeContents(table ? table.querySelector('td') : nodes[nodes.length - 1]);
      r.collapse(true);
      savedRange = r;
      restore();
      changed();
    }

    // La sélection est mémorisée : les listes déroulantes et dialogues la font perdre
    document.addEventListener('selectionchange', () => {
      const s = getSelection();
      if (s.rangeCount && body.contains(s.anchorNode)) savedRange = s.getRangeAt(0).cloneRange();
    });
    function restore() {
      body.focus();
      if (savedRange) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); }
    }
    function cmd(name, value, css = true) {
      restore();
      remember();
      document.execCommand('styleWithCSS', false, css);
      document.execCommand(name, false, value);
      normalize();
      changed();
    }
    const insertHTML = (html) => cmd('insertHTML', html, false);

    function fontSize(pt) {
      restore();
      if (getSelection().isCollapsed) { toast('Sélectionne d’abord le texte à redimensionner.'); return; }
      remember();
      // execCommand ne connaît que 7 tailles : on marque puis on remplace par la vraie taille
      document.execCommand('styleWithCSS', false, false);
      document.execCommand('fontSize', false, '7');
      for (const f of body.querySelectorAll('font[size="7"]')) {
        const span = h('span', { style: `font-size:${pt}pt` });
        span.append(...f.childNodes);
        span.querySelectorAll('[style]').forEach((c) => { c.style.fontSize = ''; });
        f.replaceWith(span);
      }
      changed();
    }

    function selectedBlocks() {
      restore();
      const r = getSelection().getRangeAt(0);
      const list = Array.from(body.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote,div:not(.pagebreak)')).filter((b) => r.intersectsNode(b));
      return list.filter((b) => !list.some((o) => o !== b && b.contains(o)));
    }
    function blockStyle(prop, value) { remember(); for (const b of selectedBlocks()) b.style[prop] = value; changed(); }

    function applyStyle(v) {
      const [tag, cls] = v.split('.');
      cmd('formatBlock', `<${tag}>`);
      for (const b of selectedBlocks()) { if (b.tagName === tag.toUpperCase()) { b.removeAttribute('style'); b.className = cls || ''; } }
      refreshOutline();
    }

    const node = () => (savedRange ? (savedRange.startContainer.nodeType === 1 ? savedRange.startContainer : savedRange.startContainer.parentElement) : null);
    const currentCell = () => { const c = node()?.closest('td,th'); return c && body.contains(c) ? c : null; };

    async function insertTable() {
      const v = await dialog('Insérer un tableau', [{ name: 'rows', label: 'Lignes', type: 'number', value: 3 }, { name: 'cols', label: 'Colonnes', type: 'number', value: 3 }]);
      if (!v) return;
      const rows = Math.max(1, Math.min(200, +v.rows || 1)), cols = Math.max(1, Math.min(30, +v.cols || 1));
      insertBlocks(`<table><tbody>${`<tr>${'<td><br></td>'.repeat(cols)}</tr>`.repeat(rows)}</tbody></table><p><br></p>`);
    }
    function tableOp(op) {
      const cell = currentCell();
      if (!cell) { toast('Place le curseur dans un tableau.'); return; }
      remember();
      const row = cell.parentElement, table = cell.closest('table'), index = cell.cellIndex;
      const emptyCell = () => h('td', {}, h('br'));
      if (op === 'rowBefore' || op === 'rowAfter') {
        const nr = h('tr', {}, Array.from(row.cells, emptyCell));
        row[op === 'rowBefore' ? 'before' : 'after'](nr);
      } else if (op === 'colBefore' || op === 'colAfter') {
        table.querySelector('colgroup')?.remove();
        for (const r of table.rows) {
          const ref = r.cells[Math.min(index, r.cells.length - 1)];
          ref[op === 'colBefore' ? 'before' : 'after'](emptyCell());
        }
      } else if (op === 'delRow') { row.remove(); if (!table.rows.length) table.remove(); }
      else if (op === 'delCol') {
        table.querySelector('colgroup')?.remove();
        for (const r of Array.from(table.rows)) { r.cells[index]?.remove(); if (!r.cells.length) r.remove(); }
        if (!table.rows.length) table.remove();
      } else if (op === 'merge') {
        const next = cell.nextElementSibling;
        if (!next || next.rowSpan !== cell.rowSpan) { toast('Il n’y a pas de cellule compatible à droite.'); return; }
        cell.colSpan += next.colSpan;
        if (next.textContent.trim()) cell.append(...next.childNodes);
        next.remove();
      } else if (op === 'delTable') table.remove();
      changed();
    }

    async function insertImage() {
      const img = await UI.pickImage();
      if (!img) return;
      const w = Math.min(img.w, 480);
      insertHTML(`<img src="${img.src}" width="${Math.round(w)}" height="${Math.round((img.h * w) / img.w)}" alt="">`);
    }
    async function insertLink() {
      const v = await dialog('Insérer un lien', [{ name: 'url', label: 'Adresse', value: 'https://' }, { name: 'text', label: 'Texte (si rien n’est sélectionné)' }]);
      if (!v || !/^(https?:\/\/|mailto:|#).+/i.test(v.url)) return;
      restore();
      if (getSelection().isCollapsed) insertHTML(`<a href="${OOXML.esc(v.url)}">${OOXML.esc(v.text || v.url)}</a>`);
      else cmd('createLink', v.url);
    }

    const headings = () => Array.from(body.querySelectorAll('h1,h2,h3'));
    function ensureIds() {
      const seen = new Set();
      headings().forEach((el, i) => {
        if (!el.id || seen.has(el.id)) el.id = `_Toc${Date.now().toString(36)}${i}`;
        seen.add(el.id);
      });
    }
    function insertTOC() {
      ensureIds();
      const list = headings().filter((x) => x.textContent.trim());
      if (!list.length) { toast('Ajoute d’abord des titres (styles Titre 1, 2 ou 3).'); return; }
      insertBlocks(`<p><b>Table des matières</b></p>${list.map((x) => `<p style="margin-left:${(+x.tagName[1] - 1) * 18}pt;margin-bottom:2pt"><a href="#${x.id}">${OOXML.esc(x.textContent)}</a></p>`).join('')}<p><br></p>`);
    }
    function refreshOutline() {
      if (outline.hidden) return;
      outline.replaceChildren(h('h3', {}, 'Plan'), ...headings().map((x) => h('button', { type: 'button', style: `padding-left:${8 + (+x.tagName[1] - 1) * 12}px`, onclick: () => x.scrollIntoView({ block: 'start', behavior: 'smooth' }) }, x.textContent || '(vide)')));
      if (!headings().length) outline.append(h('p', {}, 'Les titres du document apparaîtront ici.'));
    }

    // ---------- Rechercher / remplacer ----------
    function textNodes() {
      const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
      const out = [];
      while (walker.nextNode()) out.push(walker.currentNode);
      return out;
    }
    function findNext(query) {
      if (!query) return false;
      const q = query.toLowerCase();
      const nodes = textNodes();
      const start = savedRange ? nodes.indexOf(savedRange.endContainer) : -1;
      for (let k = 0; k <= nodes.length; k++) {
        const i = (Math.max(start, 0) + k) % nodes.length;
        const n = nodes[i];
        if (!n) break;
        const from = k === 0 && start >= 0 ? savedRange.endOffset : 0;
        const at = n.nodeValue.toLowerCase().indexOf(q, from);
        if (at >= 0) {
          const r = document.createRange();
          r.setStart(n, at); r.setEnd(n, at + q.length);
          savedRange = r;
          restore();
          n.parentElement.scrollIntoView({ block: 'center' });
          return true;
        }
      }
      return false;
    }
    function replaceAll(query, by) {
      if (!query) return 0;
      const re = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
      let count = 0;
      remember();
      for (const n of textNodes()) n.nodeValue = n.nodeValue.replace(re, () => { count++; return by; });
      if (count) changed();
      return count;
    }
    const findBar = (() => {
      const q = h('input', { placeholder: 'Rechercher', 'aria-label': 'Rechercher' });
      const r = h('input', { placeholder: 'Remplacer par', 'aria-label': 'Remplacer par' });
      const next = () => { if (!findNext(q.value)) toast('Texte introuvable.'); q.focus(); };
      const el = h('div.findbar', { hidden: true }, q,
        h('button.btn', { type: 'button', onclick: next }, 'Suivant'), r,
        h('button.btn', { type: 'button', onclick: () => {
          const s = getSelection();
          restore();
          if (s.toString().toLowerCase() === q.value.toLowerCase() && q.value) cmd('insertText', r.value);
          next();
        } }, 'Remplacer'),
        h('button.btn', { type: 'button', onclick: () => toast(`${replaceAll(q.value, r.value)} remplacement(s)`) }, 'Tout remplacer'),
        h('button.btn', { type: 'button', onclick: () => { el.hidden = true; restore(); } }, 'Fermer'));
      q.addEventListener('keydown', (e) => { if (e.key === 'Enter') next(); if (e.key === 'Escape') el.hidden = true; });
      el.open = () => { el.hidden = false; q.focus(); q.select(); };
      return el;
    })();

    // ---------- Révision : commentaires, notes, suivi des modifications ----------
    const authorName = () => { try { return localStorage.getItem('officesuite.author') || 'Auteur'; } catch (e) { return 'Auteur'; } };
    const isoNow = () => new Date().toISOString().slice(0, 19) + 'Z';
    const fmtDate = (d) => { const t = new Date(d); return Number.isNaN(+t) ? '' : t.toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }); };
    async function chooseAuthor() {
      const v = await dialog('Nom de l’auteur', [{ name: 'author', label: 'Nom affiché sur les commentaires et modifications', value: authorName() }]);
      if (v && v.author.trim()) { try { localStorage.setItem('officesuite.author', v.author.trim()); } catch (e) { /* stockage indisponible */ } }
    }
    const commentOf = (cid) => meta.comments.find((c) => String(c.id) === String(cid));

    async function addComment() {
      restore();
      const sel = getSelection();
      if (!sel.rangeCount || !body.contains(sel.anchorNode)) { toast('Place le curseur ou sélectionne du texte dans le document.'); return; }
      const v = await dialog('Nouveau commentaire', [{ name: 'text', label: 'Commentaire', type: 'textarea' }, { name: 'author', label: 'Auteur', value: authorName() }]);
      if (!v || !v.text.trim()) return;
      if (v.author.trim()) { try { localStorage.setItem('officesuite.author', v.author.trim()); } catch (e) { /* ignoré */ } }
      restore();
      remember();
      const id = 'c' + Date.now().toString(36) + Math.floor(Math.random() * 1000);
      const r = (savedRange || sel.getRangeAt(0)).cloneRange();
      const startR = r.cloneRange(); startR.collapse(true);
      const endR = r.cloneRange(); endR.collapse(false);
      endR.insertNode(h('span.cmt-e', { 'data-cid': id, contenteditable: 'false' }));
      startR.insertNode(h('span.cmt-s', { 'data-cid': id, contenteditable: 'false' }));
      meta.comments.push({ id, author: v.author.trim() || 'Auteur', date: isoNow(), text: v.text.trim() });
      changed(); showReview(true);
    }
    function removeComment(cid) {
      remember();
      body.querySelectorAll(`.cmt-s[data-cid="${cid}"], .cmt-e[data-cid="${cid}"]`).forEach((n) => n.remove());
      changed(); refreshReview();
    }
    async function editComment(cid) {
      const c = commentOf(cid);
      if (!c) return;
      const v = await dialog('Modifier le commentaire', [{ name: 'text', label: 'Commentaire', type: 'textarea', value: c.text }]);
      if (v && v.text.trim()) { c.text = v.text.trim(); api.changed(); refreshReview(); }
    }

    async function insertFootnote() {
      restore();
      const v = await dialog('Note de bas de page', [{ name: 'text', label: 'Texte de la note', type: 'textarea' }]);
      if (!v || !v.text.trim()) return;
      insertHTML(`<sup class="fn" data-note="${OOXML.esc(v.text.trim())}" contenteditable="false"></sup>`);
      refreshNotes();
    }
    async function editFootnote(el) {
      const v = await dialog('Note de bas de page', [{ name: 'text', label: 'Texte de la note (vide : supprimer)', type: 'textarea', value: el.dataset.note }], { ok: 'Enregistrer' });
      if (!v) return;
      remember();
      if (v.text.trim()) el.dataset.note = v.text.trim(); else el.remove();
      changed(); refreshNotes();
    }
    function refreshNotes() {
      const list = Array.from(body.querySelectorAll('sup.fn'));
      notesEl.hidden = !list.length;
      notesEl.replaceChildren(...(list.length ? [h('hr'), ...list.map((n, i) => h('p', {}, h('sup', {}, String(i + 1)), ' ', n.dataset.note))] : []));
    }

    // Suivi des modifications : la frappe et les suppressions sont marquées <ins> / <del> au lieu d'être appliquées
    let tracking = false;
    const revEl = (tag) => { const el = document.createElement(tag); el.className = 'tc'; el.dataset.author = authorName(); el.dataset.date = isoNow(); return el; };
    const closestRev = (n, tag) => { const e = n && (n.nodeType === 1 ? n : n.parentElement); return e ? e.closest(`${tag}.tc`) : null; };
    const blockOf = (n) => { let e = n.nodeType === 1 ? n : n.parentElement; while (e && e !== body && !/^(P|H[1-6]|LI|TD|TH|BLOCKQUOTE|DIV)$/.test(e.tagName)) e = e.parentElement; return e; };
    function markDeleted(range) {
      if (blockOf(range.startContainer) !== blockOf(range.endContainer)) { toast('Le suivi gère les suppressions dans un seul paragraphe. Sélectionne moins de texte.'); return null; }
      const frag = range.extractContents();
      frag.querySelectorAll('ins.tc').forEach((i) => i.remove()); // ce qu'on avait inséré soi-même disparaît vraiment
      frag.querySelectorAll('del.tc').forEach((d) => d.replaceWith(...d.childNodes));
      if (!frag.textContent && !frag.querySelector('img,sup,span.eq,span.shape')) return null;
      const del = revEl('del');
      del.append(frag);
      range.insertNode(del);
      return del;
    }
    const caretTo = (node, offset) => { const s = getSelection(); s.removeAllRanges(); const r = document.createRange(); r.setStart(node, offset); r.collapse(true); s.addRange(r); savedRange = r.cloneRange(); };
    const indexIn = (n) => Array.prototype.indexOf.call(n.parentNode.childNodes, n);
    body.addEventListener('beforeinput', (e) => {
      if (!tracking || e.defaultPrevented) return;
      const t = e.inputType, s = getSelection();
      if (!s.rangeCount || !body.contains(s.anchorNode)) return;
      if (t === 'insertText' && e.data) {
        let r = s.getRangeAt(0);
        const inDel = closestRev(r.startContainer, 'del');
        if (r.collapsed && inDel) { caretTo(inDel.parentNode, indexIn(inDel) + 1); r = s.getRangeAt(0); }
        if (!r.collapsed) {
          e.preventDefault();
          const del = markDeleted(r);
          if (del) caretTo(del.parentNode, indexIn(del) + 1);
          const ins = revEl('ins');
          ins.textContent = e.data;
          getSelection().getRangeAt(0).insertNode(ins);
          caretTo(ins.firstChild, ins.firstChild.length);
          changed();
          return;
        }
        if (closestRev(r.startContainer, 'ins')) return; // déjà dans une insertion suivie
        e.preventDefault();
        const ins = revEl('ins');
        ins.textContent = e.data;
        r.insertNode(ins);
        caretTo(ins.firstChild, ins.firstChild.length);
        changed();
      } else if (t === 'deleteContentBackward' || t === 'deleteContentForward') {
        const back = t === 'deleteContentBackward';
        if (s.isCollapsed) s.modify('extend', back ? 'backward' : 'forward', 'character');
        const r = s.getRangeAt(0);
        if (r.collapsed) return;
        const inIns = closestRev(r.commonAncestorContainer, 'ins');
        if (inIns) return; // supprimer sa propre insertion : suppression réelle
        e.preventDefault();
        const inDel = closestRev(r.commonAncestorContainer, 'del');
        if (inDel) { caretTo(inDel.parentNode, indexIn(inDel) + (back ? 0 : 1)); return; }
        const del = markDeleted(r);
        if (del) caretTo(del.parentNode, indexIn(del) + (back ? 0 : 1)); else s.collapseToStart();
        changed();
      }
    });
    function toggleTracking(on = !tracking) {
      tracking = on;
      document.getElementById('track-btn')?.classList.toggle('on', tracking);
      toast(tracking ? 'Suivi des modifications activé : frappe et suppressions sont marquées (la mise en forme n’est pas suivie).' : 'Suivi des modifications désactivé.');
      if (tracking) showReview(true);
    }
    const revisions = () => Array.from(body.querySelectorAll('ins.tc, del.tc'));
    function resolveRev(el, accept) {
      remember();
      const keep = (el.tagName === 'INS') === accept;
      if (keep) el.replaceWith(...el.childNodes); else el.remove();
      body.normalize();
      changed(); refreshReview();
    }
    function resolveAll(accept) {
      const list = revisions();
      if (!list.length) { toast('Aucune modification à traiter.'); return; }
      remember();
      for (const el of list) if (el.isConnected) { if ((el.tagName === 'INS') === accept) el.replaceWith(...el.childNodes); else el.remove(); }
      body.normalize();
      changed(); refreshReview();
    }
    function currentRev(next = false) {
      const list = revisions();
      if (!list.length) return null;
      const here = savedRange && closestRev(savedRange.startContainer, 'ins') || savedRange && closestRev(savedRange.startContainer, 'del');
      if (here && !next) return here;
      const from = savedRange ? list.findIndex((el) => savedRange.comparePoint(el, 0) > 0 || (here && el === here)) : 0;
      const i = here ? list.indexOf(here) + 1 : from < 0 ? 0 : from;
      return list[i % list.length];
    }
    function gotoRev() {
      const el = currentRev(true);
      if (!el) { toast('Aucune modification dans le document.'); return; }
      el.scrollIntoView({ block: 'center' });
      const r = document.createRange(); r.selectNodeContents(el); savedRange = r; restore();
    }
    function showReview(on = review.hidden) { review.hidden = !on; refreshReview(); }
    function refreshReview() {
      if (review.hidden) return;
      const ends = Array.from(body.querySelectorAll('.cmt-e'));
      const revs = revisions();
      const notes = Array.from(body.querySelectorAll('sup.fn'));
      const btn = (label, fn) => h('button.btn.small', { type: 'button', onclick: fn }, label);
      review.replaceChildren(
        h('h3', {}, 'Commentaires'),
        ...(ends.length ? ends.map((e) => {
          const c = commentOf(e.dataset.cid);
          if (!c) return null;
          return h('div.rv-item', {}, h('b', {}, c.author), h('small', {}, fmtDate(c.date)), h('p', {}, c.text),
            btn('Aller', () => { e.scrollIntoView({ block: 'center' }); }), btn('Modifier', () => editComment(c.id)), btn('Supprimer', () => removeComment(c.id)));
        }) : [h('p.empty', {}, 'Aucun commentaire. Sélectionne du texte puis « Nouveau commentaire ».')]),
        h('h3', {}, 'Modifications suivies'),
        ...(revs.length ? revs.map((el) => h('div.rv-item', {}, h('b', {}, el.tagName === 'INS' ? 'Insertion' : 'Suppression'), h('small', {}, `${el.dataset.author || ''} ${fmtDate(el.dataset.date)}`),
          h('p', {}, (el.textContent || '(objet)').slice(0, 120)), btn('Accepter', () => resolveRev(el, true)), btn('Refuser', () => resolveRev(el, false))))
          : [h('p.empty', {}, 'Aucune modification suivie.')]),
        h('h3', {}, 'Notes de bas de page'),
        ...(notes.length ? notes.map((n, i) => h('div.rv-item', {}, h('p', {}, `${i + 1}. ${n.dataset.note}`), btn('Modifier', () => editFootnote(n)))) : [h('p.empty', {}, 'Aucune note.')]));
    }

    // ---------- Équations et formes ----------
    async function equationDialog(current = '') {
      const preview = h('div.eq-preview');
      const p = dialog('Équation', [{ name: 'src', label: 'Formule', type: 'textarea', rows: 3, value: current }],
        { message: 'Syntaxe : \\frac{a}{b}, \\sqrt{x}, x^2, x_i, \\sum_{i=1}^{n}, \\int, \\alpha, \\pi, \\pm, \\leq…', extra: preview });
      setTimeout(() => {
        const ta = document.querySelector('.backdrop textarea');
        if (!ta) return;
        const up = () => { preview.innerHTML = EQ.html(EQ.parse(ta.value)); };
        ta.addEventListener('input', up); up();
      });
      const v = await p;
      return v && v.src.trim() ? v.src.trim() : null;
    }
    const eqHtml = (src) => `<span class="eq" data-eq="${OOXML.esc(src)}" contenteditable="false">${EQ.html(EQ.parse(src))}</span>`;
    async function insertEquation() { restore(); const src = await equationDialog(); if (src) insertHTML(eqHtml(src)); }

    async function shapeDialog(kind, cur = {}) {
      const v = await dialog(SHAPES[kind] || 'Forme', [
        { name: 'text', label: 'Texte', type: 'textarea', rows: 3, value: cur.text ?? '' },
        { name: 'fillOn', label: 'Remplissage', type: 'checkbox', value: cur.fill !== undefined ? !!cur.fill : kind !== 'textbox' },
        { name: 'fill', label: 'Couleur de remplissage', type: 'color', value: '#' + (cur.fill || 'dbe7ff') },
        { name: 'lineOn', label: 'Contour', type: 'checkbox', value: cur.line !== undefined ? !!cur.line : true },
        { name: 'line', label: 'Couleur du contour', type: 'color', value: '#' + (cur.line || '3267e3') },
        { name: 'w', label: 'Largeur (pixels)', type: 'number', value: cur.w || 180 }, { name: 'h', label: 'Hauteur (pixels)', type: 'number', value: cur.h || (kind === 'textbox' ? 70 : 100) }]);
      if (!v) return null;
      return { kind, text: v.text, fill: v.fillOn ? v.fill.slice(1).toUpperCase() : '', line: v.lineOn ? v.line.slice(1).toUpperCase() : '', w: Math.max(20, Math.min(900, +v.w || 180)), h: Math.max(20, Math.min(900, +v.h || 90)) };
    }
    async function insertShape(kind) { restore(); const o = await shapeDialog(kind); if (o) insertHTML(WordExtras.shapeHtml(o) + '&nbsp;'); }

    // ---------- Publipostage ----------
    const merge = { fields: [], records: [], index: -1 };
    async function loadMergeData() {
      const f = await UI.pickFile('.csv,.tsv,.txt');
      if (!f) return;
      const d = parseCSV(await f.text());
      if (!d.fields.length || !d.records.length) { toast('Le fichier doit avoir une ligne de titres puis au moins une ligne de données.'); return; }
      Object.assign(merge, d, { index: -1 });
      toast(`${d.records.length} enregistrement(s), champs : ${d.fields.join(', ')}`);
    }
    async function insertMergeField() {
      if (!merge.fields.length) { toast('Charge d’abord un fichier de données (CSV).'); return; }
      restore();
      const v = await dialog('Insérer un champ', [{ name: 'f', label: 'Champ', type: 'select', options: merge.fields }]);
      if (v) insertHTML(`<span class="mf" data-field="${OOXML.esc(v.f)}" contenteditable="false">«${OOXML.esc(v.f)}»</span>`);
    }
    function previewMerge(step) {
      if (!merge.records.length) { toast('Charge d’abord un fichier de données (CSV).'); return; }
      merge.index = step === 0 ? -1 : (merge.index + step + merge.records.length) % merge.records.length;
      for (const el of body.querySelectorAll('.mf')) el.textContent = merge.index < 0 ? `«${el.dataset.field}»` : merge.records[merge.index][el.dataset.field] ?? '';
      toast(merge.index < 0 ? 'Aperçu désactivé.' : `Aperçu : enregistrement ${merge.index + 1} sur ${merge.records.length}`);
    }
    async function finishMerge() {
      if (!merge.records.length) { toast('Charge d’abord un fichier de données (CSV).'); return; }
      if (!body.querySelector('.mf')) { toast('Insère au moins un champ de fusion dans le document.'); return; }
      const ok = await dialog('Terminer la fusion', [], { ok: 'Fusionner', message: `Le document sera remplacé par ${merge.records.length} exemplaires, un par page. Tu peux annuler avec Ctrl+Z.` });
      if (!ok) return;
      previewMerge(0);
      remember();
      const parts = merge.records.map((rec) => {
        const copy = body.cloneNode(true);
        copy.querySelectorAll('.mf').forEach((el) => el.replaceWith(document.createTextNode(rec[el.dataset.field] ?? '')));
        return copy.innerHTML;
      });
      body.innerHTML = parts.join(DOCX.PAGEBREAK);
      changed(); refreshNotes(); refreshReview();
    }

    // ---------- Mise en page ----------
    function applyPage() {
      const p = meta.page;
      paper.style.width = p.width + 'mm';
      paper.style.minHeight = p.height + 'mm';
      paper.style.padding = `${p.top}mm ${p.right}mm ${p.bottom}mm ${p.left}mm`;
      paper.style.zoom = zoom;
      // Repères de changement de page à l'écran
      paper.style.backgroundImage = 'linear-gradient(to bottom, transparent calc(100% - 2px), #b8c0cf calc(100% - 2px))';
      paper.style.backgroundSize = `100% ${p.height}mm`;
      body.style.columnCount = meta.columns > 1 ? meta.columns : '';
      body.style.columnGap = meta.columns > 1 ? '12.5mm' : '';
      body.style.fontFamily = `'${meta.base.font}', Carlito, sans-serif`;
      body.style.fontSize = meta.base.size + 'pt';
      body.style.lineHeight = meta.base.line;
      body.style.setProperty('--para-after', meta.base.after + 'pt');
      headerEl.textContent = meta.header;
      footerEl.textContent = [meta.footer, meta.pageNumbers ? 'n° de page' : ''].filter(Boolean).join('  ');
      const css = (s) => `"${s.replace(/["\\\n<]/g, ' ')}"`;
      UI.setPageStyle(`@page { size: ${p.width}mm ${p.height}mm; margin: ${p.top}mm ${p.right}mm ${p.bottom}mm ${p.left}mm;
        ${meta.header ? `@top-center { content: ${css(meta.header)}; font: 9pt sans-serif; }` : ''}
        ${meta.footer ? `@bottom-left { content: ${css(meta.footer)}; font: 9pt sans-serif; }` : ''}
        ${meta.pageNumbers ? '@bottom-center { content: counter(page); font: 9pt sans-serif; }' : ''} }`);
      updateStatus();
    }
    async function pageSetup() {
      const p = meta.page;
      const paperName = Object.keys(PAPERS).find((k) => Math.abs(PAPERS[k][0] - Math.min(p.width, p.height)) < 2) || 'A4';
      const v = await dialog('Mise en page', [
        { name: 'paper', label: 'Format', type: 'select', options: Object.keys(PAPERS), value: paperName },
        { name: 'orient', label: 'Orientation', type: 'select', options: ['Portrait', 'Paysage'], value: p.width > p.height ? 'Paysage' : 'Portrait' },
        ...[['top', 'Marge haute (mm)'], ['bottom', 'Marge basse (mm)'], ['left', 'Marge gauche (mm)'], ['right', 'Marge droite (mm)']].map(([name, label]) => ({ name, label, type: 'number', value: p[name] })),
      ]);
      if (!v) return;
      const [w, ht] = PAPERS[v.paper];
      const m = (x) => Math.max(0, Math.min(80, +x || 0));
      meta.page = { width: v.orient === 'Paysage' ? ht : w, height: v.orient === 'Paysage' ? w : ht, top: m(v.top), bottom: m(v.bottom), left: m(v.left), right: m(v.right) };
      applyPage(); api.changed();
    }
    async function headerFooter() {
      const v = await dialog('En-tête et pied de page', [
        { name: 'header', label: 'En-tête', value: meta.header }, { name: 'footer', label: 'Pied de page', value: meta.footer },
        { name: 'pageNumbers', label: 'Numéroter les pages', type: 'checkbox', value: meta.pageNumbers }]);
      if (!v) return;
      Object.assign(meta, v);
      applyPage(); api.changed();
    }

    function counts() {
      const t = body.innerText;
      return { words: (t.match(/[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu) || []).length, chars: t.replace(/\n/g, '').length, noSpace: t.replace(/\s/g, '').length, paragraphs: t.split(/\n+/).filter((x) => x.trim()).length };
    }
    function updateStatus() {
      const c = counts();
      const slider = h('input', { type: 'range', min: 50, max: 200, step: 10, value: zoom * 100, 'aria-label': 'Zoom', oninput: (e) => { zoom = e.target.value / 100; paper.style.zoom = zoom; e.target.nextSibling.textContent = e.target.value + ' %'; } });
      if (!status.firstChild) status.append(h('span.count'), h('span.spacer'), slider, h('span', {}, `${zoom * 100} %`));
      status.querySelector('.count').textContent = `${c.words} mot${c.words > 1 ? 's' : ''}, ${c.chars} caractères`;
    }
    let statusTimer;
    function changed() {
      api.changed();
      clearTimeout(statusTimer);
      statusTimer = setTimeout(() => { updateStatus(); refreshOutline(); refreshNotes(); refreshReview(); }, 200);
    }
    body.addEventListener('input', changed);

    body.addEventListener('paste', (e) => {
      const html = e.clipboardData.getData('text/html');
      const image = Array.from(e.clipboardData.files).find((f) => f.type.startsWith('image/'));
      if (html) {
        e.preventDefault();
        const clean = sanitize(html);
        if (tracking && !/<(p|div|ul|ol|table|h[1-6]|blockquote)\b/i.test(clean) && clean.trim()) insertHTML(`<ins class="tc" data-author="${OOXML.esc(authorName())}" data-date="${isoNow()}">${clean}</ins>`);
        else insertHTML(clean);
      }
      else if (image) { e.preventDefault(); UI.readDataURL(image).then((src) => insertHTML(`<img src="${src}" style="max-width:100%">`)); }
    });
    body.addEventListener('keydown', (e) => {
      if (e.key === 'Tab') {
        e.preventDefault();
        const cell = currentCell();
        if (cell) {
          const cells = Array.from(cell.closest('table').querySelectorAll('td,th'));
          let i = cells.indexOf(cell) + (e.shiftKey ? -1 : 1);
          if (i >= cells.length) { tableOp('rowAfter'); i = cells.length; }
          const target = cell.closest('table').querySelectorAll('td,th')[Math.max(0, i)];
          if (target) { const r = document.createRange(); r.selectNodeContents(target); savedRange = r; restore(); }
        } else if (node()?.closest('li')) cmd(e.shiftKey ? 'outdent' : 'indent');
        else insertHTML('<span class="tab">\t</span>');
      }
      if (e.ctrlKey || e.metaKey) {
        const k = e.key.toLowerCase();
        if (k === 'enter') { e.preventDefault(); insertBlocks(DOCX.PAGEBREAK + '<p><br></p>'); }
        if (k === 'z') { e.preventDefault(); if (e.shiftKey) redo(); else undo(); }
        if (k === 'y') { e.preventDefault(); redo(); }
        const align = { l: 'justifyLeft', e: 'justifyCenter', r: 'justifyRight', j: 'justifyFull' }[k];
        if (align) { e.preventDefault(); cmd(align); }
        if (k === 'k') { e.preventDefault(); insertLink(); }
      }
    });
    // Ctrl+clic ouvre un lien ; un clic sur une image permet de la redimensionner
    body.addEventListener('click', (e) => {
      const mark = e.target.closest('.cmt-s, .cmt-e');
      if (mark) { showReview(true); return; }
      const a = e.target.closest('a');
      if (a && (e.ctrlKey || e.metaKey)) {
        const href = a.getAttribute('href');
        if (href.startsWith('#')) body.querySelector(`[id="${CSS.escape(href.slice(1))}"]`)?.scrollIntoView();
        else api.openLink(href);
      }
    });
    body.addEventListener('dblclick', async (e) => {
      const eq = e.target.closest('.eq'), shape = e.target.closest('.shape'), fn = e.target.closest('sup.fn');
      if (eq) {
        const src = await equationDialog(eq.dataset.eq);
        if (src) { remember(); eq.dataset.eq = src; eq.innerHTML = EQ.html(EQ.parse(src)); changed(); }
        return;
      }
      if (shape) {
        const o = await shapeDialog(shape.dataset.kind, { text: shape.dataset.text, fill: shape.dataset.fill, line: shape.dataset.line, w: parseFloat(shape.style.width), h: parseFloat(shape.style.height) });
        if (o) { remember(); const tpl = document.createElement('template'); tpl.innerHTML = WordExtras.shapeHtml(o); shape.replaceWith(tpl.content.firstChild); changed(); }
        return;
      }
      if (fn) { editFootnote(fn); return; }
      if (e.target.tagName !== 'IMG') return;
      const img = e.target;
      const v = await dialog('Image', [{ name: 'w', label: 'Largeur (pixels)', type: 'number', value: img.width }, { name: 'alt', label: 'Texte de remplacement', value: img.alt }]);
      if (!v) return;
      remember();
      const ratio = img.height / img.width;
      img.width = Math.max(10, +v.w || img.width);
      img.height = Math.round(img.width * ratio);
      img.style.width = img.style.height = '';
      img.alt = v.alt;
      changed();
    });

    const b = (label, title, action, style) => ({ label, title, action, style });
    const c = (name, label, title, style) => b(label, title, () => cmd(name), style);
    const bar = ribbon({
      Accueil: [
        ['Historique', [b('↶', 'Annuler (Ctrl+Z)', undo), b('↷', 'Rétablir (Ctrl+Y)', redo)]],
        ['Style', [{ title: 'Style de paragraphe', width: 130, options: [['p', 'Normal'], ['p.title', 'Titre'], ['p.subtitle', 'Sous-titre'], ['h1', 'Titre 1'], ['h2', 'Titre 2'], ['h3', 'Titre 3'], ['h4', 'Titre 4'], ['blockquote', 'Citation']], action: applyStyle }]],
        ['Police', [
          { title: 'Police', width: 140, options: FONTS, action: (v) => cmd('fontName', v) },
          { title: 'Taille', width: 62, options: SIZES, value: 11, action: fontSize },
          c('bold', 'G', 'Gras (Ctrl+B)', 'font-weight:800'), c('italic', 'I', 'Italique (Ctrl+I)', 'font-style:italic'), c('underline', 'S', 'Souligné (Ctrl+U)', 'text-decoration:underline'), c('strikeThrough', 'ab', 'Barré', 'text-decoration:line-through'),
          c('superscript', 'x²', 'Exposant'), c('subscript', 'x₂', 'Indice'),
          { color: '#c62828', label: 'A', title: 'Couleur du texte', style: 'border-bottom:3px solid #c62828', action: (v) => cmd('foreColor', v) },
          { color: '#fff176', label: '▮', title: 'Surlignage', style: 'color:#e5b800', action: (v) => cmd('hiliteColor', v) },
          c('removeFormat', '⌫', 'Effacer la mise en forme')]],
        ['Paragraphe', [
          c('insertUnorderedList', '• ≡', 'Liste à puces'), c('insertOrderedList', '1. ≡', 'Liste numérotée'), c('outdent', '⇤', 'Diminuer le retrait'), c('indent', '⇥', 'Augmenter le retrait'),
          c('justifyLeft', '⯇≡', 'Aligner à gauche'), c('justifyCenter', '≡', 'Centrer'), c('justifyRight', '≡⯈', 'Aligner à droite'), c('justifyFull', '☰', 'Justifier'),
          { title: 'Interligne', options: [['', 'Interligne'], ['1', '1,0'], ['1.15', '1,15'], ['1.5', '1,5'], ['2', '2,0']], reset: true, action: (v) => v && blockStyle('lineHeight', v) },
          { title: 'Espace après', options: [['', 'Espacement'], ['0pt', 'Aucun'], ['6pt', '6 pt'], ['12pt', '12 pt'], ['24pt', '24 pt']], reset: true, action: (v) => v && blockStyle('marginBottom', v) }]],
        ['Édition', [b('Rechercher', 'Rechercher et remplacer (Ctrl+F)', () => findBar.open())]],
      ],
      Insertion: [
        ['Pages', [b('Saut de page', 'Saut de page (Ctrl+Entrée)', () => insertBlocks(DOCX.PAGEBREAK + '<p><br></p>')), b('Table des matières', '', insertTOC)]],
        ['Objets', [b('Tableau', '', insertTable), b('Image', '', insertImage), b('Lien', 'Lien (Ctrl+K)', insertLink), b('Ligne', 'Ligne horizontale', () => cmd('insertHorizontalRule')),
          b('Équation', 'Insérer une équation', insertEquation), b('Zone de texte', '', () => insertShape('textbox')),
          { label: 'Forme', title: 'Insérer une forme', menu: Object.entries(SHAPES).filter(([k]) => k !== 'textbox').map(([k, label]) => ({ label, action: () => insertShape(k) })) }]],
        ['Références', [b('Note de bas de page', '', insertFootnote), b('Commentaire', '', addComment)]],
        ['Texte', [b('Date', '', () => cmd('insertText', new Date().toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' }))),
          h('select.rsel', { 'aria-label': 'Symbole', onchange: (e) => { if (e.target.value) cmd('insertText', e.target.value); e.target.value = ''; } }, h('option', { value: '' }, 'Symbole'), SYMBOLS.map((s) => h('option', { value: s }, s))),
          b('En-tête et pied', '', headerFooter)]],
      ],
      Tableau: [
        ['Lignes', [b('+ au-dessus', '', () => tableOp('rowBefore')), b('+ en dessous', '', () => tableOp('rowAfter')), b('Supprimer', 'Supprimer la ligne', () => tableOp('delRow'))]],
        ['Colonnes', [b('+ à gauche', '', () => tableOp('colBefore')), b('+ à droite', '', () => tableOp('colAfter')), b('Supprimer', 'Supprimer la colonne', () => tableOp('delCol'))]],
        ['Cellules', [b('Fusionner à droite', '', () => tableOp('merge')), { color: '#dbe7ff', label: 'Remplissage', title: 'Couleur de la cellule', action: (v) => { const cell = currentCell(); if (cell) { remember(); cell.style.backgroundColor = v; changed(); } } }, b('Supprimer le tableau', '', () => tableOp('delTable'))]],
      ],
      'Mise en page': [['Page', [b('Format et marges', '', pageSetup), b('En-tête et pied de page', '', headerFooter),
        { title: 'Colonnes', id: 'cols-sel', options: [['1', '1 colonne'], ['2', '2 colonnes'], ['3', '3 colonnes'], ['4', '4 colonnes']], value: '1', width: 110, action: (v) => { remember(); meta.columns = +v; applyPage(); changed(); } }]]],
      Révision: [
        ['Commentaires', [b('Nouveau commentaire', '', addComment), b('Panneau', 'Afficher ou masquer le panneau de révision', () => showReview())]],
        ['Suivi', [{ label: 'Suivi des modifications', title: 'Activer ou couper le suivi des modifications', id: 'track-btn', action: () => toggleTracking() },
          b('Suivante', 'Aller à la modification suivante', gotoRev), b('Accepter', 'Accepter la modification sélectionnée', () => { const el = currentRev(); if (el) resolveRev(el, true); else toast('Aucune modification.'); }),
          b('Refuser', 'Refuser la modification sélectionnée', () => { const el = currentRev(); if (el) resolveRev(el, false); else toast('Aucune modification.'); }),
          b('Tout accepter', '', () => resolveAll(true)), b('Tout refuser', '', () => resolveAll(false))]],
        ['Auteur', [b('Mon nom', '', chooseAuthor)]]],
      Publipostage: [
        ['Données', [b('Charger un fichier CSV', 'Liste de destinataires : première ligne = titres des champs', loadMergeData), b('Insérer un champ', '', insertMergeField)]],
        ['Fusion', [b('Aperçu', 'Afficher ou masquer les valeurs', () => previewMerge(merge.index < 0 ? 1 : 0)), b('◀', 'Enregistrement précédent', () => previewMerge(-1)), b('▶', 'Enregistrement suivant', () => previewMerge(1)), b('Terminer la fusion', '', finishMerge)]]],
      Affichage: [['Affichage', [
        b('Plan', 'Afficher le plan du document', () => { outline.hidden = !outline.hidden; refreshOutline(); }),
        b('Statistiques', '', () => { const n = counts(); dialog('Statistiques', [], { cancel: null, ok: 'Fermer', message: `${n.words} mots, ${n.chars} caractères (${n.noSpace} sans les espaces), ${n.paragraphs} paragraphes.` }); }),
        b('Correcteur', 'Activer ou couper le correcteur orthographique', () => { body.spellcheck = !body.spellcheck; body.blur(); body.focus(); toast(`Correcteur ${body.spellcheck ? 'activé' : 'désactivé'}`); })]]],
    });

    container.append(bar, findBar, h('div.work', {}, outline, stage, review), status);
    document.execCommand('defaultParagraphSeparator', false, 'p');

    function load(model) {
      meta = { page: model.page, header: model.header, footer: model.footer, pageNumbers: model.pageNumbers, base: model.base, columns: model.columns || 1, comments: model.comments || [] };
      const sel = document.getElementById('cols-sel');
      if (sel) sel.value = String(meta.columns);
      body.innerHTML = model.html;
      savedRange = null;
      past = []; future = [];
      normalize();
      applyPage();
      refreshOutline();
      refreshNotes();
      refreshReview();
    }
    load({ ...meta, html: '<p><br></p>' });
    body.focus();

    const printContent = () => {
      const notes = Array.from(body.querySelectorAll('sup.fn'));
      return h('div.print-doc', { style: body.getAttribute('style') }, ...Array.from(body.cloneNode(true).childNodes),
        notes.length ? h('div.print-notes', {}, h('hr'), ...notes.map((n, i) => h('p', {}, h('sup', {}, String(i + 1)), ' ', n.dataset.note))) : null);
    };

    return {
      formats: ['docx', 'txt', 'html'],
      async open(bytes, ext) {
        if (ext === 'docx') {
          const model = await DOCX.read(bytes);
          load(model);
          return model.warnings;
        }
        const content = new TextDecoder().decode(bytes);
        const html = ext === 'txt' ? content.split(/\r?\n/).map((l) => `<p>${OOXML.esc(l) || '<br>'}</p>`).join('') : sanitize(content);
        load({ ...meta, html: html || '<p><br></p>' });
        return [];
      },
      async save(ext, title) {
        if (ext === 'txt') return new TextEncoder().encode(body.innerText);
        if (ext === 'html') return new TextEncoder().encode(`<!doctype html><html lang="fr"><meta charset="utf-8"><title>${OOXML.esc(title)}</title><body>${body.innerHTML}</body></html>`);
        ensureIds();
        return DOCX.write({ ...meta, root: body, title });
      },
      print: printContent,
      key(e) { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); findBar.open(); } },
    };
  }
  return { mount, sanitize };
})();
