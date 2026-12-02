'use strict';
// Traitement de texte
const WordApp = (() => {
  const { h, dialog, toast, ribbon } = UI;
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
        const keep = ['style', 'colspan', 'rowspan', 'alt', 'width', 'height', 'color', 'face', 'size', 'data-comment', 'data-cid', 'data-author', 'data-date', 'data-note', 'data-field'].includes(n)
          || (n === 'href' && /^(https?:|mailto:|#)/i.test(a.value)) || (n === 'src' && /^data:image\//i.test(a.value))
          || (n === 'class' && a.value.split(/\s+/).every((c) => ['title', 'subtitle', 'tab', 'pagebreak', 'toc', 'comment', 'fnref', 'field', 'chg', 'mergefield'].includes(c)));
        if (!keep) el.removeAttribute(a.name);
      }
      if (el.getAttribute('style') && /url\s*\(|position\s*:|expression/i.test(el.getAttribute('style'))) el.removeAttribute('style');
    }
    return doc.body.innerHTML;
  }

  function mount(container, api) {
    let meta = { page: { ...DOCX.DEFAULT_PAGE }, header: '', footer: '', pageNumbers: false, columns: 1, author: 'Moi', base: { font: 'Calibri', size: 11, line: 1.15, after: 8 } };
    let zoom = 1;
    let savedRange = null;
    let tracking = false;
    let merge = { headers: [], rows: [], record: -1 };

    const body = h('div.doc-body', { contentEditable: 'true', spellcheck: true, lang: 'fr', 'aria-label': 'Contenu du document' });
    const headerEl = h('div.doc-hf.top');
    const footerEl = h('div.doc-hf.bottom');
    const paper = h('div.paper', {}, headerEl, body, footerEl);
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
      if (tracking && trackInput(e)) return;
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

    // ---------- Commentaires, notes, suivi des modifications ----------
    const stampNow = () => new Date().toISOString().slice(0, 19) + 'Z';
    const blockOf = (n) => (n.nodeType === 3 ? n.parentElement : n).closest('p,h1,h2,h3,h4,h5,h6,li,td,th,blockquote,div');
    const decorate = () => {
      for (const el of body.querySelectorAll('.fnref,.mergefield')) el.contentEditable = 'false';
      for (const el of body.querySelectorAll('.comment')) el.title = `${el.dataset.author || ''} : ${el.dataset.comment || ''}`;
    };
    async function addComment() {
      restore();
      const sel = getSelection();
      if (!sel.rangeCount || !body.contains(sel.anchorNode)) { toast('Place le curseur ou sélectionne du texte dans le document.'); return; }
      const range = sel.getRangeAt(0).cloneRange();
      if (!range.collapsed && blockOf(range.startContainer) !== blockOf(range.endContainer)) { toast('Sélectionne du texte dans un seul paragraphe.'); return; }
      const v = await dialog('Nouveau commentaire', [{ name: 'text', label: 'Commentaire', type: 'textarea' }]);
      if (!v || !v.text.trim()) return;
      savedRange = range;
      restore();
      remember();
      const span = h('span.comment', { 'data-cid': 'c' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), 'data-comment': v.text.trim(), 'data-author': meta.author, 'data-date': stampNow() });
      if (range.collapsed) span.textContent = '\u200b'; else span.append(range.extractContents());
      range.insertNode(span);
      decorate();
      changed();
    }
    async function editComment(cid) {
      const els = Array.from(body.querySelectorAll('.comment')).filter((x) => x.dataset.cid === cid);
      if (!els.length) return;
      const v = await dialog('Commentaire', [{ name: 'text', label: 'Texte (vide pour supprimer)', type: 'textarea', value: els[0].dataset.comment }]);
      if (!v) return;
      remember();
      for (const el of els) { if (v.text.trim()) el.dataset.comment = v.text.trim(); else el.replaceWith(...el.childNodes); }
      decorate();
      changed();
    }
    async function addFootnote() {
      restore();
      const sel = getSelection();
      if (!sel.rangeCount || !body.contains(sel.anchorNode)) { toast('Place le curseur à l’endroit de l’appel de note.'); return; }
      const range = sel.getRangeAt(0).cloneRange();
      const v = await dialog('Note de bas de page', [{ name: 'text', label: 'Texte de la note', type: 'textarea' }]);
      if (!v || !v.text.trim()) return;
      savedRange = range;
      restore();
      remember();
      range.collapse(false);
      const sup = h('sup.fnref', { 'data-note': v.text.trim(), contenteditable: 'false' });
      range.insertNode(sup);
      range.setStartAfter(sup);
      range.collapse(true);
      savedRange = range;
      restore();
      changed();
    }
    async function editFootnote(el) {
      const v = await dialog('Note de bas de page', [{ name: 'text', label: 'Texte (vide pour supprimer la note)', type: 'textarea', value: el.dataset.note }]);
      if (!v) return;
      remember();
      if (v.text.trim()) el.dataset.note = v.text.trim(); else el.remove();
      changed();
    }

    const mark = (kind) => h(kind + '.chg', { 'data-author': meta.author, 'data-date': stampNow() });
    const sameKind = (a, b) => a && b && a.nodeType === 1 && b.nodeType === 1 && a.nodeName === b.nodeName && a.classList.contains('chg') && b.classList.contains('chg') && a.dataset.author === b.dataset.author;
    function join(el) {
      if (sameKind(el.previousSibling, el)) { const p = el.previousSibling; p.append(...el.childNodes); el.remove(); el = p; }
      if (sameKind(el, el.nextSibling)) { const n = el.nextSibling; el.append(...n.childNodes); n.remove(); }
      return el;
    }
    function pieces(range) {
      const top = range.commonAncestorContainer.nodeType === 3 ? range.commonAncestorContainer.parentNode : range.commonAncestorContainer;
      const out = [], walker = document.createTreeWalker(top, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const n = walker.currentNode;
        if (!range.intersectsNode(n)) continue;
        const s = n === range.startContainer ? range.startOffset : 0, z = n === range.endContainer ? range.endOffset : n.nodeValue.length;
        if (z > s && !n.parentElement.closest('.fnref,.mergefield')) out.push({ n, s, z });
      }
      return out;
    }
    // Le texte supprimé reste visible, barré ; celui qu'on vient d'ajouter soi-même disparaît vraiment
    function markDeleted(range) {
      let first = null, last = null;
      for (const { n, s, z } of pieces(range)) {
        if (n.parentElement.closest('del.chg')) continue;
        let target = n;
        if (z < n.nodeValue.length) n.splitText(z);
        if (s > 0) target = n.splitText(s);
        const own = target.parentElement.closest('ins.chg');
        if (own && own.dataset.author === meta.author) { target.remove(); continue; }
        const d = mark('del');
        target.replaceWith(d);
        d.append(target);
        const joined = join(d);
        first = first || joined; last = joined;
      }
      body.querySelectorAll('ins.chg:empty,del.chg:empty').forEach((x) => x.remove());
      return { first, last };
    }
    const putCaret = (range) => { const s = getSelection(); s.removeAllRanges(); s.addRange(range); };
    function trackedType(text) {
      const sel = getSelection();
      let range = sel.getRangeAt(0).cloneRange();
      remember();
      if (!range.collapsed) {
        const { last } = markDeleted(range);
        if (last) range.setStartAfter(last);
        range.collapse(true);
      }
      const here = (range.startContainer.nodeType === 3 ? range.startContainer.parentElement : range.startContainer);
      const own = here.closest('ins.chg');
      if (own && own.dataset.author === meta.author) { putCaret(range); document.execCommand('insertText', false, text); return; }
      const del = here.closest('del.chg');
      if (del) { range.setStartAfter(del); range.collapse(true); }
      const ins = mark('ins');
      ins.textContent = text;
      range.insertNode(ins);
      const r = document.createRange();
      r.setStart(ins.firstChild, text.length);
      r.collapse(true);
      putCaret(r);
      changed();
    }
    // Renvoie true quand la frappe a été prise en charge
    function trackInput(e) {
      const t = e.inputType, sel = getSelection();
      if (!sel.rangeCount || !body.contains(sel.anchorNode)) return false;
      if (t === 'insertText' && e.data) { e.preventDefault(); trackedType(e.data); return true; }
      if (!/^delete(Content|Word)(Backward|Forward)$/.test(t) && t !== 'deleteByCut') return false;
      const backward = /Backward$/.test(t);
      let range = sel.getRangeAt(0);
      if (range.collapsed) {
        const [an, ao] = [sel.anchorNode, sel.anchorOffset];
        sel.modify('extend', backward ? 'backward' : 'forward', /Word/.test(t) ? 'word' : 'character');
        range = sel.getRangeAt(0);
        if (!pieces(range).length) { sel.collapse(an, ao); return false; }
      }
      e.preventDefault();
      remember();
      const r = range.cloneRange();
      const { first, last } = markDeleted(r);
      const at = document.createRange();
      if (backward && first) at.setStartBefore(first);
      else if (!backward && last) at.setStartAfter(last);
      else { at.setStart(r.startContainer, r.startOffset); }
      at.collapse(true);
      putCaret(at);
      changed();
      return true;
    }
    function toggleTracking() {
      tracking = !tracking;
      trackBadge.hidden = !tracking;
      toast(tracking ? 'Suivi des modifications activé : ce que tu tapes ou supprimes est marqué.' : 'Suivi des modifications désactivé.');
      restore();
    }
    const changes = () => Array.from(body.querySelectorAll('ins.chg,del.chg'));
    function resolve(el, accept) {
      remember();
      if ((el.tagName === 'INS') === accept) el.replaceWith(...el.childNodes); else el.remove();
      body.normalize();
      changed();
    }
    function resolveAll(accept) {
      const list = changes();
      if (!list.length) { toast('Aucune modification à traiter.'); return; }
      remember();
      for (const el of list) if ((el.tagName === 'INS') === accept) el.replaceWith(...el.childNodes); else el.remove();
      body.normalize();
      changed();
      toast(`${list.length} modification(s) ${accept ? 'acceptée(s)' : 'refusée(s)'}`);
    }
    let lastChange = -1;
    function nextChange() {
      const list = changes();
      if (!list.length) { toast('Aucune modification dans le document.'); return; }
      lastChange = (lastChange + 1) % list.length;
      list[lastChange].scrollIntoView({ block: 'center' });
    }

    // Volet de révision : commentaires, modifications et notes
    const review = h('aside.review', { 'aria-label': 'Révision', hidden: true });
    const trackBadge = h('span.track-badge', { hidden: true }, 'Suivi des modifications activé');
    function refreshReview() {
      if (review.hidden) return;
      const go = (el) => () => el.scrollIntoView({ block: 'center', behavior: 'smooth' });
      const btn = (label, fn) => h('button.btn', { type: 'button', onclick: fn }, label);
      const seen = new Set(), notes = Array.from(body.querySelectorAll('.comment')).filter((x) => !seen.has(x.dataset.cid) && seen.add(x.dataset.cid));
      review.replaceChildren(h('h3', {}, 'Révision'),
        h('h4', {}, `Commentaires (${notes.length})`),
        ...notes.map((el) => h('div.item', {}, h('b', {}, el.dataset.author || 'Auteur'), h('p', {}, el.dataset.comment), h('div.row', {}, btn('Aller', go(el)), btn('Modifier', () => editComment(el.dataset.cid))))),
        h('h4', {}, `Modifications (${changes().length})`),
        ...changes().map((el) => h('div.item.' + el.tagName.toLowerCase(), {}, h('b', {}, `${el.tagName === 'INS' ? 'Ajout' : 'Suppression'} · ${el.dataset.author || ''}`), h('p', {}, el.textContent.slice(0, 120)),
          h('div.row', {}, btn('Aller', go(el)), btn('Accepter', () => resolve(el, true)), btn('Refuser', () => resolve(el, false))))),
        h('h4', {}, 'Notes de bas de page'),
        ...Array.from(body.querySelectorAll('.fnref')).map((el, i) => h('div.item', {}, h('p', {}, `${i + 1}. ${el.dataset.note}`), h('div.row', {}, btn('Aller', go(el)), btn('Modifier', () => editFootnote(el))))));
    }

    // ---------- Publipostage ----------
    async function loadMergeData() {
      const file = await UI.pickFile('.csv,.txt');
      if (!file) return;
      const bytes = new Uint8Array(await file.arrayBuffer());
      let text;
      try { text = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch (e) { text = new TextDecoder('windows-1252').decode(bytes); }
      const rows = XLSX.parseCSV(text).filter((r) => r.some((x) => x.trim()));
      if (rows.length < 2) { toast('Le fichier doit avoir une ligne de titres puis au moins une ligne de données.'); return; }
      merge = { headers: rows[0].map((x) => x.trim()), rows: rows.slice(1, 2001), record: -1 };
      showRecord(-1);
      toast(`${merge.rows.length} enregistrement(s), colonnes : ${merge.headers.join(', ')}`);
    }
    async function insertField() {
      const choices = merge.headers.length ? { type: 'select', options: merge.headers, label: 'Champ de la source de données' } : { label: 'Nom du champ (charge un fichier de données pour choisir dans une liste)' };
      const saved = savedRange;
      const v = await dialog('Insérer un champ', [{ name: 'name', ...choices }]);
      if (!v || !v.name.trim()) return;
      savedRange = saved;
      restore();
      remember();
      const name = v.name.trim().replace(/[«»"]/g, '');
      const span = h('span.mergefield', { 'data-field': name, contenteditable: 'false' }, `«${name}»`);
      const sel = getSelection(), range = sel.getRangeAt(0).cloneRange();
      range.collapse(false);
      range.insertNode(span);
      range.setStartAfter(span);
      range.collapse(true);
      savedRange = range;
      restore();
      showRecord(merge.record);
      changed();
    }
    function showRecord(i) {
      merge.record = merge.rows.length ? Math.max(-1, Math.min(i, merge.rows.length - 1)) : -1;
      for (const el of body.querySelectorAll('.mergefield')) {
        const col = merge.headers.indexOf(el.dataset.field);
        el.textContent = merge.record >= 0 && col >= 0 ? merge.rows[merge.record][col] ?? '' : `«${el.dataset.field}»`;
      }
    }
    function previewMerge(step) {
      if (!merge.rows.length) { toast('Charge d’abord un fichier de données (CSV).'); return; }
      showRecord(step === 0 ? (merge.record < 0 ? 0 : -1) : merge.record + step);
      toast(merge.record < 0 ? 'Champs affichés' : `Enregistrement ${merge.record + 1} sur ${merge.rows.length}`);
    }
    function runMerge() {
      if (!merge.rows.length) { toast('Charge d’abord un fichier de données (CSV).'); return; }
      const names = [...new Set(Array.from(body.querySelectorAll('.mergefield'), (x) => x.dataset.field))];
      if (!names.length) { toast('Insère au moins un champ dans le document.'); return; }
      const unknown = names.filter((n) => !merge.headers.includes(n));
      showRecord(-1);
      remember();
      const out = document.createElement('div');
      merge.rows.forEach((row, k) => {
        const copy = body.cloneNode(true);
        for (const el of copy.querySelectorAll('.mergefield')) el.replaceWith(document.createTextNode(row[merge.headers.indexOf(el.dataset.field)] ?? ''));
        if (k) out.insertAdjacentHTML('beforeend', DOCX.PAGEBREAK);
        out.append(...copy.childNodes);
      });
      body.innerHTML = out.innerHTML;
      decorate();
      changed();
      toast(`${merge.rows.length} document(s) créé(s) dans ce fichier, séparés par des sauts de page.${unknown.length ? ` Champs sans colonne : ${unknown.join(', ')}.` : ''}`);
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

    // ---------- Mise en page ----------
    function applyPage() {
      const p = meta.page;
      paper.style.width = p.width + 'mm';
      paper.style.minHeight = p.height + 'mm';
      paper.style.padding = `${p.top}mm ${p.right}mm ${p.bottom}mm ${p.left}mm`;
      paper.style.zoom = zoom;
      body.style.fontFamily = `'${meta.base.font}', Carlito, sans-serif`;
      body.style.fontSize = meta.base.size + 'pt';
      body.style.lineHeight = meta.base.line;
      body.style.setProperty('--para-after', meta.base.after + 'pt');
      body.style.columnCount = meta.columns > 1 ? meta.columns : '';
      body.style.columnGap = meta.columns > 1 ? '12mm' : '';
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
      statusTimer = setTimeout(() => { updateStatus(); refreshOutline(); refreshReview(); }, 200);
    }
    body.addEventListener('input', changed);

    body.addEventListener('paste', (e) => {
      const html = e.clipboardData.getData('text/html');
      const image = Array.from(e.clipboardData.files).find((f) => f.type.startsWith('image/'));
      if (tracking && (html || e.clipboardData.getData('text/plain'))) { e.preventDefault(); trackedType(e.clipboardData.getData('text/plain').replace(/\r?\n/g, ' ')); }
      else if (html) { e.preventDefault(); insertHTML(sanitize(html)); decorate(); }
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
        if (k === 'e' && e.shiftKey) { e.preventDefault(); toggleTracking(); }
        const align = e.shiftKey ? null : { l: 'justifyLeft', e: 'justifyCenter', r: 'justifyRight', j: 'justifyFull' }[k];
        if (align) { e.preventDefault(); cmd(align); }
        if (k === 'k') { e.preventDefault(); insertLink(); }
      }
    });
    // Ctrl+clic ouvre un lien ; un clic sur une image permet de la redimensionner
    body.addEventListener('click', (e) => {
      const note = e.target.closest('.fnref');
      if (note) { editFootnote(note); return; }
      const a = e.target.closest('a');
      if (a && (e.ctrlKey || e.metaKey)) {
        const href = a.getAttribute('href');
        if (href.startsWith('#')) body.querySelector(`[id="${CSS.escape(href.slice(1))}"]`)?.scrollIntoView();
        else api.openLink(href);
      }
    });
    body.addEventListener('dblclick', async (e) => {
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
        ['Objets', [b('Tableau', '', insertTable), b('Image', '', insertImage), b('Lien', 'Lien (Ctrl+K)', insertLink), b('Ligne', 'Ligne horizontale', () => cmd('insertHorizontalRule'))]],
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
        { title: 'Colonnes', options: [['', 'Colonnes'], [1, 'Une colonne'], [2, 'Deux colonnes'], [3, 'Trois colonnes']], reset: true, action: (v) => { if (!v) return; remember(); meta.columns = +v; applyPage(); api.changed(); } }]]],
      Révision: [
        ['Commentaires', [b('Nouveau commentaire', 'Commenter la sélection', addComment), b('Volet de révision', 'Commentaires, modifications et notes', () => { review.hidden = !review.hidden; refreshReview(); })]],
        ['Notes', [b('Note de bas de page', '', addFootnote)]],
        ['Suivi', [b('Suivi des modifications', 'Activer ou couper (Ctrl+Maj+E)', toggleTracking), b('Suivante', 'Aller à la modification suivante', nextChange), b('Accepter tout', '', () => resolveAll(true)), b('Refuser tout', '', () => resolveAll(false))]],
      ],
      Publipostage: [
        ['Données', [b('Charger les données', 'Fichier CSV : première ligne = titres des colonnes', loadMergeData), b('Insérer un champ', '', insertField)]],
        ['Résultat', [b('Aperçu', 'Afficher les valeurs ou les champs', () => previewMerge(0)), b('◀', 'Enregistrement précédent', () => previewMerge(-1)), b('▶', 'Enregistrement suivant', () => previewMerge(1)), b('Fusionner', 'Crée un document par enregistrement, séparés par des sauts de page', runMerge)]],
      ],
      Affichage: [['Affichage', [
        b('Plan', 'Afficher le plan du document', () => { outline.hidden = !outline.hidden; refreshOutline(); }),
        b('Statistiques', '', () => { const n = counts(); dialog('Statistiques', [], { cancel: null, ok: 'Fermer', message: `${n.words} mots, ${n.chars} caractères (${n.noSpace} sans les espaces), ${n.paragraphs} paragraphes.` }); }),
        b('Correcteur', 'Activer ou couper le correcteur orthographique', () => { body.spellcheck = !body.spellcheck; body.blur(); body.focus(); toast(`Correcteur ${body.spellcheck ? 'activé' : 'désactivé'}`); })]]],
    });

    container.append(bar, findBar, h('div.work', {}, outline, stage, review), status);
    document.execCommand('defaultParagraphSeparator', false, 'p');

    function load(model) {
      meta = { page: model.page, header: model.header, footer: model.footer, pageNumbers: model.pageNumbers, columns: model.columns || 1, author: meta.author, base: model.base };
      body.innerHTML = model.html;
      merge = { headers: [], rows: [], record: -1 };
      decorate();
      savedRange = null;
      past = []; future = [];
      normalize();
      applyPage();
      refreshOutline();
    }
    load({ ...meta, html: '<p><br></p>' });
    status.querySelector('.count').after(trackBadge);
    body.focus();

    const printContent = () => {
      const notes = Array.from(body.querySelectorAll('.fnref'), (x) => x.dataset.note);
      return h('div.print-doc', { style: body.getAttribute('style') }, ...Array.from(body.cloneNode(true).childNodes),
        notes.length ? h('div.print-notes', {}, h('hr'), ...notes.map((t, i) => h('p', {}, `${i + 1}. ${t}`))) : null);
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
