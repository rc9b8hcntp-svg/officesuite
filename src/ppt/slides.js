'use strict';
// Présentations : éditeur de diapositives et diaporama.
const SlidesApp = (() => {
  const { h, dialog, toast, ribbon, menu } = UI;
  const THEMES = {
    clair: { label: 'Clair', bg: 'FFFFFF', title: '1F2A44', text: '2B2F38', accent: '3267E3' },
    nuit: { label: 'Nuit', bg: '141B2D', title: 'FFFFFF', text: 'D7DCE8', accent: '6C9BFF' },
    craie: { label: 'Tableau vert', bg: '1F4D3A', title: 'FFFFFF', text: 'E4F0EA', accent: 'FFD166' },
    sable: { label: 'Sable', bg: 'F3EBDD', title: '4A3424', text: '4A3F35', accent: 'B5562B' },
    ocean: { label: 'Océan', bg: 'E8F4F8', title: '0B3C5D', text: '1D3B4C', accent: '1B9AAA' },
    violet: { label: 'Violet', bg: '2D1E4F', title: 'FFFFFF', text: 'E5DCF7', accent: 'C79BFF' },
  };
  const LAYOUTS = [['title', 'Diapositive de titre'], ['content', 'Titre et contenu'], ['two', 'Deux contenus'], ['only', 'Titre seul'], ['blank', 'Vide']];
  const SHAPE_NAMES = { rect: 'Rectangle', roundRect: 'Rectangle arrondi', ellipse: 'Ellipse', triangle: 'Triangle', rtTriangle: 'Triangle rectangle', diamond: 'Losange', parallelogram: 'Parallélogramme', pentagon: 'Pentagone', hexagon: 'Hexagone', rightArrow: 'Flèche droite', leftArrow: 'Flèche gauche', upArrow: 'Flèche haut', downArrow: 'Flèche bas', chevron: 'Chevron', star5: 'Étoile', wedgeRectCallout: 'Bulle', plus: 'Croix' };
  const PATHS = {
    triangle: '50,0 100,100 0,100', rtTriangle: '0,0 100,100 0,100', diamond: '50,0 100,50 50,100 0,50', parallelogram: '25,0 100,0 75,100 0,100', pentagon: '50,0 100,38 82,100 18,100 0,38', hexagon: '25,0 75,0 100,50 75,100 25,100 0,50',
    rightArrow: '0,25 60,25 60,0 100,50 60,100 60,75 0,75', leftArrow: '100,25 40,25 40,0 0,50 40,100 40,75 100,75', upArrow: '25,100 25,40 0,40 50,0 100,40 75,40 75,100', downArrow: '25,0 25,60 0,60 50,100 100,60 75,60 75,0',
    chevron: '0,0 70,0 100,50 70,100 0,100 30,50', star5: '50,0 61,38 100,38 69,61 80,100 50,76 20,100 31,61 0,38 39,38', wedgeRectCallout: '0,0 100,0 100,75 45,75 20,100 25,75 0,75', plus: '33,0 67,0 67,33 100,33 100,67 67,67 67,100 33,100 33,67 0,67 0,33 33,33',
  };
  const NS = 'http://www.w3.org/2000/svg';
  const svgEl = (tag, attrs) => { const e = document.createElementNS(NS, tag); for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v); return e; };
  const safeFont = (f) => String(f).replace(/['";\\<>]/g, '');

  // ---------- Texte : modèle <-> HTML ----------
  function parasToNodes(paras) {
    const counters = [];
    return (paras?.length ? paras : [{ runs: [{ t: '', size: 18 }] }]).map((p) => {
      const first = p.runs[0] || {};
      const level = p.level || 0;
      counters.length = level + 1;
      counters[level] = p.bullet === 'number' ? (counters[level] || 0) + 1 : 0;
      const node = h('p', { style: `text-align:${p.align || 'left'};font-size:${first.size || 18}px;margin-left:${level * 28}px;color:#${first.color || '000000'}` });
      if (p.bullet && p.bullet !== 'none') { node.dataset.bullet = p.bullet; node.dataset.mark = p.bullet === 'number' ? `${counters[level]}.` : '•'; }
      if (level) node.dataset.level = level;
      for (const r of p.runs) {
        if (!r.t) continue;
        const css = `font-size:${r.size || 18}px;color:#${r.color || '000000'};font-family:'${safeFont(r.font || 'Calibri')}',Carlito,sans-serif;font-weight:${r.b ? 700 : 400};font-style:${r.i ? 'italic' : 'normal'};text-decoration:${[r.u && 'underline', r.s && 'line-through'].filter(Boolean).join(' ') || 'none'};${r.base ? `vertical-align:${r.base};` : ''}`;
        const span = r.link ? h('a', { href: r.link, style: css }) : h('span', { style: css });
        r.t.split('\n').forEach((t, i) => { if (i) span.append(h('br')); span.append(t); });
        node.append(span);
      }
      if (!node.textContent) {
        node.style.color = '#' + (first.color || '000000');
        node.style.fontFamily = `'${safeFont(first.font || 'Calibri')}'`;
        if (first.b) node.style.fontWeight = 700;
        node.append(h('br'));
      }
      return node;
    });
  }
  function nodesToParas(root, fallback) {
    const paras = [];
    const base = { size: 18, color: '000000', font: 'Calibri', ...fallback };
    const fmt = (el, f) => {
      const g = { ...f }, s = el.style, tag = el.tagName;
      if (tag === 'B' || tag === 'STRONG') g.b = true;
      if (tag === 'I' || tag === 'EM') g.i = true;
      if (tag === 'U') g.u = true;
      if (tag === 'STRIKE' || tag === 'S') g.s = true;
      if (tag === 'SUP') g.base = 'super';
      if (tag === 'SUB') g.base = 'sub';
      if (tag === 'A') g.link = el.getAttribute('href');
      if (tag === 'FONT') { if (el.color) g.color = OOXML.hexOf(el.color) || g.color; if (el.face) g.font = el.face; }
      if (s.fontWeight) g.b = s.fontWeight === 'bold' || +s.fontWeight >= 600;
      if (s.fontStyle) g.i = s.fontStyle === 'italic';
      const deco = s.textDecorationLine || s.textDecoration;
      if (deco) { g.u = deco.includes('underline'); g.s = deco.includes('line-through'); }
      if (s.color) g.color = OOXML.hexOf(s.color) || g.color;
      if (s.fontSize.endsWith('px')) g.size = parseFloat(s.fontSize);
      if (s.fontFamily) g.font = s.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
      if (s.verticalAlign === 'super' || s.verticalAlign === 'sub') g.base = s.verticalAlign;
      return g;
    };
    let current = null;
    let last = base;
    const start = (el) => { current = { align: el?.style.textAlign || 'left', bullet: el?.dataset.bullet || 'none', level: +(el?.dataset.level || 0), runs: [] }; paras.push(current); };
    const walk = (node, f) => {
      if (node.nodeType === 3) { if (node.nodeValue) { if (!current) start(null); current.runs.push({ ...f, t: node.nodeValue.replace(/ /g, ' ') }); last = f; } return; }
      if (node.nodeType !== 1) return;
      if (node.tagName === 'BR') { if (current && node.nextSibling) current.runs.push({ ...f, t: '\n' }); return; }
      const g = fmt(node, f);
      if (['P', 'DIV', 'LI', 'H1', 'H2', 'H3'].includes(node.tagName)) {
        start(node);
        const own = current;
        node.childNodes.forEach((c) => walk(c, g));
        if (!own.runs.length) own.runs.push({ ...g, t: '' });
        current = null;
      } else node.childNodes.forEach((c) => walk(c, g));
    };
    root.childNodes.forEach((c) => walk(c, base));
    return paras.length ? paras : [{ align: 'left', bullet: 'none', level: 0, runs: [{ ...last, t: '' }] }];
  }

  // ---------- Dessin d'un élément ----------
  function renderElement(e) {
    const flip = `${e.flipH ? ' scaleX(-1)' : ''}${e.flipV ? ' scaleY(-1)' : ''}`;
    const node = h('div.el', { style: `left:${e.x}px;top:${e.y}px;width:${e.w}px;height:${e.h}px;transform:rotate(${e.rot || 0}deg)` });
    if (e.type === 'image') node.append(h('img', { src: e.src, alt: '', draggable: false, style: flip ? `transform:${flip}` : '' }));
    else if (e.type === 'line') {
      const w = Math.max(e.w, 1), ht = Math.max(e.h, 1);
      const svg = svgEl('svg', { width: w, height: ht, style: `overflow:visible;transform:${flip || 'none'}` });
      const x2 = e.w, y2 = e.h;
      svg.append(svgEl('line', { x1: 0, y1: 0, x2, y2, stroke: '#' + (e.line || '000000'), 'stroke-width': e.lineW || 2 }));
      if (e.arrow) {
        const a = Math.atan2(y2, x2), len = 6 + (e.lineW || 2) * 2;
        const p = (off) => `${x2 - len * Math.cos(a + off)},${y2 - len * Math.sin(a + off)}`;
        svg.append(svgEl('polygon', { points: `${x2},${y2} ${p(0.45)} ${p(-0.45)}`, fill: '#' + (e.line || '000000') }));
      }
      node.append(svg);
    } else if (e.type === 'table') {
      const total = e.colW.reduce((a, b) => a + b, 0) || 1;
      node.append(h('table', {}, h('colgroup', {}, e.colW.map((w) => h('col', { style: `width:${(w / total) * 100}%` }))),
        h('tbody', {}, e.rows.map((row, r) => h('tr', { style: `height:${e.h / e.rows.length}px` }, row.map((c, k) => {
          if (c.merged) return null;
          const td = h('td', { style: c.fill ? `background:#${c.fill}` : '' }, h('div.cell-text', {}, parasToNodes(c.paras)));
          if (c.colSpan > 1) td.colSpan = c.colSpan;
          if (c.rowSpan > 1) td.rowSpan = c.rowSpan;
          td.dataset.row = r; td.dataset.col = k;
          return td;
        }))))));
    } else {
      if (e.fill || e.line) {
        const svg = svgEl('svg', { class: 'shape-bg', viewBox: `0 0 ${Math.max(e.w, 1)} ${Math.max(e.h, 1)}`, preserveAspectRatio: 'none', style: flip ? `transform:${flip}` : '' });
        const paint = { fill: e.fill ? '#' + e.fill : 'none', stroke: e.line ? '#' + e.line : 'none', 'stroke-width': e.line ? e.lineW || 1 : 0 };
        if (e.shape === 'ellipse') svg.append(svgEl('ellipse', { cx: e.w / 2, cy: e.h / 2, rx: e.w / 2, ry: e.h / 2, ...paint }));
        else if (PATHS[e.shape]) svg.append(svgEl('polygon', { points: PATHS[e.shape].split(' ').map((p) => { const [x, y] = p.split(',').map(Number); return `${(x * e.w) / 100},${(y * e.h) / 100}`; }).join(' '), ...paint }));
        else svg.append(svgEl('rect', { width: e.w, height: e.h, rx: e.shape === 'roundRect' ? Math.min(e.w, e.h) / 6 : 0, ...paint }));
        node.append(svg);
      }
      node.append(h('div.el-text', { style: `justify-content:${{ middle: 'center', bottom: 'flex-end' }[e.valign] || 'flex-start'}` }, h('div.text-inner', {}, parasToNodes(e.paras))));
    }
    return node;
  }
  function renderSlide(deck, slide) {
    const node = h('div.slide', { style: `width:${deck.size.w}px;height:${deck.size.h}px;background:#${slide.bg || 'FFFFFF'}` });
    if (slide.bgImage) { node.style.backgroundImage = `url("${slide.bgImage}")`; node.style.backgroundSize = '100% 100%'; }
    node.append(...slide.els.map(renderElement));
    return node;
  }

  function mount(container, api) {
    let theme = 'clair';
    let deck = { size: { w: 960, h: 540 }, slides: [] };
    let current = 0, selected = [], textEdit = null, zoom = 'fit', scale = 1, copied = null, showing = false;
    let undoStack = [], redoStack = [], clipboardSlide = null;
    const slide = () => deck.slides[current];
    const sel = () => selected[selected.length - 1] || null;

    const para = (text, size, color, extra = {}) => ({ align: extra.align || 'left', bullet: extra.bullet || 'none', level: 0, runs: [{ t: text, size, color, font: 'Calibri', b: !!extra.b }] });
    const textBox = (x, y, w, ht, paras, extra = {}) => ({ type: 'text', shape: 'rect', x, y, w, h: ht, rot: 0, fill: null, line: null, lineW: 1, valign: 'top', paras, ...extra });
    function newSlide(layout) {
      const t = THEMES[theme], W = deck.size.w, H = deck.size.h;
      const els = [];
      if (layout === 'title') {
        els.push(textBox(W * 0.08, H * 0.28, W * 0.84, H * 0.24, [para('', 48, t.title, { align: 'center', b: true })], { role: 'title', valign: 'bottom', hint: 'Titre' }));
        els.push(textBox(W * 0.15, H * 0.56, W * 0.7, H * 0.18, [para('', 24, t.text, { align: 'center' })], { hint: 'Sous-titre' }));
      } else if (layout !== 'blank') {
        els.push(textBox(W * 0.06, H * 0.06, W * 0.88, H * 0.17, [para('', 36, t.title, { b: true })], { role: 'title', valign: 'middle', hint: 'Titre' }));
        const body = (x, w) => textBox(x, H * 0.27, w, H * 0.64, [para('', 24, t.text, { bullet: 'bullet' })], { hint: 'Texte' });
        if (layout === 'content') els.push(body(W * 0.06, W * 0.88));
        if (layout === 'two') els.push(body(W * 0.06, W * 0.43), body(W * 0.51, W * 0.43));
      }
      return { bg: t.bg, notes: '', transition: 'none', els };
    }

    // ---------- Historique ----------
    const snapshot = () => structuredClone({ deck, current });
    function pushUndo(state) { undoStack.push(state); if (undoStack.length > 60) undoStack.shift(); redoStack = []; api.changed(); }
    function edit(fn) { endText(); pushUndo(snapshot()); fn(); refresh(); }
    function history(from, to) {
      endText();
      if (!from.length) return;
      to.push(snapshot());
      ({ deck, current } = from.pop());
      selected = [];
      refresh();
      api.changed();
    }
    const undo = () => history(undoStack, redoStack);
    const redo = () => history(redoStack, undoStack);

    // ---------- Interface ----------
    const thumbs = h('div.thumbs', { 'aria-label': 'Diapositives' });
    const stageInner = h('div.stage-inner');
    const stage = h('div.stage', { tabIndex: 0 }, stageInner);
    const notes = h('textarea.notes', { placeholder: 'Notes du présentateur', 'aria-label': 'Notes du présentateur' });
    const status = h('div.statusbar');
    let notesBefore = null;
    notes.addEventListener('focus', () => { endText(); notesBefore = snapshot(); });
    notes.addEventListener('input', () => { if (notesBefore) { pushUndo(notesBefore); notesBefore = null; } slide().notes = notes.value; api.changed(); });

    function thumb(i) {
      const s = deck.slides[i], k = 150 / deck.size.w;
      const mini = renderSlide(deck, s);
      mini.style.transform = `scale(${k})`;
      return h('div.thumb' + (i === current ? '.on' : '') + (s.hidden ? '.is-hidden' : ''), {
        draggable: true, tabIndex: 0, 'aria-label': `Diapositive ${i + 1}`,
        onclick: () => go(i),
        ondragstart: (e) => e.dataTransfer.setData('text/slide', String(i)),
        ondragover: (e) => e.preventDefault(),
        ondrop: (e) => { e.preventDefault(); const from = e.dataTransfer.getData('text/slide'); if (from !== '' && +from !== i) edit(() => { const [m] = deck.slides.splice(+from, 1); deck.slides.splice(i, 0, m); current = i; }); },
        onkeydown: (e) => { if (e.key === 'Delete') removeSlide(); if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); go(current + (e.key === 'ArrowDown' ? 1 : -1)); thumbs.children[current]?.focus(); } if (e.key === 'Enter') addSlide('content'); },
        oncontextmenu: (e) => { e.preventDefault(); go(i); menu(e.clientX, e.clientY, [
          { label: 'Nouvelle diapositive', action: () => addSlide('content') }, { label: 'Dupliquer', action: duplicateSlide },
          { label: 'Copier', action: () => { clipboardSlide = structuredClone(slide()); } }, { label: 'Coller après', disabled: !clipboardSlide, action: () => edit(() => { deck.slides.splice(current + 1, 0, structuredClone(clipboardSlide)); current++; }) },
          { label: slide().hidden ? 'Afficher au diaporama' : 'Masquer au diaporama', action: () => edit(() => { slide().hidden = !slide().hidden; }) },
          { label: 'Supprimer', disabled: deck.slides.length === 1, action: removeSlide }]); },
      }, h('span.num', {}, i + 1), h('div.mini', { style: `height:${deck.size.h * k}px` }, mini));
    }
    function drawThumbs() { thumbs.replaceChildren(...deck.slides.map((_, i) => thumb(i))); }
    function updateThumb() { thumbs.children[current]?.replaceWith(thumb(current)); }

    function fitScale() { return Math.max(0.1, Math.min((stage.clientWidth - 48) / deck.size.w, (stage.clientHeight - 48) / deck.size.h)) || 1; }
    function drawStage() {
      if (textEdit) return;
      scale = zoom === 'fit' ? fitScale() : zoom;
      const node = renderSlide(deck, slide());
      node.style.transform = `scale(${scale})`;
      Array.from(node.children).forEach((child, i) => {
        const e = slide().els[i];
        child.dataset.index = i;
        if (e.hint && !e.paras.some((p) => p.runs.some((r) => r.t))) { child.classList.add('placeholder'); child.dataset.hint = e.hint; }
        if (e.anim && e.anim !== 'none') child.append(h('span.anim-badge', {}, 'animé'));
      });
      for (const e of selected) {
        const frame = h('div.sel-frame', { style: `left:${e.x}px;top:${e.y}px;width:${e.w}px;height:${e.h}px;transform:rotate(${e.rot || 0}deg);--k:${1 / scale}` });
        if (e === sel()) for (const handle of ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w', 'rotate']) frame.append(h('i.handle.' + handle, { 'data-handle': handle }));
        node.append(frame);
      }
      stageInner.style.width = deck.size.w * scale + 'px';
      stageInner.style.height = deck.size.h * scale + 'px';
      stageInner.replaceChildren(node);
      status.textContent = `Diapositive ${current + 1} sur ${deck.slides.length}`;
    }
    function refresh() {
      current = Math.max(0, Math.min(current, deck.slides.length - 1));
      selected = selected.filter((e) => slide().els.includes(e));
      drawThumbs(); drawStage();
      if (document.activeElement !== notes) notes.value = slide().notes || '';
    }
    function go(i) { endText(); current = Math.max(0, Math.min(i, deck.slides.length - 1)); selected = []; refresh(); }

    function addSlide(layout) { edit(() => { deck.slides.splice(current + 1, 0, newSlide(layout)); current++; selected = []; }); }
    function duplicateSlide() { edit(() => { deck.slides.splice(current + 1, 0, structuredClone(slide())); current++; selected = []; }); }
    function removeSlide() { if (deck.slides.length > 1) edit(() => { deck.slides.splice(current, 1); current = Math.max(0, current - 1); selected = []; }); }

    // ---------- Saisie de texte ----------
    function startText(e, cellRef) {
      endText();
      const index = slide().els.indexOf(e);
      selected = [e]; drawStage();
      const node = stageInner.querySelector(`.el[data-index="${index}"]`);
      if (!node) return;
      let host, model;
      if (e.type === 'table') {
        host = node.querySelector(`td[data-row="${cellRef.r}"][data-col="${cellRef.c}"] .cell-text`);
        model = e.rows[cellRef.r][cellRef.c];
      } else { host = node.querySelector('.text-inner'); model = e; }
      if (!host) return;
      node.classList.remove('placeholder');
      stageInner.querySelector('.sel-frame')?.classList.add('editing');
      host.contentEditable = 'true';
      host.spellcheck = true;
      textEdit = { e, model, host, before: snapshot(), base: { ...model.paras[0]?.runs[0], t: undefined, link: undefined }, dirty: false, range: null };
      host.focus();
      document.execCommand('defaultParagraphSeparator', false, 'p');
      const range = document.createRange();
      range.selectNodeContents(host.lastElementChild || host);
      range.collapse(false);
      getSelection().removeAllRanges(); getSelection().addRange(range);
      host.addEventListener('input', () => { textEdit.dirty = true; api.changed(); });
      host.addEventListener('paste', (ev) => { ev.preventDefault(); document.execCommand('insertText', false, ev.clipboardData.getData('text/plain')); });
      host.addEventListener('keydown', (ev) => {
        ev.stopPropagation();
        if (ev.key === 'Escape') { endText(); drawStage(); stage.focus(); }
        if (ev.key === 'Tab') {
          ev.preventDefault();
          for (const p of activeParas()) { const level = Math.max(0, Math.min(4, +(p.dataset.level || 0) + (ev.shiftKey ? -1 : 1))); p.dataset.level = level; p.style.marginLeft = level * 28 + 'px'; }
          textEdit.dirty = true;
        }
        const k = ev.key.toLowerCase();
        if ((ev.ctrlKey || ev.metaKey) && ['b', 'i', 'u'].includes(k)) { ev.preventDefault(); format({ b: 'bold', i: 'italic', u: 'underline' }[k]); }
        if ((ev.ctrlKey || ev.metaKey) && k === 's') document.dispatchEvent(new CustomEvent('office:save'));
      });
    }
    function flushText() {
      if (!textEdit || !textEdit.dirty) return;
      textEdit.model.paras = nodesToParas(textEdit.host, textEdit.base);
    }
    function endText() {
      if (!textEdit) return;
      flushText();
      const { dirty, before } = textEdit;
      textEdit = null;
      getSelection().removeAllRanges();
      if (dirty) { pushUndo(before); updateThumb(); }
    }
    document.addEventListener('selectionchange', () => { const s = getSelection(); if (textEdit && s.rangeCount && textEdit.host.contains(s.anchorNode)) textEdit.range = s.getRangeAt(0).cloneRange(); });
    function restoreRange() { textEdit.host.focus(); if (textEdit.range) { getSelection().removeAllRanges(); getSelection().addRange(textEdit.range); } }
    function activeParas() {
      const all = Array.from(textEdit.host.querySelectorAll(':scope > p, :scope > div'));
      const s = getSelection();
      const range = s.rangeCount && textEdit.host.contains(s.anchorNode) ? s.getRangeAt(0) : textEdit.range;
      if (!range) return all;
      if (range.collapsed) return all.filter((p) => p.contains(range.startContainer));
      return all.filter((p) => range.intersectsNode(p));
    }

    // Mise en forme : la sélection en cours de saisie, sinon tout le texte des objets sélectionnés
    function eachRun(fn) {
      const targets = selected.filter((e) => e.paras || e.rows);
      if (!targets.length) { toast('Sélectionne un objet contenant du texte.'); return; }
      edit(() => { for (const e of targets) for (const holder of e.rows ? e.rows.flat() : [e]) for (const p of holder.paras) { for (const r of p.runs) fn(r, p); } });
    }
    function format(command, value) {
      if (textEdit) {
        restoreRange();
        document.execCommand('styleWithCSS', false, true);
        document.execCommand(command, false, value);
        textEdit.dirty = true; api.changed();
        return;
      }
      const prop = { bold: 'b', italic: 'i', underline: 'u', strikeThrough: 's' }[command];
      if (prop) { const on = !sel()?.paras?.[0]?.runs[0]?.[prop]; eachRun((r) => { r[prop] = on; }); }
      else if (command === 'foreColor') eachRun((r) => { r.color = OOXML.hexOf(value); });
      else if (command === 'fontName') eachRun((r) => { r.font = value; });
    }
    function fontSize(v) {
      if (textEdit) {
        restoreRange();
        if (getSelection().isCollapsed) { for (const p of activeParas()) { p.style.fontSize = v + 'px'; p.querySelectorAll('[style]').forEach((c) => { c.style.fontSize = v + 'px'; }); } }
        else {
          document.execCommand('styleWithCSS', false, false);
          document.execCommand('fontSize', false, '7');
          for (const f of textEdit.host.querySelectorAll('font[size="7"]')) { const span = h('span', { style: `font-size:${v}px` }); span.append(...f.childNodes); span.querySelectorAll('[style]').forEach((c) => { c.style.fontSize = ''; }); f.replaceWith(span); }
        }
        textEdit.dirty = true; api.changed();
      } else eachRun((r) => { r.size = +v; });
    }
    function paragraph(patch) {
      if (textEdit) {
        restoreRange();
        for (const p of activeParas()) {
          if (patch.align) p.style.textAlign = patch.align;
          if (patch.bullet) {
            const next = p.dataset.bullet === patch.bullet ? 'none' : patch.bullet;
            if (next === 'none') { delete p.dataset.bullet; delete p.dataset.mark; } else { p.dataset.bullet = next; p.dataset.mark = next === 'number' ? `${activeParas().indexOf(p) + 1}.` : '•'; }
          }
        }
        textEdit.dirty = true; api.changed();
        return;
      }
      const bulletOn = patch.bullet && sel()?.paras?.[0]?.bullet !== patch.bullet;
      eachRun((_, p) => { if (patch.align) p.align = patch.align; if (patch.bullet) p.bullet = bulletOn ? patch.bullet : 'none'; });
    }

    // ---------- Objets ----------
    function insert(e) { edit(() => { slide().els.push(e); selected = [e]; }); }
    const centered = (w, ht) => ({ x: (deck.size.w - w) / 2, y: (deck.size.h - ht) / 2, w, h: ht, rot: 0 });
    const addText = () => { const e = textBox(0, 0, 0, 0, [para('', 24, THEMES[theme].text)], { ...centered(360, 60), hint: 'Texte' }); insert(e); startText(e); };
    const addShape = (shape) => insert({ type: 'shape', shape, ...centered(220, 150), fill: THEMES[theme].accent, line: null, lineW: 1, valign: 'middle', paras: [para('', 20, 'FFFFFF', { align: 'center' })] });
    const addLine = (arrow) => insert({ type: 'line', x: deck.size.w * 0.3, y: deck.size.h / 2, w: deck.size.w * 0.4, h: 0, rot: 0, line: THEMES[theme].accent, lineW: 3, arrow });
    async function addImage() {
      const img = await UI.pickImage();
      if (!img) return;
      const k = Math.min(1, (deck.size.w * 0.7) / img.w, (deck.size.h * 0.7) / img.h);
      insert({ type: 'image', src: img.src, ...centered(img.w * k, img.h * k) });
    }
    async function addTable() {
      const v = await dialog('Insérer un tableau', [{ name: 'rows', label: 'Lignes', type: 'number', value: 3 }, { name: 'cols', label: 'Colonnes', type: 'number', value: 3 }]);
      if (!v) return;
      const rows = Math.max(1, Math.min(20, +v.rows || 1)), cols = Math.max(1, Math.min(12, +v.cols || 1));
      const t = THEMES[theme];
      insert({ type: 'table', ...centered(deck.size.w * 0.8, rows * 44), colW: Array(cols).fill((deck.size.w * 0.8) / cols),
        rows: Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, () => ({ fill: r === 0 ? t.accent : 'FFFFFF', paras: [para('', 18, r === 0 ? 'FFFFFF' : '1F2430', { b: r === 0 })] }))) });
    }
    function tableOp(op) {
      const e = sel();
      if (e?.type !== 'table') { toast('Sélectionne un tableau.'); return; }
      edit(() => {
        const blank = (model) => ({ fill: model.fill, paras: [para('', model.paras[0]?.runs[0]?.size || 18, model.paras[0]?.runs[0]?.color || '1F2430')] });
        const rowH = e.h / e.rows.length;
        if (op === 'addRow') { e.rows.push(e.rows[e.rows.length - 1].map(blank)); e.h += rowH; }
        if (op === 'delRow' && e.rows.length > 1) { e.rows.pop(); e.h -= rowH; }
        if (op === 'addCol') { e.rows.forEach((r) => r.push(blank(r[r.length - 1]))); e.colW.push(e.colW[e.colW.length - 1]); }
        if (op === 'delCol' && e.colW.length > 1) { e.rows.forEach((r) => r.pop()); e.colW.pop(); }
        const total = e.colW.reduce((a, b) => a + b, 0);
        e.colW = e.colW.map((w) => (w * e.w) / total);
      });
    }
    const needSelection = (fn) => () => { if (!selected.length) { toast('Sélectionne d’abord un objet.'); return; } edit(fn); };
    const remove = needSelection(() => { slide().els = slide().els.filter((e) => !selected.includes(e)); selected = []; });
    const duplicate = needSelection(() => { const copies = selected.map((e) => ({ ...structuredClone(e), x: e.x + 16, y: e.y + 16 })); slide().els.push(...copies); selected = copies; });
    const order = (front) => needSelection(() => { const rest = slide().els.filter((e) => !selected.includes(e)); slide().els = front ? [...rest, ...selected] : [...selected, ...rest]; })();
    const align = (how) => needSelection(() => {
      for (const e of selected) {
        if (how === 'left') e.x = 0; if (how === 'center') e.x = (deck.size.w - e.w) / 2; if (how === 'right') e.x = deck.size.w - e.w;
        if (how === 'top') e.y = 0; if (how === 'middle') e.y = (deck.size.h - e.h) / 2; if (how === 'bottom') e.y = deck.size.h - e.h;
      }
    })();
    const paint = (prop, value) => needSelection(() => { for (const e of selected) { if (e.type === 'table' && prop === 'fill') e.rows.flat().forEach((c) => { c.fill = value; }); else if (e.type !== 'image') { e[prop] = value; if (e.type === 'text' && value) e.type = 'shape'; } } })();
    const rotate = (d) => needSelection(() => { for (const e of selected) e.rot = ((e.rot || 0) + d + 360) % 360; })();

    function applyTheme(name) {
      if (!name) return;
      const t = THEMES[name], old = THEMES[theme];
      edit(() => {
        theme = name;
        for (const s of deck.slides) {
          s.bg = t.bg; delete s.bgImage;
          for (const e of s.els) {
            if (e.type === 'shape' && e.fill === old.accent) e.fill = t.accent;
            if (e.type === 'line' && e.line === old.accent) e.line = t.accent;
            if (e.type === 'table') { e.rows[0]?.forEach((c) => { c.fill = t.accent; }); continue; }
            if (e.type === 'text') for (const p of e.paras || []) for (const r of p.runs) r.color = e.role === 'title' ? t.title : t.text;
          }
        }
      });
    }
    async function slideSize(v) {
      if (!v) return;
      const next = v === '4:3' ? { w: 720, h: 540 } : { w: 960, h: 540 };
      edit(() => { const k = next.w / deck.size.w; for (const s of deck.slides) for (const e of s.els) { e.x *= k; e.w *= k; if (e.colW) e.colW = e.colW.map((w) => w * k); } deck.size = next; });
    }

    // ---------- Souris ----------
    const point = (ev) => { const r = stageInner.getBoundingClientRect(); return { x: (ev.clientX - r.left) / scale, y: (ev.clientY - r.top) / scale }; };
    // Double-clic détecté ici : la diapo est redessinée au premier clic, le « dblclick » du navigateur se perd
    let lastClick = { time: 0, x: 0, y: 0 };
    stage.addEventListener('pointerdown', (ev) => {
      if (textEdit && textEdit.host.contains(ev.target)) return;
      const twice = ev.button === 0 && ev.timeStamp - lastClick.time < 450 && Math.abs(ev.clientX - lastClick.x) + Math.abs(ev.clientY - lastClick.y) < 8;
      lastClick = { time: twice ? 0 : ev.timeStamp, x: ev.clientX, y: ev.clientY };
      if (twice && !(ev.target.dataset.handle === 'rotate')) { ev.preventDefault(); openText(ev); return; }
      const handle = ev.target.dataset.handle;
      const elNode = ev.target.closest('.el');
      if (!handle) endText();
      ev.preventDefault();
      stage.focus();
      if (!handle) {
        const e = elNode ? slide().els[+elNode.dataset.index] : null;
        if (!e) selected = [];
        else if (ev.shiftKey) selected = selected.includes(e) ? selected.filter((x) => x !== e) : [...selected, e];
        else if (!selected.includes(e)) selected = [e];
        drawStage();
        if (!e || ev.button !== 0) return;
      } else endText();
      const start = point(ev), before = snapshot();
      const originals = selected.map((e) => ({ ...e, colW: e.colW && [...e.colW] }));
      let moved = false;
      const onMove = (m) => {
        const p = point(m);
        let dx = p.x - start.x, dy = p.y - start.y;
        if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return;
        moved = true;
        if (!handle) {
          selected.forEach((e, i) => {
            e.x = originals[i].x + dx; e.y = originals[i].y + dy;
            // Aimantation au centre de la diapositive
            if (!m.altKey) { if (Math.abs(e.x + e.w / 2 - deck.size.w / 2) < 6) e.x = (deck.size.w - e.w) / 2; if (Math.abs(e.y + e.h / 2 - deck.size.h / 2) < 6) e.y = (deck.size.h - e.h) / 2; }
          });
        } else {
          const e = sel(), o = originals[selected.length - 1];
          if (handle === 'rotate') {
            let angle = (Math.atan2(p.y - (o.y + o.h / 2), p.x - (o.x + o.w / 2)) * 180) / Math.PI + 90;
            if (m.shiftKey) angle = Math.round(angle / 15) * 15;
            e.rot = Math.round((angle + 360) % 360);
          } else {
            // Déplacement exprimé dans le repère de l'objet tourné
            const a = ((o.rot || 0) * Math.PI) / 180;
            const lx = dx * Math.cos(a) + dy * Math.sin(a), ly = -dx * Math.sin(a) + dy * Math.cos(a);
            const hx = handle.includes('e') ? 1 : handle.includes('w') ? -1 : 0, hy = handle.includes('s') ? 1 : handle.includes('n') ? -1 : 0;
            const min = e.type === 'line' ? 0 : 12;
            let w = Math.max(min, o.w + hx * lx), ht = Math.max(min, o.h + hy * ly);
            if ((m.shiftKey || e.type === 'image') && hx && hy && o.w && o.h) { const k = Math.max(w / o.w, ht / o.h); w = o.w * k; ht = o.h * k; }
            const cx = (hx * (w - o.w)) / 2, cy = (hy * (ht - o.h)) / 2;
            e.w = w; e.h = ht;
            e.x = o.x + o.w / 2 + cx * Math.cos(a) - cy * Math.sin(a) - w / 2;
            e.y = o.y + o.h / 2 + cx * Math.sin(a) + cy * Math.cos(a) - ht / 2;
            if (e.colW && o.w) e.colW = o.colW.map((c) => (c * w) / o.w);
          }
        }
        drawStage();
      };
      const onUp = () => { removeEventListener('pointermove', onMove); removeEventListener('pointerup', onUp); if (moved) { pushUndo(before); updateThumb(); } };
      addEventListener('pointermove', onMove);
      addEventListener('pointerup', onUp);
    });
    function openText(ev) {
      // Le cadre de sélection recouvre l'objet : on prend l'objet sélectionné
      const node = ev.target.closest('.el');
      const e = node ? slide().els[+node.dataset.index] : sel();
      if (!e) return;
      if (e.type === 'table') {
        const cell = document.elementsFromPoint(ev.clientX, ev.clientY).find((x) => x.tagName === 'TD');
        if (cell) startText(e, { r: +cell.dataset.row, c: +cell.dataset.col });
      } else if (e.paras) startText(e);
    }
    stage.addEventListener('keydown', (ev) => {
      if (textEdit) return;
      const ctrl = ev.ctrlKey || ev.metaKey, k = ev.key.toLowerCase();
      const arrows = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
      if (arrows[ev.key]) {
        ev.preventDefault();
        if (selected.length) { const step = ev.shiftKey ? 10 : 1; edit(() => selected.forEach((e) => { e.x += arrows[ev.key][0] * step; e.y += arrows[ev.key][1] * step; })); }
        else go(current + arrows[ev.key][0] + arrows[ev.key][1]);
      } else if (ev.key === 'Delete' || ev.key === 'Backspace') { ev.preventDefault(); if (selected.length) remove(); }
      else if (ctrl && k === 'z') { ev.preventDefault(); if (ev.shiftKey) redo(); else undo(); }
      else if (ctrl && k === 'y') { ev.preventDefault(); redo(); }
      else if (ctrl && k === 'd') { ev.preventDefault(); if (selected.length) duplicate(); else duplicateSlide(); }
      else if (ctrl && k === 'a') { ev.preventDefault(); selected = [...slide().els]; drawStage(); }
      else if (ctrl && k === 'c' && selected.length) copied = structuredClone(selected);
      else if (ctrl && k === 'x' && selected.length) { copied = structuredClone(selected); remove(); }
      else if (ctrl && k === 'v' && copied) edit(() => { const next = structuredClone(copied); next.forEach((e) => { e.x += 12; e.y += 12; }); copied = structuredClone(next); slide().els.push(...next); selected = next; });
      else if (ev.key === 'Enter' && sel()?.paras) { ev.preventDefault(); startText(sel()); }
      else if (ev.key === 'Escape') { selected = []; drawStage(); }
    });

    // ---------- Diaporama ----------
    function present(from) {
      endText();
      if (showing) return;
      const visible = deck.slides.map((s, i) => i).filter((i) => !deck.slides[i].hidden);
      if (!visible.length) { toast('Toutes les diapositives sont masquées.'); return; }
      showing = true;
      let pos = Math.max(0, visible.findIndex((i) => i >= from)), step = 0, steps = [], digits = '';
      const area = h('div.show-area');
      const notesPane = h('div.show-notes', { hidden: true });
      const laser = h('div.laser', { hidden: true });
      const overlay = h('div.show', { tabIndex: 0, role: 'dialog', 'aria-label': 'Diaporama' }, area, notesPane, laser);
      const started = Date.now();
      const draw = (animate) => {
        const s = deck.slides[visible[pos]];
        const node = renderSlide(deck, s);
        node.style.setProperty('--k', Math.min(innerWidth / deck.size.w, innerHeight / deck.size.h));
        steps = [];
        s.els.forEach((e, i) => { if (e.anim && e.anim !== 'none') steps.push({ node: node.children[i], anim: e.anim }); });
        steps.forEach((x, i) => { if (i >= step) x.node.style.visibility = 'hidden'; });
        const wrap = h('div.show-slide' + (animate && s.transition !== 'none' ? '.tr-' + s.transition : ''), {}, node);
        area.replaceChildren(wrap);
        updateNotes();
      };
      const updateNotes = () => {
        const s = deck.slides[visible[pos]], t = Math.floor((Date.now() - started) / 1000);
        notesPane.textContent = `${pos + 1} / ${visible.length}   ${String(Math.floor(t / 60)).padStart(2, '0')}:${String(t % 60).padStart(2, '0')}\n${s.notes || '(pas de notes)'}`;
      };
      const timer = setInterval(updateNotes, 1000);
      const next = () => {
        if (step < steps.length) { const x = steps[step++]; x.node.style.visibility = ''; x.node.classList.add('anim-' + x.anim); }
        else if (pos < visible.length - 1) { pos++; step = 0; draw(true); }
        else end();
      };
      const prev = () => {
        if (step > 0) { step--; draw(false); }
        else if (pos > 0) { pos--; step = Infinity; draw(false); step = steps.length; }
      };
      const end = () => {
        showing = false; clearInterval(timer); overlay.remove(); removeEventListener('resize', onResize);
        api.fullscreen(false);
        go(visible[pos]); stage.focus();
      };
      const onResize = () => draw(false);
      overlay.addEventListener('click', (ev) => { const a = ev.target.closest('a'); if (a) { ev.preventDefault(); api.openLink(a.getAttribute('href')); } else next(); });
      overlay.addEventListener('contextmenu', (ev) => { ev.preventDefault(); prev(); });
      overlay.addEventListener('pointermove', (ev) => { laser.style.left = ev.clientX + 'px'; laser.style.top = ev.clientY + 'px'; });
      overlay.addEventListener('keydown', (ev) => {
        ev.preventDefault(); ev.stopPropagation();
        const k = ev.key;
        if (k === 'Escape') end();
        else if (k === 'Enter' && digits) { pos = Math.max(0, Math.min(visible.length - 1, +digits - 1)); step = 0; digits = ''; draw(true); }
        else if (['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown'].includes(k)) next();
        else if (['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp'].includes(k)) prev();
        else if (k === 'Home') { pos = 0; step = 0; draw(false); }
        else if (k === 'End') { pos = visible.length - 1; step = 0; draw(false); }
        else if (k.toLowerCase() === 'b') overlay.classList.toggle('black');
        else if (k.toLowerCase() === 'w') overlay.classList.toggle('white');
        else if (k.toLowerCase() === 'n') notesPane.hidden = !notesPane.hidden;
        else if (k.toLowerCase() === 'l') { laser.hidden = !laser.hidden; overlay.classList.toggle('with-laser'); }
        else if (/\d/.test(k)) digits += k;
      });
      document.body.append(overlay);
      addEventListener('resize', onResize);
      api.fullscreen(true);
      draw(true);
      overlay.focus();
    }

    // ---------- Ruban ----------
    const b = (label, title, action, style) => ({ label, title, action, style });
    const bar = ribbon({
      Accueil: [
        ['Historique', [b('↶', 'Annuler (Ctrl+Z)', undo), b('↷', 'Rétablir (Ctrl+Y)', redo)]],
        ['Diapositives', [{ label: '+ Diapositive', menu: LAYOUTS.map(([id, label]) => ({ label, action: () => addSlide(id) })) }, b('Dupliquer', '', duplicateSlide), b('Supprimer', 'Supprimer la diapositive', removeSlide)]],
        ['Police', [
          { title: 'Police', width: 130, options: ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Trebuchet MS', 'Courier New', 'Comic Sans MS'], action: (v) => format('fontName', v) },
          { title: 'Taille', width: 62, options: [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 48, 60, 72, 96], value: 24, action: fontSize },
          b('G', 'Gras', () => format('bold'), 'font-weight:800'), b('I', 'Italique', () => format('italic'), 'font-style:italic'), b('S', 'Souligné', () => format('underline'), 'text-decoration:underline'), b('ab', 'Barré', () => format('strikeThrough'), 'text-decoration:line-through'),
          { color: '#c62828', label: 'A', title: 'Couleur du texte', style: 'border-bottom:3px solid #c62828', action: (v) => format('foreColor', v) }]],
        ['Paragraphe', [b('• ≡', 'Puces', () => paragraph({ bullet: 'bullet' })), b('1. ≡', 'Numérotation', () => paragraph({ bullet: 'number' })), b('⯇≡', 'Aligner à gauche', () => paragraph({ align: 'left' })), b('≡', 'Centrer', () => paragraph({ align: 'center' })), b('≡⯈', 'Aligner à droite', () => paragraph({ align: 'right' })),
          { title: 'Position verticale du texte', options: [['', 'Texte : vertical'], ['top', 'En haut'], ['middle', 'Au milieu'], ['bottom', 'En bas']], reset: true, action: (v) => { if (v) needSelection(() => selected.forEach((e) => { e.valign = v; }))(); } }]],
      ],
      Insertion: [['Objets', [b('Zone de texte', '', addText), b('Image', '', addImage), b('Tableau', '', addTable), { label: 'Formes', menu: Object.entries(SHAPE_NAMES).map(([id, label]) => ({ label, action: () => addShape(id) })) }, b('Ligne', '', () => addLine(false)), b('Flèche', '', () => addLine(true)),
        b('Lien', 'Lien sur tout le texte de l’objet', async () => { const v = await dialog('Lien', [{ name: 'url', label: 'Adresse', value: 'https://' }]); if (v && /^(https?:\/\/|mailto:).+/i.test(v.url)) { if (textEdit) format('createLink', v.url); else eachRun((r) => { r.link = v.url; }); } })]],
        ['Tableau', [b('+ ligne', '', () => tableOp('addRow')), b('− ligne', '', () => tableOp('delRow')), b('+ colonne', '', () => tableOp('addCol')), b('− colonne', '', () => tableOp('delCol'))]]],
      Objet: [
        ['Couleurs', [{ color: '#3267e3', label: 'Remplissage', title: 'Couleur de remplissage', action: (v) => paint('fill', OOXML.hexOf(v)) }, b('Sans', 'Aucun remplissage', () => paint('fill', null)), { color: '#1f2430', label: 'Contour', title: 'Couleur du contour', action: (v) => paint('line', OOXML.hexOf(v)) }, { title: 'Épaisseur', options: [['', 'Épaisseur'], 1, 2, 3, 4, 6, 10], reset: true, action: (v) => v && paint('lineW', +v) }]],
        ['Disposition', [b('Premier plan', '', () => order(true)), b('Arrière-plan', '', () => order(false)),
          { label: 'Aligner', menu: [['À gauche', 'left'], ['Centrer', 'center'], ['À droite', 'right'], ['En haut', 'top'], ['Au milieu', 'middle'], ['En bas', 'bottom']].map(([label, how]) => ({ label, action: () => align(how) })) },
          b('↻ 90°', 'Pivoter', () => rotate(90)), b('Dupliquer', '', duplicate), b('Supprimer', '', remove)]],
      ],
      Conception: [['Thème', [{ title: 'Thème', width: 140, options: [['', 'Choisir un thème'], ...Object.entries(THEMES).map(([k, t]) => [k, t.label])], reset: true, action: applyTheme }]],
        ['Fond de la diapositive', [{ color: '#ffffff', label: 'Couleur', title: 'Couleur de fond', action: (v) => edit(() => { slide().bg = OOXML.hexOf(v); delete slide().bgImage; }) }, b('Image', 'Image de fond', async () => { const img = await UI.pickImage(); if (img) edit(() => { slide().bgImage = img.src; }); })]],
        ['Format', [{ title: 'Format des diapositives', options: [['', 'Format'], '16:9', '4:3'], reset: true, action: slideSize }]]],
      Animation: [['Transition de la diapositive', [{ title: 'Transition', width: 150, options: [['', 'Transition'], ['none', 'Aucune'], ['fade', 'Fondu'], ['push', 'Poussée'], ['wipe', 'Balayage']], reset: true, action: (v) => v && edit(() => { slide().transition = v; }) }, b('Partout', 'Appliquer la transition à toutes les diapositives', () => edit(() => deck.slides.forEach((s) => { s.transition = slide().transition; })))]],
        ['Entrée de l’objet (au clic)', [{ title: 'Animation', width: 150, options: [['', 'Animation'], ['none', 'Aucune'], ['appear', 'Apparaître'], ['fade', 'Fondu'], ['fly', 'Venir du bas']], reset: true, action: (v) => { if (v) needSelection(() => selected.forEach((e) => { e.anim = v; }))(); } }]]],
      Diaporama: [['Présenter', [b('▶ Depuis le début', 'F5', () => present(0)), b('▶ Diapositive actuelle', 'Maj+F5', () => present(current)),
        b('Aide', '', () => dialog('Pendant le diaporama', [], { cancel: null, ok: 'Fermer', message: 'Clic, Espace ou → : suivant. Clic droit ou ← : précédent. N : notes et chronomètre. L : pointeur laser. B : écran noir. W : écran blanc. Un numéro puis Entrée : aller à la diapositive. Échap : quitter.' }))]]],
      Affichage: [['Zoom', [{ title: 'Zoom', options: [['fit', 'Ajuster'], [0.5, '50 %'], [0.75, '75 %'], [1, '100 %'], [1.5, '150 %'], [2, '200 %']], action: (v) => { endText(); zoom = v === 'fit' ? 'fit' : +v; drawStage(); } }]]],
    });

    container.append(bar, h('div.work', {}, thumbs, h('div.slide-col', {}, stage, notes)), status);
    new ResizeObserver(() => { if (!textEdit) drawStage(); }).observe(stage);

    function load(model) {
      textEdit = null; selected = []; current = 0; undoStack = []; redoStack = [];
      deck = { size: model.size, slides: model.slides };
      refresh();
    }
    deck.slides.push(newSlide('title'));
    refresh();

    return {
      formats: ['pptx'],
      async open(bytes) { const model = await PPTX.read(bytes); load(model); return model.warnings; },
      async save(_ext, title) { flushText(); return PPTX.write(deck, title); },
      print() {
        endText();
        UI.setPageStyle(`@page { size: ${deck.size.w}pt ${deck.size.h}pt; margin: 0; }`);
        return h('div.print-slides', {}, deck.slides.filter((s) => !s.hidden).map((s) => { const n = renderSlide(deck, s); n.style.zoom = 96 / 72; return h('div.print-slide', {}, n); }));
      },
      key(e) { if (e.key === 'F5') { e.preventDefault(); present(e.shiftKey ? current : 0); } },
      debug: { get deck() { return deck; }, addSlide, present, startText: (i) => startText(slide().els[i]), endText },
    };
  }
  return { mount, renderSlide, parasToNodes, nodesToParas };
})();
