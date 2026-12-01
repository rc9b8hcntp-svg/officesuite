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
        h('button.rbtn', { type: 'button', onmousedown: keepSelection, onclick: () => it.action(input.value), style: it.style },
          it.label), input);
    }
    return h('button.rbtn', { type: 'button', title: it.title || it.label, id: it.id, style: it.style, onmousedown: keepSelection,
      onclick: (e) => {
        if (it.menu) { const r = e.currentTarget.getBoundingClientRect(); menu(r.left, r.bottom + 2, it.menu); } else it.action();
      } }, it.label, it.menu ? ' ▾' : '');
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
