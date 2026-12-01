'use strict';
// Tableur : calcul, grille virtualisée, édition et graphiques.
const ExcelApp = (() => {
  const { h, dialog, toast, ribbon, menu } = UI;
  const DEF_W = 88, DEF_H = 22, HEAD_W = 48, HEAD_H = 22;
  const FORMATS = [['', 'Standard'], ['0', 'Nombre entier'], ['0.00', 'Nombre (2 déc.)'], ['#,##0.00', 'Milliers'], ['#,##0.00 €', 'Monétaire (€)'], ['[$$-409]#,##0.00', 'Dollar'], ['0%', 'Pourcentage'], ['0.00%', 'Pourcentage (2 déc.)'], ['dd/mm/yyyy', 'Date'], ['d mmmm yyyy', 'Date longue'], ['hh:mm', 'Heure'], ['0.00E+00', 'Scientifique'], ['@', 'Texte']];
  const key = (r, c) => r + ',' + c;
  const unkey = (k) => k.split(',').map(Number);
  const inBox = (b, r, c) => r >= b.r1 && r <= b.r2 && c >= b.c1 && c <= b.c2;
  const overlap = (a, b) => a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1;

  // ============ Calcul ============
  function createCalc(getBook) {
    let values = new Map(), running = new Set(), sizes = new Map(), spills = new Map();
    const sheetIndex = (name, from) => (name === null ? from : getBook().sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase()));
    // Résultats sur plusieurs cellules : map = cellules remplies, areas = taille de chaque formule
    function spillState(si) {
      let state = spills.get(si);
      if (!state) {
        const pending = new Map();
        for (const [k, cell] of Object.entries(getBook().sheets[si].cells)) if (cell.f !== undefined && FX.isDynamic(cell.f)) pending.set(k, unkey(k));
        state = { map: new Map(), areas: new Map(), pending };
        spills.set(si, state);
      }
      return state;
    }
    // Une propagation ne va que vers la droite et le bas : seules ces formules peuvent atteindre (r, c)
    function settle(si, r = Infinity, c = Infinity) {
      const state = spillState(si);
      if (!state.pending.size) return state;
      for (const [k, [a, b]] of [...state.pending]) if (a <= r && b <= c && !running.has(si + ':' + k)) value(si, a, b);
      return state;
    }
    function size(si) {
      if (!sizes.has(si)) {
        let r = 0, c = 0;
        for (const k of Object.keys(getBook().sheets[si].cells)) { const [a, b] = unkey(k); if (a > r) r = a; if (b > c) c = b; }
        const max = { r, c };
        sizes.set(si, max);
        for (const [k, area] of spillState(si).areas) grow(max, unkey(k), area);
        settle(si);
      }
      return sizes.get(si);
    }
    const grow = (max, [r, c], area) => { max.r = Math.max(max.r, r + area.h - 1); max.c = Math.max(max.c, c + area.w - 1); };
    function spread(si, r, c, rows) {
      const sh = getBook().sheets[si], state = spillState(si);
      const height = rows.length, width = rows[0].length;
      if (height * width > 100000) return new FX.Err(FX.E.num);
      for (let i = 0; i < height; i++) for (let j = 0; j < width; j++) {
        if (!i && !j) continue;
        const k = key(r + i, c + j), other = sh.cells[k];
        if ((other && (other.f !== undefined || (other.v !== undefined && other.v !== ''))) || state.map.has(k)) return new FX.Err(FX.E.spill);
      }
      if (sh.merges.some((m) => overlap(m, { r1: r, c1: c, r2: r + height - 1, c2: c + width - 1 }))) return new FX.Err(FX.E.spill);
      const anchor = key(r, c);
      for (let i = 0; i < height; i++) for (let j = 0; j < width; j++) if (i || j) state.map.set(key(r + i, c + j), { v: rows[i][j] ?? 0, anchor });
      state.areas.set(anchor, { h: height, w: width });
      if (sizes.has(si)) grow(sizes.get(si), [r, c], { h: height, w: width });
      return rows[0][0] ?? 0;
    }
    function value(si, r, c) {
      const sh = getBook().sheets[si];
      const cell = sh?.cells[key(r, c)];
      if (!cell || (cell.f === undefined && (cell.v === undefined || cell.v === ''))) {
        if (!sh) return null;
        const hit = settle(si, r, c).map.get(key(r, c));
        return hit ? hit.v : cell?.v ?? null;
      }
      if (cell.f === undefined) return cell.v;
      const id = si + ':' + key(r, c);
      if (values.has(id)) return values.get(id);
      if (running.has(id)) return new FX.Err(FX.E.cycle);
      running.add(id);
      const dynamic = FX.isDynamic(cell.f);
      let result;
      try {
        result = FX.evaluate(FX.parse(cell.f), {
          r, c, array: dynamic,
          cell: (name, rr, cc) => { const i = sheetIndex(name, si); if (i < 0) throw new FX.Err(FX.E.ref); return value(i, rr, cc); },
          size: (name) => { const i = sheetIndex(name, si); if (i < 0) throw new FX.Err(FX.E.ref); return size(i); },
          name: (n) => getBook().names[n],
          isFormula: (name, rr, cc) => getBook().sheets[sheetIndex(name, si)]?.cells[key(rr, cc)]?.f !== undefined,
        });
        if (result && result.rows) result = spread(si, r, c, result.rows);
      } catch (e) {
        result = new FX.Err(e instanceof FX.Err ? e.code : e instanceof RangeError ? FX.E.num : FX.E.val);
        // Fonction non gérée : on garde la valeur calculée par le logiciel d'origine
        if (result.code === FX.E.name && cell.cached !== undefined) result = cell.cached;
      }
      running.delete(id);
      values.set(id, result);
      if (dynamic) spillState(si).pending.delete(key(r, c));
      return result;
    }
    // Valeurs d'une plage écrite « Feuil1!$A$1:$A$5 » (graphiques, listes)
    function range(ref, from) {
      let b;
      try { b = FX.refBounds(ref); } catch (e) { return []; }
      const i = sheetIndex(b.sheet, from);
      if (i < 0 || !Number.isFinite(b.r1) || !Number.isFinite(b.c1)) return [];
      const out = [], max = size(i);
      for (let r = b.r1; r <= Math.min(b.r2, Math.max(max.r, b.r1)) && out.length < 5000; r++) {
        for (let c = b.c1; c <= Math.min(b.c2, Math.max(max.c, b.c1)); c++) { const v = value(i, r, c); out.push(v instanceof FX.Err ? null : v); }
      }
      return out;
    }
    // Toutes les cellules remplies par propagation sur une feuille
    function spilled(si) { size(si); return settle(si); }
    return { value, range, size, spilled, reset() { values = new Map(); running = new Set(); sizes = new Map(); spills = new Map(); } };
  }

  // ============ Graphiques (SVG) ============
  const NS = 'http://www.w3.org/2000/svg';
  const s = (tag, attrs, text) => { const e = document.createElementNS(NS, tag); for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v); if (text !== undefined) e.textContent = text; return e; };
  function drawChart(o, data, w, ht) {
    const colors = XLSX.CHART_COLORS.map((c) => '#' + c);
    const svg = s('svg', { viewBox: `0 0 ${w} ${ht}`, width: w, height: ht, 'font-family': 'system-ui, sans-serif', 'font-size': 11, fill: '#333' });
    svg.append(s('rect', { width: w, height: ht, fill: '#fff' }));
    if (o.title) svg.append(s('text', { x: w / 2, y: 18, 'text-anchor': 'middle', 'font-size': 14, 'font-weight': 600 }, o.title));
    const round = o.type === 'pie' || o.type === 'doughnut';
    const legend = round ? data.cats : o.series.length > 1 ? data.names : [];
    const top = o.title ? 32 : 10, bottom = legend.length ? 20 : 4;
    legend.slice(0, 8).forEach((label, i) => {
      const step = w / Math.min(legend.length, 8), x = i * step + 8;
      svg.append(s('rect', { x, y: ht - 14, width: 9, height: 9, fill: colors[i % 8] }), s('text', { x: x + 13, y: ht - 6 }, String(label).slice(0, Math.max(3, (step - 20) / 6))));
    });
    if (round) {
      const vals = (data.series[0] || []).map((v) => Math.max(0, +v || 0));
      const total = vals.reduce((a, b) => a + b, 0) || 1;
      const cx = w / 2, cy = (top + ht - bottom) / 2, rad = Math.max(10, Math.min(w, ht - top - bottom) / 2 - 8);
      let angle = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a2 = angle + (v / total) * Math.PI * 2 * 0.99999;
        const p = (a, r) => `${cx + r * Math.cos(a)} ${cy + r * Math.sin(a)}`;
        const path = s('path', { d: `M${cx} ${cy}L${p(angle, rad)}A${rad} ${rad} 0 ${a2 - angle > Math.PI ? 1 : 0} 1 ${p(a2, rad)}Z`, fill: colors[i % 8], stroke: '#fff' });
        path.append(s('title', {}, `${data.cats[i]} : ${FX.general(v)} (${Math.round((v / total) * 100)} %)`));
        svg.append(path);
        angle = a2;
      });
      if (o.type === 'doughnut') svg.append(s('circle', { cx, cy, r: rad * 0.55, fill: '#fff' }));
      return svg;
    }
    const horizontal = o.type === 'bar';
    const count = Math.max(1, ...data.series.map((x) => x.length));
    const numbers = data.series.map((x) => x.map((v) => (typeof v === 'number' ? v : 0)));
    const stackedSums = o.stacked ? Array.from({ length: count }, (_, i) => [numbers.reduce((a, x) => a + Math.max(0, x[i] || 0), 0), numbers.reduce((a, x) => a + Math.min(0, x[i] || 0), 0)]).flat() : numbers.flat();
    let min = Math.min(0, ...stackedSums), max = Math.max(0, ...stackedSums);
    if (min === max) max = min + 1;
    const step = (() => { const raw = (max - min) / 5, p = 10 ** Math.floor(Math.log10(raw)); return [1, 2, 5, 10].map((m) => m * p).find((m) => m >= raw); })();
    min = Math.floor(min / step) * step; max = Math.ceil(max / step) * step;
    const L = horizontal ? 70 : 46, R = 10, B = ht - bottom - 18, pw = w - L - R, ph = B - top;
    const pos = (v) => (horizontal ? L + ((v - min) / (max - min)) * pw : B - ((v - min) / (max - min)) * ph);
    for (let v = min; v <= max + step / 2; v += step) {
      const p = pos(v);
      svg.append(s('line', horizontal ? { x1: p, x2: p, y1: top, y2: B, stroke: '#e3e5ea' } : { x1: L, x2: w - R, y1: p, y2: p, stroke: '#e3e5ea' }),
        s('text', horizontal ? { x: p, y: B + 12, 'text-anchor': 'middle' } : { x: L - 5, y: p + 4, 'text-anchor': 'end' }, FX.general(+v.toPrecision(10))));
    }
    const xs = o.type === 'scatter' ? data.cats.map((v, i) => (typeof v === 'number' ? v : i + 1)) : null;
    const xmin = xs ? Math.min(...xs) : 0, xmax = xs ? Math.max(...xs) : 0;
    const slot = (horizontal ? ph : pw) / count;
    const every = Math.ceil(count / Math.max(1, (horizontal ? ph / 14 : pw / 55)));
    if (!xs) for (let i = 0; i < count; i += every) {
      const label = String(data.cats[i] ?? i + 1).slice(0, 10);
      svg.append(s('text', horizontal ? { x: L - 5, y: top + slot * (i + 0.5) + 4, 'text-anchor': 'end' } : { x: L + slot * (i + 0.5), y: B + 13, 'text-anchor': 'middle' }, label));
    } else svg.append(s('text', { x: L, y: B + 13 }, FX.general(xmin)), s('text', { x: w - R, y: B + 13, 'text-anchor': 'end' }, FX.general(xmax)));
    const acc = Array.from({ length: count }, () => [0, 0]);
    numbers.forEach((serie, k) => {
      const color = colors[k % 8];
      const tip = (node, i, v) => { node.append(s('title', {}, `${data.names[k]}, ${data.cats[i] ?? i + 1} : ${FX.general(v)}`)); svg.append(node); };
      if (o.type === 'column' || horizontal) {
        const bw = (slot * 0.72) / (o.stacked ? 1 : numbers.length);
        serie.forEach((v, i) => {
          const side = v < 0 ? 1 : 0, base = o.stacked ? acc[i][side] : 0;
          if (o.stacked) acc[i][side] += v;
          const a = pos(base), b = pos(base + v), off = slot * i + slot * 0.14 + (o.stacked ? 0 : bw * k);
          tip(s('rect', horizontal ? { x: Math.min(a, b), y: top + off, width: Math.abs(b - a), height: bw, fill: color } : { x: L + off, y: Math.min(a, b), width: bw, height: Math.abs(b - a), fill: color }), i, v);
        });
      } else {
        const px = (i) => (xs ? L + ((xs[i] - xmin) / (xmax - xmin || 1)) * (pw - 10) + 5 : L + slot * (i + 0.5));
        const points = serie.map((v, i) => [px(i), pos(v)]);
        if (o.type === 'area' && points.length) svg.append(s('polygon', { points: `${points[0][0]},${pos(0)} ${points.join(' ')} ${points[points.length - 1][0]},${pos(0)}`, fill: color, opacity: 0.35 }));
        if (o.type !== 'scatter') svg.append(s('polyline', { points: points.join(' '), fill: 'none', stroke: color, 'stroke-width': 2 }));
        points.forEach(([x, y], i) => tip(s('circle', { cx: x, cy: y, r: 3, fill: color }), i, serie[i]));
      }
    });
    return svg;
  }

  // ============ Application ============
  function mount(container, api) {
    let book = { sheets: [XLSX.blankSheet('Feuil1')], names: {}, active: 0 };
    let sel = { r: 0, c: 0, r2: 0, c2: 0 };
    let editing = null; // { r, c, input, point }
    let zoom = 1, clipboard = null, undoStack = [], redoStack = [], selObject = null;
    let layout = null;
    const calc = createCalc(() => book);
    const sheet = () => book.sheets[book.active];
    const box = () => ({ r1: Math.min(sel.r, sel.r2), c1: Math.min(sel.c, sel.c2), r2: Math.max(sel.r, sel.r2), c2: Math.max(sel.c, sel.c2) });
    const cellAt = (r, c) => sheet().cells[key(r, c)];
    const mergeAt = (r, c) => sheet().merges.find((m) => inBox(m, r, c));

    // ---------- Historique ----------
    const snapshot = () => structuredClone(book);
    function edit(fn) {
      const before = snapshot();
      fn();
      if (breaksProtection(before, book)) {
        book = before;
        layout = null;
        refresh();
        toast('Feuille protégée : retire la protection (onglet Données) pour la modifier.');
        return false;
      }
      undoStack.push(before);
      if (undoStack.length > 60) undoStack.shift();
      redoStack = [];
      refresh();
      api.changed();
      return true;
    }
    function breaksProtection(before, after) {
      return before.sheets.some((old) => {
        if (!old.protected) return false;
        const now = after.sheets.find((x2) => x2.name === old.name);
        if (!now || !now.protected) return false;
        for (const k of new Set([...Object.keys(old.cells), ...Object.keys(now.cells)])) {
          const a = old.cells[k], z = now.cells[k];
          if (a?.s?.unlocked && z?.s?.unlocked) continue;
          if (JSON.stringify(a) !== JSON.stringify(z)) return true;
        }
        return ['merges', 'cols', 'rows', 'objects', 'cond', 'valid', 'comments'].some((p) => JSON.stringify(old[p]) !== JSON.stringify(now[p]));
      });
    }
    const locked = (r, c) => !!sheet().protected && !cellAt(r, c)?.s?.unlocked;
    function history(from, to) {
      if (!from.length) return;
      to.push(snapshot());
      book = from.pop();
      selObject = null;
      refresh();
      api.changed();
    }
    const undo = () => history(undoStack, redoStack);
    const redo = () => history(redoStack, undoStack);

    // ---------- Saisie d'une cellule ----------
    function setInput(r, c, text, si = book.active) {
      const sh = book.sheets[si];
      const k = key(r, c);
      const old = sh.cells[k];
      const style = old?.s;
      const cell = style ? { s: style } : {};
      const asText = style?.fmt === '@';
      if (text.startsWith('=') && text.length > 1 && !asText) cell.f = FX.fromLocal(text.slice(1));
      else if (text.startsWith("'")) cell.v = text.slice(1);
      else if (text !== '') {
        const x = asText ? null : FX.parseNumber(text);
        if (x !== null) {
          cell.v = x;
          const t = text.trim();
          let fmt = null;
          if (/%$/.test(t)) fmt = /[.,]/.test(t) ? '0.00%' : '0%';
          else if (/€$/.test(t)) fmt = '#,##0.00 €';
          else if (/^\d{1,2}\/\d{1,2}\/\d{2,4}$|^\d{4}-\d\d-\d\d$/.test(t)) fmt = 'dd/mm/yyyy';
          else if (/^\d{1,2}:\d\d(:\d\d)?$/.test(t)) fmt = 'hh:mm';
          if (fmt && !style?.fmt) cell.s = { ...style, fmt };
        } else if (/^(vrai|faux|true|false)$/i.test(text)) cell.v = /^(vrai|true)$/i.test(text);
        else cell.v = text;
      }
      if (Object.keys(cell).length) sh.cells[k] = cell; else delete sh.cells[k];
    }
    function inputText(r, c) {
      const cell = cellAt(r, c);
      if (!cell) return '';
      if (cell.f !== undefined) return '=' + FX.toLocal(cell.f);
      const v = cell.v;
      if (v === undefined) return '';
      if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
      if (typeof v === 'number') {
        const fmt = cell.s?.fmt;
        if (fmt && FX.isDateFormat(fmt)) return FX.format(v, v < 1 ? 'hh:mm:ss' : 'dd/mm/yyyy').text;
        if (fmt && fmt.includes('%')) return String(+(v * 100).toPrecision(15)).replace('.', ',') + '%';
        return String(v).replace('.', ',');
      }
      return /^[=']/.test(v) || (FX.parseNumber(v) !== null && cell.s?.fmt !== '@') ? "'" + v : v;
    }
    function display(r, c) {
      const v = calc.value(book.active, r, c);
      const out = FX.format(v, cellAt(r, c)?.s?.fmt);
      return { ...out, v };
    }

    // ---------- Géométrie ----------
    function buildLayout() {
      const sh = sheet(), max = calc.size(book.active);
      const rows = Math.max(layout?.si === book.active ? layout.rows : 0, 100, max.r + 40, sel.r2 + 20, ...sh.objects.map((o) => o.r + Math.ceil(o.h / DEF_H) + 5));
      const cols = Math.max(layout?.si === book.active ? layout.cols : 0, 26, max.c + 8, sel.c2 + 5, ...sh.objects.map((o) => o.c + Math.ceil(o.w / DEF_W) + 3));
      const x = [0], y = [0];
      for (let c = 0; c < cols; c++) x.push(x[c] + (sh.hiddenCols[c] ? 0 : sh.cols[c] || DEF_W));
      for (let r = 0; r < rows; r++) y.push(y[r] + (sh.hiddenRows[r] ? 0 : sh.rows[r] || DEF_H));
      layout = { si: book.active, rows, cols, x, y };
    }
    const find = (arr, v) => { let a = 0, b = arr.length - 2; while (a < b) { const m = (a + b + 1) >> 1; if (arr[m] <= v) a = m; else b = m - 1; } return a; };

    // ---------- Interface ----------
    const nameBox = h('input.namebox', { 'aria-label': 'Cellule active' });
    const formulaInput = h('input.formula', { 'aria-label': 'Barre de formule', spellcheck: false });
    const canvas = h('div.grid-canvas');
    const scroller = h('div.grid', { tabIndex: 0, 'aria-label': 'Feuille de calcul' }, canvas);
    const sheetTabs = h('div.sheet-tabs');
    const summary = h('span.summary');
    let frame = 0;
    const schedule = () => { if (!frame) frame = requestAnimationFrame(() => { frame = 0; draw(); }); };

    function conditional(r, c, v) {
      let look = null;
      for (const rule of sheet().cond) {
        const b = FX.parseRange(rule.range);
        if (!b || !inBox(b, r, c)) continue;
        if (rule.type === 'scale') {
          const list = calc.range(rule.range, book.active).filter((x) => typeof x === 'number');
          if (typeof v !== 'number' || !list.length) continue;
          const lo = Math.min(...list), t = (v - lo) / (Math.max(...list) - lo || 1);
          const mix = (i) => Math.round(parseInt(rule.c1.substr(i, 2), 16) * (1 - t) + parseInt(rule.c2.substr(i, 2), 16) * t).toString(16).padStart(2, '0');
          look = { ...look, fill: mix(0) + mix(2) + mix(4) };
          continue;
        }
        if (v === null || v instanceof FX.Err) continue;
        const target = (x) => FX.parseNumber(x) ?? x;
        let ok;
        if (rule.type === 'contains') ok = String(v).toLowerCase().includes(String(rule.a).toLowerCase());
        else if (rule.type === 'between') ok = FX.compare(v, target(rule.a)) >= 0 && FX.compare(v, target(rule.b)) <= 0;
        else { const d = FX.compare(v, target(rule.a)); ok = rule.type === 'gt' ? d > 0 : rule.type === 'lt' ? d < 0 : d === 0; }
        if (ok) look = { ...look, fill: rule.fill, color: rule.color };
      }
      return look;
    }

    function draw() {
      if (!layout || layout.si !== book.active) buildLayout();
      const { x, y, rows, cols } = layout, sh = sheet();
      const sl = scroller.scrollLeft / zoom, st = scroller.scrollTop / zoom;
      const vw = scroller.clientWidth / zoom, vh = scroller.clientHeight / zoom;
      canvas.style.width = HEAD_W + x[cols] + 'px';
      canvas.style.height = HEAD_H + y[rows] + 'px';
      canvas.style.zoom = zoom;
      const fr = Math.min(sh.freeze.r, rows - 1), fc = Math.min(sh.freeze.c, cols - 1);
      const visible = (frozen, arr, scroll, size, total) => {
        const out = [];
        for (let i = 0; i < frozen; i++) out.push(i);
        for (let i = Math.max(frozen, find(arr, scroll + arr[frozen])); i < total && arr[i] <= scroll + size; i++) out.push(i);
        return out.filter((i) => arr[i + 1] > arr[i]);
      };
      const vr = visible(fr, y, st, vh, rows), vc = visible(fc, x, sl, vw, cols);
      const left = (c) => HEAD_W + x[c] + (c < fc ? sl : 0);
      const topOf = (r) => HEAD_H + y[r] + (r < fr ? st : 0);
      const zOf = (r, c) => 1 + (r < fr ? 2 : 0) + (c < fc ? 2 : 0);
      const nodes = [];
      const b = box();
      const done = new Set();
      const spill = calc.spilled(book.active).map;
      const filled = (r, c) => !!cellAt(r, c) || spill.has(key(r, c));
      const cellNode = (r, c) => {
        const m = mergeAt(r, c);
        if (m) { const id = m.r1 + ':' + m.c1; if (done.has(id)) return; done.add(id); r = m.r1; c = m.c1; }
        const cell = cellAt(r, c);
        const width = m ? x[Math.min(m.c2 + 1, cols)] - x[c] : x[c + 1] - x[c];
        const height = m ? y[Math.min(m.r2 + 1, rows)] - y[r] : y[r + 1] - y[r];
        let css = `left:${left(c)}px;top:${topOf(r)}px;width:${width}px;height:${height}px;z-index:${zOf(r, c)};`;
        const out = cell || spill.has(key(r, c)) ? display(r, c) : { text: '', v: null };
        const sty = cell?.s || {};
        const look = sh.cond.length ? conditional(r, c, out.v) : null;
        const fill = look?.fill || sty.fill;
        if (fill) css += `background:#${fill};`;
        const col = look?.color ? '#' + look.color : out.color || (sty.color ? '#' + sty.color : '');
        if (col) css += `color:${col};`;
        if (sty.b) css += 'font-weight:700;';
        if (sty.i) css += 'font-style:italic;';
        if (sty.u || sty.st) css += `text-decoration:${sty.u ? 'underline' : ''} ${sty.st ? 'line-through' : ''};`;
        if (sty.font) css += `font-family:'${sty.font.replace(/['";]/g, '')}';`;
        if (sty.size) css += `font-size:${sty.size}pt;`;
        for (const [k2, side] of [['bt', 'top'], ['br', 'right'], ['bb', 'bottom'], ['bl', 'left']]) if (sty[k2]) css += `border-${side}:1px solid #${sty[k2]};`;
        const align = sty.h || (typeof out.v === 'number' ? 'right' : typeof out.v === 'boolean' || out.v instanceof FX.Err ? 'center' : 'left');
        css += `justify-content:${{ left: 'flex-start', center: 'center', right: 'flex-end' }[align]};align-items:${{ top: 'flex-start', center: 'center' }[sty.v] || 'flex-end'};`;
        let text = out.text;
        // Un nombre trop large ne doit pas être tronqué en silence
        if (typeof out.v === 'number' && text.length * 6.4 > width) text = !sty.fmt ? (String(+out.v.toPrecision(Math.max(1, Math.floor(width / 8) - 1))).replace('.', ',')) : '#'.repeat(Math.max(1, Math.floor(width / 9)));
        if (typeof out.v === 'string' && !sty.wrap && !m && align === 'left' && text.length * 6.4 > width) {
          let extra = 0;
          for (let k2 = c + 1; k2 < cols && !filled(r, k2) && extra + width < text.length * 7; k2++) extra += x[k2 + 1] - x[k2];
          if (extra) css += `width:${width + extra}px;border-right-color:transparent;z-index:${zOf(r, c) + 0.5 | 0};background:${fill ? '#' + fill : '#fff'};`;
        }
        const note = sh.comments?.[key(r, c)];
        const node = h('div.cell' + (sty.wrap ? '.wrap' : '') + (note ? '.noted' : ''), { style: css, title: note || null }, h('span', {}, text));
        node.dataset.r = r; node.dataset.c = c;
        if (out.v instanceof FX.Err) node.title = out.v.code === FX.E.cycle ? 'Référence circulaire' : out.v.code === FX.E.spill ? 'Le résultat a besoin de cellules voisines vides' : 'Erreur de formule';
        nodes.push(node);
      };
      for (const r of vr) for (const c of vc) cellNode(r, c);

      // Sélection : un cadre par zone figée ou défilante
      const rect = (area, cls) => {
        const r2 = Math.min(area.r2, rows - 1), c2 = Math.min(area.c2, cols - 1);
        const x1 = left(area.c1), y1 = topOf(area.r1), x2 = left(c2) + x[c2 + 1] - x[c2], y2 = topOf(r2) + y[r2 + 1] - y[r2];
        nodes.push(h('div.' + cls, { style: `left:${x1}px;top:${y1}px;width:${Math.max(0, x2 - x1)}px;height:${Math.max(0, y2 - y1)}px;z-index:${zOf(area.r1, area.c1) + 1}` }, cls === 'selection' ? h('div.fill-handle') : null));
      };
      const origin = spill.get(key(sel.r, sel.c))?.anchor || key(sel.r, sel.c);
      const area = calc.spilled(book.active).areas.get(origin);
      if (area) { const [ar, ac] = unkey(origin); rect({ r1: ar, c1: ac, r2: ar + area.h - 1, c2: ac + area.w - 1 }, 'spill-area'); }
      rect(b, 'selection');
      rect(mergeAt(sel.r, sel.c) || { r1: sel.r, c1: sel.c, r2: sel.r, c2: sel.c }, 'active-cell');
      if (clipboard && clipboard.si === book.active) rect(clipboard.box, 'copied');

      // Objets flottants
      sh.objects.forEach((o, i) => {
        const node = h('div.float' + (selObject === o ? '.on' : ''), { style: `left:${HEAD_W + (x[o.c] ?? o.c * DEF_W)}px;top:${HEAD_H + (y[o.r] ?? o.r * DEF_H)}px;width:${o.w}px;height:${o.h}px` });
        if (o.kind === 'image') node.append(h('img', { src: o.src, alt: '', draggable: false }));
        else node.append(drawChart(o, {
          cats: o.cats ? calc.range(o.cats, book.active) : calc.range(o.series[0].ref, book.active).map((_, k) => k + 1),
          series: o.series.map((se) => calc.range(se.ref, book.active)),
          names: o.series.map((se, k) => (se.nameRef ? calc.range(se.nameRef, book.active)[0] : se.name) || `Série ${k + 1}`),
        }, o.w, o.h));
        node.append(h('div.resize'));
        node.dataset.obj = i;
        nodes.push(node);
      });

      // Boutons de filtre
      const filterBox = sh.filter && FX.parseRange(sh.filter.range);
      if (filterBox) for (let c = filterBox.c1; c <= filterBox.c2; c++) {
        if (!vc.includes(c) || !vr.includes(filterBox.r1)) continue;
        nodes.push(h('button.filter-btn', { type: 'button', style: `left:${left(c) + x[c + 1] - x[c] - 17}px;top:${topOf(filterBox.r1) + 3}px;z-index:${zOf(filterBox.r1, c) + 2}`, onpointerdown: (e) => e.stopPropagation(), onclick: () => filterColumn(c) }, sh.filter.cols?.[c] ? '▼' : '▾'));
      }

      // En-têtes
      for (const c of vc) nodes.push(h('div.colhead' + (c >= b.c1 && c <= b.c2 ? '.on' : ''), { style: `left:${left(c)}px;top:${st}px;width:${x[c + 1] - x[c]}px;height:${HEAD_H}px;z-index:${c < fc ? 12 : 10}`, 'data-col': c }, FX.colName(c), h('i', { 'data-colsize': c })));
      for (const r of vr) nodes.push(h('div.rowhead' + (r >= b.r1 && r <= b.r2 ? '.on' : ''), { style: `top:${topOf(r)}px;left:${sl}px;width:${HEAD_W}px;height:${y[r + 1] - y[r]}px;z-index:${r < fr ? 12 : 10}`, 'data-row': r }, r + 1, h('i', { 'data-rowsize': r })));
      nodes.push(h('div.corner', { style: `left:${sl}px;top:${st}px;width:${HEAD_W}px;height:${HEAD_H}px`, title: 'Tout sélectionner' }));
      if (editing) {
        const m = mergeAt(editing.r, editing.c);
        const w = x[(m ? m.c2 : editing.c) + 1] - x[editing.c], ht = y[(m ? m.r2 : editing.r) + 1] - y[editing.r];
        Object.assign(editing.input.style, { left: left(editing.c) + 'px', top: topOf(editing.r) + 'px', minWidth: w + 'px', height: ht + 'px' });
      }
      // L'éditeur reste en place pour ne pas perdre la saisie en cours
      for (const child of Array.from(canvas.children)) if (!editing || child !== editing.input) child.remove();
      canvas.append(...nodes);
    }

    function updateBars() {
      nameBox.value = FX.addr(sel.r, sel.c);
      const from = calc.spilled(book.active).map.get(key(sel.r, sel.c));
      formulaInput.classList.toggle('ghost', !!from && !editing);
      if (!editing) formulaInput.value = from && !cellAt(sel.r, sel.c)?.f ? inputText(...unkey(from.anchor)) : inputText(sel.r, sel.c);
      const b = box(), list = [];
      let filled = 0;
      for (const k of new Set([...Object.keys(sheet().cells), ...calc.spilled(book.active).map.keys()])) {
        const [r, c] = unkey(k);
        if (!inBox(b, r, c)) continue;
        const v = calc.value(book.active, r, c);
        if (v !== null && v !== '') filled++;
        if (typeof v === 'number') list.push(v);
      }
      const total = list.reduce((a, v) => a + v, 0);
      summary.textContent = filled > 1 ? [list.length ? `Moyenne : ${FX.general(total / list.length)}` : '', `Nb : ${filled}`, list.length ? `Somme : ${FX.general(total)}` : ''].filter(Boolean).join('     ') : '';
    }
    function drawTabs() {
      sheetTabs.replaceChildren(...book.sheets.map((sh, i) => h('button' + (i === book.active ? '.on' : ''), { type: 'button',
        onclick: () => switchSheet(i), ondblclick: () => renameSheet(i),
        oncontextmenu: (e) => { e.preventDefault(); switchSheet(i); menu(e.clientX, e.clientY - 150, [
          { label: 'Renommer', action: () => renameSheet(i) }, { label: 'Dupliquer', action: () => duplicateSheet(i) },
          { label: 'Déplacer à gauche', disabled: i === 0, action: () => moveSheet(i, -1) }, { label: 'Déplacer à droite', disabled: i === book.sheets.length - 1, action: () => moveSheet(i, 1) },
          { label: 'Supprimer', disabled: book.sheets.length === 1, action: () => deleteSheet(i) }]); } }, sh.name)),
      h('button.add', { type: 'button', title: 'Nouvelle feuille', onclick: addSheet }, '+'));
    }
    function refresh() {
      calc.reset();
      if (book.active >= book.sheets.length) book.active = 0;
      layout = layout && layout.si === book.active ? layout : null;
      buildLayout();
      draw(); updateBars(); drawTabs();
    }

    // ---------- Sélection ----------
    function select(r, c, extend = false) {
      r = Math.max(0, r); c = Math.max(0, c);
      if (extend) { sel.r2 = r; sel.c2 = c; } else sel = { r, c, r2: r, c2: c };
      selObject = null;
      if (r >= layout.rows - 2 || c >= layout.cols - 2) { layout.rows = Math.max(layout.rows, r + 30); layout.cols = Math.max(layout.cols, c + 6); buildLayout(); }
      reveal(r, c);
      draw(); updateBars();
    }
    function reveal(r, c) {
      const { x, y } = layout, fr = sheet().freeze.r, fc = sheet().freeze.c;
      if (c >= fc) {
        const l = (x[c] - x[fc]) * zoom, rt = (HEAD_W + x[c + 1]) * zoom;
        if (scroller.scrollLeft > l) scroller.scrollLeft = l;
        else if (rt > scroller.scrollLeft + scroller.clientWidth) scroller.scrollLeft = rt - scroller.clientWidth;
      }
      if (r >= fr) {
        const t = (y[r] - y[fr]) * zoom, bt = (HEAD_H + y[r + 1]) * zoom;
        if (scroller.scrollTop > t) scroller.scrollTop = t;
        else if (bt > scroller.scrollTop + scroller.clientHeight) scroller.scrollTop = bt - scroller.clientHeight;
      }
    }
    function move(dr, dc, extend, jump) {
      let r = extend ? sel.r2 : sel.r, c = extend ? sel.c2 : sel.c;
      const sh = sheet();
      if (jump) {
        const has = (a, b) => !!sh.cells[key(a, b)] && inputText(a, b) !== '';
        const max = calc.size(book.active);
        const end = (a, b) => a < 0 || b < 0 || a > Math.max(max.r, r) || b > Math.max(max.c, c);
        let a = r + dr, b = c + dc;
        if (!end(a, b)) {
          if (has(r, c) && has(a, b)) while (!end(a + dr, b + dc) && has(a + dr, b + dc)) { a += dr; b += dc; }
          else while (!has(a, b) && !end(a + dr, b + dc)) { a += dr; b += dc; }
          r = a; c = b;
        }
      } else {
        const m = !extend && mergeAt(r, c);
        if (m) { if (dr > 0) r = m.r2; if (dr < 0) r = m.r1; if (dc > 0) c = m.c2; if (dc < 0) c = m.c1; }
        do { r += dr; c += dc; } while (r >= 0 && c >= 0 && ((dr && sh.hiddenRows[r]) || (dc && sh.hiddenCols[c])));
      }
      select(r, c, extend);
    }

    // ---------- Édition ----------
    function startEdit(initial, fromBar) {
      if (editing) return;
      const m = mergeAt(sel.r, sel.c);
      const r = m ? m.r1 : sel.r, c = m ? m.c1 : sel.c;
      if (locked(r, c)) { toast('Cette cellule est protégée.'); return; }
      const input = h('input.cell-editor', { spellcheck: false, 'aria-label': 'Saisie' });
      editing = { r, c, input, si: book.active, point: null, quick: initial !== undefined };
      input.value = initial ?? inputText(r, c);
      const list = sheet().valid.find((v) => { const b = FX.parseRange(v.range); return b && inBox(b, r, c); });
      if (list) {
        const items = /^".*"$/.test(list.source) ? list.source.slice(1, -1).split(',') : calc.range(list.source, book.active).filter((v) => v !== null);
        document.getElementById('valid-list')?.remove();
        document.body.append(h('datalist', { id: 'valid-list' }, items.map((v) => h('option', { value: String(v) }))));
        input.setAttribute('list', 'valid-list');
        editing.allowed = items.map((v) => String(v).toLowerCase());
      }
      input.addEventListener('input', () => { formulaInput.value = input.value; editing.point = null; api.changed(); });
      input.addEventListener('keydown', editorKeys);
      canvas.append(input);
      draw();
      if (!fromBar) input.focus();
      formulaInput.value = input.value;
    }
    function commit() {
      if (!editing) return true;
      const { r, c, input, si, allowed } = editing;
      let value = input.value;
      editing = null;
      input.remove();
      book.active = si;
      if (value !== inputText(r, c)) {
        if (allowed && value && !allowed.includes(value.toLowerCase())) toast('Valeur refusée : choisis un élément de la liste.');
        else {
          // Parenthèses oubliées à la fin d'une formule
          if (value.startsWith('=')) { const bare = value.replace(/"[^"]*"/g, ''); const miss = bare.split('(').length - bare.split(')').length; if (miss > 0) value += ')'.repeat(miss); }
          edit(() => setInput(r, c, value));
        }
      }
      refresh();
      return true;
    }
    function cancelEdit() { if (!editing) return; const { input, si } = editing; editing = null; input.remove(); book.active = si; refresh(); scroller.focus(); }
    function editorKeys(e) {
      e.stopPropagation();
      if (e.key === 'Enter') { e.preventDefault(); commit(); scroller.focus(); move(e.shiftKey ? -1 : 1, 0); }
      else if (e.key === 'Tab') { e.preventDefault(); commit(); scroller.focus(); move(0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Escape') cancelEdit();
      else if (editing.quick && !editing.input.value.startsWith('=') && e.key.startsWith('Arrow')) {
        e.preventDefault(); commit(); scroller.focus();
        move(e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0, e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0);
      }
    }
    // Pendant la saisie d'une formule, cliquer une cellule insère sa référence
    function pointing() {
      if (!editing) return false;
      const i = editing.input, v = i.value;
      return v.startsWith('=') && (editing.point !== null || /[=(;,+\-*/^&<>:]\s*$/.test(v.slice(0, i.selectionStart)));
    }
    function insertPoint(a, b) {
      const input = editing.input;
      const start = editing.point ? editing.point.start : input.selectionStart;
      const end = editing.point ? editing.point.end : input.selectionEnd;
      const prefix = book.active !== editing.si ? FX.quoteSheet(sheet().name) + '!' : '';
      const ref = prefix + XLSX.rangeText({ r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) });
      input.value = input.value.slice(0, start) + ref + input.value.slice(end);
      editing.point = { start, end: start + ref.length };
      input.setSelectionRange(editing.point.end, editing.point.end);
      formulaInput.value = input.value;
      input.focus();
    }

    // ---------- Souris ----------
    function hit(e) {
      const rect = scroller.getBoundingClientRect(), { x, y } = layout, { freeze } = sheet();
      const px = (e.clientX - rect.left) / zoom, py = (e.clientY - rect.top) / zoom;
      const gx = px - HEAD_W < x[freeze.c] ? px - HEAD_W : px - HEAD_W + scroller.scrollLeft / zoom;
      const gy = py - HEAD_H < y[freeze.r] ? py - HEAD_H : py - HEAD_H + scroller.scrollTop / zoom;
      return { r: find(y, Math.max(0, gy)), c: find(x, Math.max(0, gx)) };
    }
    function drag(onMove, onUp) {
      const move2 = (e) => onMove(e);
      const up = (e) => { removeEventListener('pointermove', move2); removeEventListener('pointerup', up); if (onUp) onUp(e); };
      addEventListener('pointermove', move2);
      addEventListener('pointerup', up);
    }
    scroller.addEventListener('pointerdown', (e) => {
      if (e.target === editing?.input) return;
      const t = e.target;
      const rect = scroller.getBoundingClientRect();
      if (e.clientX > rect.left + scroller.clientWidth || e.clientY > rect.top + scroller.clientHeight) return;
      const float = t.closest('.float');
      if (float) {
        e.preventDefault(); commit(); scroller.focus();
        const o = sheet().objects[+float.dataset.obj];
        selObject = o;
        const resizing = t.classList.contains('resize');
        const start = { x: e.clientX, y: e.clientY, w: o.w, h: o.h, left: layout.x[o.c], top: layout.y[o.r] };
        const before = snapshot();
        let moved = false;
        draw();
        if (e.button !== 0) return;
        drag((m) => {
          moved = true;
          const dx = (m.clientX - start.x) / zoom, dy = (m.clientY - start.y) / zoom;
          if (resizing) { o.w = Math.max(80, start.w + dx); o.h = Math.max(60, start.h + dy); }
          else { o.c = find(layout.x, Math.max(0, start.left + dx + 20)); o.r = find(layout.y, Math.max(0, start.top + dy + 8)); }
          draw();
        }, () => { if (moved) { undoStack.push(before); redoStack = []; api.changed(); } });
        return;
      }
      if (t.dataset.colsize !== undefined || t.dataset.rowsize !== undefined) {
        e.preventDefault(); commit();
        const isCol = t.dataset.colsize !== undefined, i = +(isCol ? t.dataset.colsize : t.dataset.rowsize);
        const arr = isCol ? layout.x : layout.y, start = isCol ? e.clientX : e.clientY, size = arr[i + 1] - arr[i];
        const before = snapshot();
        drag((m) => { sheet()[isCol ? 'cols' : 'rows'][i] = Math.round(Math.max(isCol ? 20 : 14, size + ((isCol ? m.clientX : m.clientY) - start) / zoom)); buildLayout(); draw(); }, () => { undoStack.push(before); redoStack = []; api.changed(); });
        return;
      }
      if (e.target.classList.contains('fill-handle')) {
        e.preventDefault(); commit();
        const src = box();
        let target = { ...src };
        drag((m) => {
          const p = hit(m);
          const down = p.r - src.r2, right = p.c - src.c2;
          target = down >= right && down > 0 ? { ...src, r2: p.r } : right > 0 ? { ...src, c2: p.c } : { ...src };
          sel = { r: target.r1, c: target.c1, r2: target.r2, c2: target.c2 }; draw();
        }, () => { if (target.r2 > src.r2 || target.c2 > src.c2) edit(() => fill(src, target)); });
        return;
      }
      if (t.closest('.corner')) { e.preventDefault(); commit(); selectAll(); return; }
      const colHead = t.closest('.colhead'), rowHead = t.closest('.rowhead');
      if (colHead || rowHead) {
        e.preventDefault(); commit(); scroller.focus();
        const isCol = !!colHead, i = +(isCol ? colHead.dataset.col : rowHead.dataset.row);
        const b = box();
        if (e.button === 2 && (isCol ? i >= b.c1 && i <= b.c2 : i >= b.r1 && i <= b.r2)) return;
        const max = calc.size(book.active);
        const last = isCol ? Math.max(max.r, 99) : Math.max(max.c, 25);
        const from = e.shiftKey ? (isCol ? sel.c : sel.r) : i;
        const apply = (j) => { sel = isCol ? { r: 0, c: from, r2: last, c2: j } : { r: from, c: 0, r2: j, c2: last }; draw(); updateBars(); };
        apply(i);
        if (e.button === 0) drag((m) => apply(isCol ? hit(m).c : hit(m).r));
        return;
      }
      e.preventDefault();
      const p = hit(e);
      if (pointing()) {
        insertPoint(p, p);
        drag((m) => insertPoint(p, hit(m)));
        return;
      }
      commit();
      scroller.focus();
      if (e.button === 2 && inBox(box(), p.r, p.c)) return;
      const m = mergeAt(p.r, p.c);
      select(m ? m.r1 : p.r, m ? m.c1 : p.c, e.shiftKey);
      if (e.button === 0) drag((ev) => { const q = hit(ev); if (q.r !== sel.r2 || q.c !== sel.c2) select(q.r, q.c, true); });
    });
    scroller.addEventListener('dblclick', (e) => {
      if (e.target.dataset.colsize !== undefined) { autoFit(+e.target.dataset.colsize); return; }
      const float = e.target.closest('.float');
      if (float) { const o = sheet().objects[+float.dataset.obj]; if (o.kind === 'chart') chartDialog(o); return; }
      if (!e.target.closest('.colhead,.rowhead,.corner') && e.target !== editing?.input) startEdit();
    });
    scroller.addEventListener('scroll', () => {
      const bottom = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 40;
      const right = scroller.scrollLeft + scroller.clientWidth >= scroller.scrollWidth - 40;
      if (bottom && layout.rows < 100000) layout.rows += 100;
      if (right && layout.cols < 700) layout.cols += 10;
      if (bottom || right) buildLayout();
      schedule();
    });
    scroller.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      if (e.target.closest('.float')) { menu(e.clientX, e.clientY, [
        { label: 'Modifier le graphique', disabled: selObject?.kind !== 'chart', action: () => chartDialog(selObject) },
        { label: 'Supprimer', action: deleteObject }]); return; }
      const b = box();
      const rowsN = b.r2 - b.r1 + 1, colsN = b.c2 - b.c1 + 1;
      menu(e.clientX, e.clientY, [
        { label: 'Couper', hint: 'Ctrl+X', action: () => document.execCommand('cut') },
        { label: 'Copier', hint: 'Ctrl+C', action: () => document.execCommand('copy') },
        { label: 'Coller', hint: 'Ctrl+V', disabled: !clipboard, action: () => paste(clipboard.text) },
        { label: 'Coller les valeurs seules', disabled: !clipboard, action: () => paste(clipboard.text, true) }, '-',
        { label: `Insérer ${rowsN} ligne(s) au-dessus`, action: () => structure('r', b.r1, rowsN) },
        { label: `Insérer ${colsN} colonne(s) à gauche`, action: () => structure('c', b.c1, colsN) },
        { label: 'Supprimer les lignes', action: () => structure('r', b.r1, -rowsN) },
        { label: 'Supprimer les colonnes', action: () => structure('c', b.c1, -colsN) }, '-',
        { label: 'Masquer les lignes', action: () => edit(() => { for (let r = b.r1; r <= b.r2; r++) sheet().hiddenRows[r] = 1; }) },
        { label: 'Masquer les colonnes', action: () => edit(() => { for (let c = b.c1; c <= b.c2; c++) sheet().hiddenCols[c] = 1; }) },
        { label: 'Tout réafficher', action: () => edit(() => { sheet().hiddenRows = {}; sheet().hiddenCols = {}; if (sheet().filter) delete sheet().filter.cols; }) },
        { label: 'Effacer le contenu', hint: 'Suppr', action: clearContent }]);
    });

    // ---------- Clavier et presse-papiers ----------
    function selectAll() { const m = calc.size(book.active); sel = { r: 0, c: 0, r2: Math.max(m.r, 99), c2: Math.max(m.c, 25) }; draw(); updateBars(); }
    function eachSelected(fn) { const b = box(); if ((b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1) > 200000) { toast('Sélection trop grande pour cette action.'); return false; } for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) if (!sheet().hiddenRows[r]) fn(r, c); return true; }
    function clearContent() { if (selObject) { deleteObject(); return; } edit(() => eachSelected((r, c) => { if (cellAt(r, c)) setInput(r, c, ''); })); }
    function deleteObject() { edit(() => { sheet().objects = sheet().objects.filter((o) => o !== selObject); selObject = null; }); }

    scroller.addEventListener('keydown', (e) => {
      if (editing) return;
      const ctrl = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
      const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
      if (arrows[e.key]) { e.preventDefault(); move(...arrows[e.key], e.shiftKey, ctrl); }
      else if (e.key === 'Tab') { e.preventDefault(); move(0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Enter') { e.preventDefault(); move(e.shiftKey ? -1 : 1, 0); }
      else if (e.key === 'PageDown' || e.key === 'PageUp') { e.preventDefault(); move((e.key === 'PageDown' ? 1 : -1) * Math.floor(scroller.clientHeight / DEF_H / zoom - 2), 0, e.shiftKey); }
      else if (e.key === 'Home') { e.preventDefault(); select(ctrl ? 0 : sel.r, 0, e.shiftKey); }
      else if (e.key === 'F2') { e.preventDefault(); startEdit(); }
      else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); clearContent(); }
      else if (e.key === 'Escape') { clipboard = null; draw(); }
      else if (ctrl && k === 'z') { e.preventDefault(); if (e.shiftKey) redo(); else undo(); }
      else if (ctrl && k === 'y') { e.preventDefault(); redo(); }
      else if (ctrl && k === 'a') { e.preventDefault(); selectAll(); }
      else if (ctrl && k === 'b') { e.preventDefault(); toggle('b'); }
      else if (ctrl && k === 'i') { e.preventDefault(); toggle('i'); }
      else if (ctrl && k === 'u') { e.preventDefault(); toggle('u'); }
      else if (ctrl && (k === 'd' || k === 'r')) { e.preventDefault(); fillInside(k === 'd'); }
      else if (!ctrl && e.key.length === 1) { e.preventDefault(); startEdit(e.key); }
    });

    function copy(e, cut) {
      if (editing || document.activeElement !== scroller) return;
      const b = box(), max = calc.size(book.active);
      b.r2 = Math.max(b.r1, Math.min(b.r2, max.r)); b.c2 = Math.max(b.c1, Math.min(b.c2, max.c));
      const lines = [], cells = [];
      for (let r = b.r1; r <= b.r2; r++) {
        const line = [], row = [];
        for (let c = b.c1; c <= b.c2; c++) {
          const cell = cellAt(r, c);
          const from = calc.spilled(book.active).map.get(key(r, c));
          line.push(cell || from ? display(r, c).text : '');
          const v = calc.value(book.active, r, c);
          const shown = v instanceof FX.Err ? v.code : v;
          // Une cellule propagée n'est copiée en valeur que si sa formule n'est pas copiée aussi
          if (from && !inBox(b, ...unkey(from.anchor))) row.push({ ...structuredClone(cell || {}), v: shown, shown });
          else row.push(cell ? { ...structuredClone(cell), shown } : null);
        }
        lines.push(line.join('\t'));
        cells.push(row);
      }
      const text = lines.join('\n');
      clipboard = { si: book.active, name: sheet().name, box: b, cells, text, cut };
      e.clipboardData.setData('text/plain', text);
      e.preventDefault();
      draw();
    }
    function paste(text, valuesOnly) {
      const internal = clipboard && clipboard.text === text.replace(/\r/g, '') ? clipboard : null;
      const data = internal ? internal.cells : text.replace(/\r/g, '').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
      if (data.length * data[0].length > 200000) { toast('Trop de données à coller d’un coup.'); return; }
      const b = box();
      edit(() => {
        const height = data.length, width = data[0].length;
        const rows = (b.r2 - b.r1 + 1) % height === 0 ? b.r2 - b.r1 + 1 : height;
        const cols = (b.c2 - b.c1 + 1) % width === 0 ? b.c2 - b.c1 + 1 : width;
        if (internal?.cut) {
          const origin = book.sheets.find((x2) => x2.name === internal.name);
          if (origin) for (let r = internal.box.r1; r <= internal.box.r2; r++) for (let c = internal.box.c1; c <= internal.box.c2; c++) delete origin.cells[key(r, c)];
        }
        for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) {
          const r = b.r1 + i, c = b.c1 + j;
          if (!internal) { setInput(r, c, data[i % height][j % width] ?? ''); continue; }
          const item = data[i % height][j % width];
          if (!item) { if (!valuesOnly) delete sheet().cells[key(r, c)]; continue; }
          const cell = structuredClone(item);
          delete cell.shown;
          if (valuesOnly) {
            delete cell.f; delete cell.cached;
            cell.v = item.shown ?? '';
            const keep = cellAt(r, c)?.s;
            if (keep) cell.s = keep; else delete cell.s;
          } else if (cell.f !== undefined && !internal.cut) { cell.f = FX.shift(cell.f, r - (internal.box.r1 + (i % height)), c - (internal.box.c1 + (j % width))); delete cell.cached; }
          sheet().cells[key(r, c)] = cell;
        }
        sel = { r: b.r1, c: b.c1, r2: b.r1 + rows - 1, c2: b.c1 + cols - 1 };
        if (internal?.cut) clipboard = null;
      });
    }
    document.addEventListener('copy', (e) => copy(e, false));
    document.addEventListener('cut', (e) => copy(e, true));
    document.addEventListener('paste', (e) => {
      if (editing || document.activeElement !== scroller) return;
      e.preventDefault();
      const text = e.clipboardData.getData('text/plain');
      if (text) paste(text);
    });

    // Recopie avec suites : 1,2,3… ; jours ; mois ; « Texte 1 »
    const LISTS = [['lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi', 'dimanche'], ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre']];
    function series(cells) {
      if (cells.some((c) => !c || c.f !== undefined)) return null;
      const v = cells.map((c) => c.v);
      if (v.every((x) => typeof x === 'number')) {
        const isDate = cells[0].s?.fmt && FX.isDateFormat(cells[0].s.fmt);
        if (v.length === 1) return isDate ? (k) => v[0] + k : null;
        const d = v[1] - v[0];
        return v.every((x, i) => !i || Math.abs(x - v[i - 1] - d) < 1e-9) ? (k) => +(v[0] + d * k).toPrecision(15) : null;
      }
      if (v.every((x) => typeof x === 'string')) {
        for (const list of LISTS) {
          const i = list.indexOf(v[0].toLowerCase());
          if (i >= 0) return (k) => { const word = list[(i + k) % list.length]; return v[0][0] === v[0][0].toUpperCase() ? word[0].toUpperCase() + word.slice(1) : word; };
        }
        const m = /^(.*?)(\d+)$/.exec(v[0]);
        if (m && v.length === 1) return (k) => m[1] + (+m[2] + k);
      }
      return null;
    }
    function fill(src, target) {
      const vertical = target.r2 > src.r2;
      const lines = vertical ? [src.c1, src.c2] : [src.r1, src.r2];
      for (let line = lines[0]; line <= lines[1]; line++) {
        const at = (i) => (vertical ? [src.r1 + i, line] : [line, src.c1 + i]);
        const len = vertical ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
        const total = vertical ? target.r2 - src.r1 + 1 : target.c2 - src.c1 + 1;
        const originals = Array.from({ length: len }, (_, i) => structuredClone(cellAt(...at(i))));
        const next = series(originals);
        for (let k = len; k < total; k++) {
          const [r, c] = at(k), model = originals[k % len];
          if (!model) { delete sheet().cells[key(r, c)]; continue; }
          const cell = structuredClone(model);
          delete cell.cached;
          if (next) cell.v = next(k);
          else if (cell.f !== undefined) { const [mr, mc] = at(k % len); cell.f = FX.shift(cell.f, r - mr, c - mc); }
          sheet().cells[key(r, c)] = cell;
        }
      }
    }
    function fillInside(down) {
      const b = box();
      if (down ? b.r2 > b.r1 : b.c2 > b.c1) edit(() => eachSelected((r, c) => {
        if (down ? r === b.r1 : c === b.c1) return;
        const model = cellAt(down ? b.r1 : r, down ? c : b.c1);
        if (!model) { delete sheet().cells[key(r, c)]; return; }
        const cell = structuredClone(model);
        delete cell.cached;
        if (cell.f !== undefined) cell.f = FX.shift(cell.f, down ? r - b.r1 : 0, down ? 0 : c - b.c1);
        sheet().cells[key(r, c)] = cell;
      }));
    }

    // ---------- Mise en forme ----------
    function setStyle(patch) {
      edit(() => eachSelected((r, c) => {
        const cell = cellAt(r, c) || {};
        const style = { ...cell.s, ...(typeof patch === 'function' ? patch(r, c, cell.s || {}) : patch) };
        for (const k of Object.keys(style)) if (style[k] === null || style[k] === false || style[k] === '') delete style[k];
        if (Object.keys(style).length) cell.s = style; else delete cell.s;
        if (Object.keys(cell).length) sheet().cells[key(r, c)] = cell; else delete sheet().cells[key(r, c)];
      }));
      scroller.focus();
    }
    const toggle = (prop) => { const on = !cellAt(sel.r, sel.c)?.s?.[prop]; setStyle({ [prop]: on }); };
    function decimals(delta) {
      const current = cellAt(sel.r, sel.c)?.s?.fmt || '0';
      const m = /\.(0+)/.exec(current);
      const count = Math.max(0, Math.min(10, (m ? m[1].length : cellAt(sel.r, sel.c)?.s?.fmt ? 0 : 1) + delta));
      const suffix = count ? '.' + '0'.repeat(count) : '';
      setStyle({ fmt: m ? current.replace(/\.0+/, suffix) : current.replace(/0(?!.*0)/, '0' + suffix) });
    }
    function borders(kind) {
      const b = box(), c0 = '000000';
      setStyle((r, c) => {
        if (kind === 'none') return { bt: null, br: null, bb: null, bl: null };
        if (kind === 'all') return { bt: c0, br: c0, bb: c0, bl: c0 };
        if (kind === 'bottom') return r === b.r2 ? { bb: c0 } : {};
        return { ...(r === b.r1 && { bt: c0 }), ...(r === b.r2 && { bb: c0 }), ...(c === b.c1 && { bl: c0 }), ...(c === b.c2 && { br: c0 }) };
      });
    }
    function toggleMerge() {
      const b = box();
      const existing = sheet().merges.filter((m) => overlap(m, b));
      if (existing.length) { edit(() => { sheet().merges = sheet().merges.filter((m) => !existing.includes(m)); }); return; }
      if (b.r1 === b.r2 && b.c1 === b.c2) { toast('Sélectionne au moins deux cellules.'); return; }
      edit(() => {
        eachSelected((r, c) => { const cell = cellAt(r, c); if ((r !== b.r1 || c !== b.c1) && cell) { delete cell.v; delete cell.f; } });
        sheet().merges.push(b);
        const first = cellAt(b.r1, b.c1) || {};
        first.s = { ...first.s, h: 'center', v: 'center' };
        sheet().cells[key(b.r1, b.c1)] = first;
      });
    }
    function autoFit(c) {
      edit(() => {
        let w = 40;
        for (const k of Object.keys(sheet().cells)) { const [r, cc] = unkey(k); if (cc === c && !mergeAt(r, cc)) w = Math.max(w, display(r, c).text.length * 7.2 + 12); }
        sheet().cols[c] = Math.round(Math.min(420, w));
        layout = null;
      });
    }

    // ---------- Lignes et colonnes ----------
    function structure(axis, at, count) {
      edit(() => {
        const sh = sheet(), target = sh.name;
        const idx = axis === 'r' ? 0 : 1;
        const moveIndex = (i) => { if (count > 0) return i >= at ? i + count : i; if (i >= at - count) return i + count; return i >= at ? null : i; };
        const cells = {};
        for (const [k, cell] of Object.entries(sh.cells)) {
          const p = unkey(k);
          p[idx] = moveIndex(p[idx]);
          if (p[idx] !== null) cells[key(...p)] = cell;
        }
        sh.cells = cells;
        const comments = {};
        for (const [k, note] of Object.entries(sh.comments || {})) {
          const p = unkey(k);
          p[idx] = moveIndex(p[idx]);
          if (p[idx] !== null) comments[key(...p)] = note;
        }
        sh.comments = comments;
        for (const prop of axis === 'r' ? ['rows', 'hiddenRows'] : ['cols', 'hiddenCols']) {
          const next = {};
          for (const [i, v] of Object.entries(sh[prop])) { const j = moveIndex(+i); if (j !== null) next[j] = v; }
          sh[prop] = next;
        }
        const fix = (f, own) => FX.adjust(f, own, target, axis, at, count);
        for (const other of book.sheets) {
          for (const cell of Object.values(other.cells)) if (cell.f !== undefined) { cell.f = fix(cell.f, other.name); delete cell.cached; }
          for (const o of other.objects.filter((x2) => x2.kind === 'chart')) {
            if (o.cats) o.cats = fix(o.cats, other.name);
            for (const se of o.series) { se.ref = fix(se.ref, other.name); if (se.nameRef) se.nameRef = fix(se.nameRef, other.name); }
          }
        }
        for (const n of Object.keys(book.names)) book.names[n] = fix(book.names[n], target);
        const fixRange = (ref) => { const out = fix(ref, target); return out.includes('#REF!') ? null : out; };
        const box1 = (m) => { const out = fixRange(XLSX.rangeText(m)); return out ? FX.parseRange(out) : null; };
        sh.merges = sh.merges.map(box1).filter((m) => m && (m.r2 > m.r1 || m.c2 > m.c1));
        for (const prop of ['cond', 'valid']) sh[prop] = sh[prop].map((x2) => ({ ...x2, range: fixRange(x2.range) })).filter((x2) => x2.range);
        if (sh.filter) { const out = fixRange(sh.filter.range); sh.filter = out ? { range: out } : null; sh.hiddenRows = out ? sh.hiddenRows : {}; }
        for (const o of sh.objects) { const j = moveIndex(o[axis]); o[axis] = j === null ? at : j; }
        layout = null;
      });
    }

    // ---------- Tri et filtre ----------
    function dataBlock() {
      let b = box();
      if (b.r1 !== b.r2 || b.c1 !== b.c2) { const m = calc.size(book.active); return { ...b, r2: Math.min(b.r2, m.r), c2: Math.min(b.c2, m.c) }; }
      // Bloc de données continu autour de la cellule active
      const has = (r, c) => { const cell = cellAt(r, c); return !!cell && (cell.v !== undefined || cell.f !== undefined); };
      const rowHas = (r, a, z) => { for (let c = Math.max(0, a - 1); c <= z + 1; c++) if (has(r, c)) return true; return false; };
      const colHas = (c, a, z) => { for (let r = Math.max(0, a - 1); r <= z + 1; r++) if (has(r, c)) return true; return false; };
      let grew = true;
      while (grew) {
        grew = false;
        if (b.r1 > 0 && rowHas(b.r1 - 1, b.c1, b.c2)) { b.r1--; grew = true; }
        if (rowHas(b.r2 + 1, b.c1, b.c2)) { b.r2++; grew = true; }
        if (b.c1 > 0 && colHas(b.c1 - 1, b.r1, b.r2)) { b.c1--; grew = true; }
        if (colHas(b.c2 + 1, b.r1, b.r2)) { b.c2++; grew = true; }
      }
      return b;
    }
    const looksLikeHeader = (b, column) => {
      if (b.r2 <= b.r1) return false;
      const at = (r, c) => calc.value(book.active, r, c);
      // Un titre au-dessus de nombres dans la colonne triée suffit
      if (column !== undefined && typeof at(b.r1, column) === 'string' && typeof at(b.r1 + 1, column) === 'number') return true;
      for (let c = b.c1; c <= b.c2; c++) if (typeof at(b.r1, c) !== 'string') return false;
      return true;
    };
    async function sort(descending) {
      const column = sel.c;
      const b = dataBlock();
      const v = await dialog('Trier', [{ name: 'header', label: 'La première ligne contient les titres', type: 'checkbox', value: looksLikeHeader(b, column) }], { message: `Plage ${XLSX.rangeText(b)}, selon la colonne ${FX.colName(column)}.` });
      if (!v) return;
      if (sheet().merges.some((m) => overlap(m, b))) { toast('Annule d’abord les cellules fusionnées de la plage.'); return; }
      const start = b.r1 + (v.header ? 1 : 0);
      const rows = [];
      for (let r = start; r <= b.r2; r++) {
        const cells = [];
        for (let c = b.c1; c <= b.c2; c++) cells.push(cellAt(r, c));
        rows.push({ r, cells, value: calc.value(book.active, r, column) });
      }
      const empty = (x2) => x2 === null || x2 === '';
      rows.sort((p, q) => (empty(p.value) || empty(q.value) ? empty(p.value) - empty(q.value) : FX.compare(p.value, q.value) * (descending ? -1 : 1)));
      edit(() => rows.forEach((row, i) => {
        const r = start + i;
        row.cells.forEach((cell, j) => {
          const k = key(r, b.c1 + j);
          if (!cell) { delete sheet().cells[k]; return; }
          const copy2 = structuredClone(cell);
          if (copy2.f !== undefined) { copy2.f = FX.shift(copy2.f, r - row.r, 0); delete copy2.cached; }
          sheet().cells[k] = copy2;
        });
      }));
    }
    function toggleFilter() {
      if (sheet().filter) { edit(() => { sheet().filter = null; sheet().hiddenRows = {}; }); return; }
      const b = dataBlock();
      if (b.r2 <= b.r1) { toast('Place le curseur dans un tableau avec une ligne de titres.'); return; }
      edit(() => { sheet().filter = { range: XLSX.rangeText(b) }; });
    }
    async function filterColumn(c) {
      const b = FX.parseRange(sheet().filter.range);
      const texts = [];
      for (let r = b.r1 + 1; r <= b.r2; r++) texts.push(display(r, c).text);
      const unique = [...new Set(texts)].sort((a, z) => a.localeCompare(z, 'fr', { numeric: true }));
      if (unique.length > 500) { toast('Trop de valeurs différentes pour ce filtre.'); return; }
      const current = sheet().filter.cols?.[c];
      const checks = unique.map((t) => h('input', { type: 'checkbox', checked: !current || current.includes(t), value: t }));
      const list = h('div.checklist', {}, h('button.btn', { type: 'button', onclick: () => { const all2 = checks.every((x2) => x2.checked); checks.forEach((x2) => { x2.checked = !all2; }); } }, 'Tout cocher ou décocher'), unique.map((t, i) => h('label', {}, checks[i], t || '(vides)')));
      if (!(await dialog(`Filtrer la colonne ${FX.colName(c)}`, [], { extra: list }))) return;
      const chosen = checks.filter((x2) => x2.checked).map((x2) => x2.value);
      edit(() => {
        const f = sheet().filter;
        f.cols = { ...f.cols };
        if (chosen.length === unique.length) delete f.cols[c]; else f.cols[c] = chosen;
        for (let r = b.r1 + 1; r <= b.r2; r++) {
          const keep = Object.entries(f.cols).every(([col, ok]) => ok.includes(display(r, +col).text));
          if (keep) delete sheet().hiddenRows[r]; else sheet().hiddenRows[r] = 1;
        }
        layout = null;
      });
    }

    // ---------- Graphiques, images, règles ----------
    const CHART_TYPES = [['column', 'Histogramme'], ['bar', 'Barres horizontales'], ['line', 'Courbe'], ['area', 'Aires'], ['pie', 'Secteurs'], ['doughnut', 'Anneau'], ['scatter', 'Nuage de points']];
    const absolute = (r1, c1, r2, c2) => `${FX.quoteSheet(sheet().name)}!$${FX.colName(c1)}$${r1 + 1}` + (r1 === r2 && c1 === c2 ? '' : `:$${FX.colName(c2)}$${r2 + 1}`);
    async function insertChart() {
      const b = dataBlock();
      const v = await dialog('Insérer un graphique', [{ name: 'type', label: 'Type', type: 'select', options: CHART_TYPES }, { name: 'title', label: 'Titre', value: '' }, { name: 'stacked', label: 'Séries empilées', type: 'checkbox' }], { message: `Données : ${XLSX.rangeText(b)}` });
      if (!v) return;
      const isText = (r, c) => typeof calc.value(book.active, r, c) === 'string';
      const header = b.r2 > b.r1 && (() => { for (let c = b.c1 + (b.c2 > b.c1 ? 1 : 0); c <= b.c2; c++) if (isText(b.r1, c)) return true; return false; })();
      const r1 = b.r1 + (header ? 1 : 0);
      const hasCats = b.c2 > b.c1 && (isText(r1, b.c1) || v.type === 'scatter' || !!cellAt(r1, b.c1)?.s?.fmt);
      const list = [];
      for (let c = b.c1 + (hasCats ? 1 : 0); c <= b.c2; c++) list.push({ ref: absolute(r1, c, b.r2, c), nameRef: header ? absolute(b.r1, c, b.r1, c) : null, name: `Série ${list.length + 1}` });
      if (!list.length) return;
      edit(() => sheet().objects.push({ kind: 'chart', type: v.type, title: v.title, stacked: v.stacked, cats: hasCats ? absolute(r1, b.c1, b.r2, b.c1) : null, series: list, r: b.r1, c: b.c2 + 2, w: 480, h: 290 }));
    }
    async function chartDialog(o) {
      const v = await dialog('Graphique', [{ name: 'type', label: 'Type', type: 'select', options: CHART_TYPES, value: o.type }, { name: 'title', label: 'Titre', value: o.title }, { name: 'stacked', label: 'Séries empilées', type: 'checkbox', value: o.stacked }]);
      if (v) edit(() => Object.assign(o, v));
    }
    async function insertImage() {
      const img = await UI.pickImage();
      if (!img) return;
      const w = Math.min(420, img.w);
      edit(() => sheet().objects.push({ kind: 'image', src: img.src, r: sel.r, c: sel.c, w, h: Math.round((img.h * w) / img.w) }));
    }
    async function conditionalDialog() {
      const v = await dialog('Mise en forme conditionnelle', [
        { name: 'type', label: 'Règle', type: 'select', options: [['gt', 'Supérieur à'], ['lt', 'Inférieur à'], ['eq', 'Égal à'], ['between', 'Entre'], ['contains', 'Le texte contient'], ['scale', 'Nuances de couleurs']] },
        { name: 'a', label: 'Valeur' }, { name: 'b', label: 'Seconde valeur (règle « Entre »)' },
        { name: 'look', label: 'Couleur', type: 'select', options: [['red', 'Rouge'], ['green', 'Vert'], ['yellow', 'Jaune']] }], { message: `Appliquer à ${XLSX.rangeText(box())}` });
      if (!v) return;
      const looks = { red: { fill: 'FFC7CE', color: '9C0006' }, green: { fill: 'C6EFCE', color: '006100' }, yellow: { fill: 'FFEB9C', color: '9C5700' } };
      const scales = { red: ['FFFFFF', 'F8696B'], green: ['FFFFFF', '63BE7B'], yellow: ['FFFFFF', 'FFD666'] };
      const range = XLSX.rangeText(box());
      edit(() => sheet().cond.push(v.type === 'scale' ? { range, type: 'scale', c1: scales[v.look][0], c2: scales[v.look][1] } : { range, type: v.type, a: v.a.replace(',', '.'), b: v.b.replace(',', '.'), ...looks[v.look] }));
    }
    async function validationDialog() {
      const v = await dialog('Liste déroulante', [{ name: 'list', label: 'Choix séparés par des points-virgules, ou plage (=A1:A10)' }], { message: `Appliquer à ${XLSX.rangeText(box())}. Laisse vide pour retirer la liste.` });
      if (!v) return;
      const b = box(), range = XLSX.rangeText(b), text = v.list.trim();
      edit(() => {
        sheet().valid = sheet().valid.filter((x2) => { const q = FX.parseRange(x2.range); return !(q && overlap(q, b)); });
        if (text) sheet().valid.push({ range, source: text.startsWith('=') ? text.slice(1).toUpperCase() : `"${text.split(';').map((x2) => x2.trim().replace(/[",]/g, ' ')).join(',')}"` });
      });
    }
    async function namesDialog() {
      const list = Object.entries(book.names).map(([k, f]) => `${k} = ${f}`).join('\n');
      const v = await dialog('Noms définis', [{ name: 'name', label: 'Nom pour la sélection' }], { message: list || 'Aucun nom pour le moment.' });
      if (!v || !v.name) return;
      const name = v.name.trim().toUpperCase();
      if (!/^[A-ZÀ-Ý_][\wÀ-ÿ.]*$/.test(name) || FX.parseRef(name)) { toast('Nom non valide (pas d’espace, et différent d’une adresse de cellule).'); return; }
      const b = box();
      edit(() => { book.names[name] = absolute(b.r1, b.c1, b.r2, b.c2); });
    }

    // ---------- Commentaires et protection ----------
    async function commentDialog() {
      const k = key(sel.r, sel.c), old = sheet().comments?.[k] || '';
      const v = await dialog(`Commentaire de ${FX.addr(sel.r, sel.c)}`, [{ name: 'text', label: 'Texte (laisser vide pour supprimer)', type: 'textarea', value: old }]);
      if (!v) return;
      edit(() => {
        sheet().comments = { ...sheet().comments };
        if (v.text.trim()) sheet().comments[k] = v.text.trim(); else delete sheet().comments[k];
      });
      scroller.focus();
    }
    function toggleProtection() {
      commit();
      const on = !sheet().protected;
      edit(() => { sheet().protected = on; });
      toast(on ? 'Feuille protégée. Les cellules déverrouillées restent modifiables.' : 'Protection retirée.');
    }
    function toggleLock() {
      if (sheet().protected) { toast('Retire d’abord la protection de la feuille.'); return; }
      const on = !cellAt(sel.r, sel.c)?.s?.unlocked;
      setStyle({ unlocked: on });
      toast(on ? 'Cellules déverrouillées : modifiables même quand la feuille est protégée.' : 'Cellules verrouillées.');
    }

    // ---------- Outils de données ----------
    const rowCells = (r, b) => Array.from({ length: b.c2 - b.c1 + 1 }, (_, j) => cellAt(r, b.c1 + j));
    async function removeDuplicates() {
      commit();
      const b = dataBlock();
      const v = await dialog('Supprimer les doublons', [{ name: 'header', label: 'La première ligne contient les titres', type: 'checkbox', value: looksLikeHeader(b) }], { message: `Plage ${XLSX.rangeText(b)} : les lignes identiques ne sont gardées qu’une fois.` });
      if (!v) return;
      const start = b.r1 + (v.header ? 1 : 0), seen = new Set(), kept = [];
      for (let r = start; r <= b.r2; r++) {
        const id = JSON.stringify(rowCells(r, b).map((_, j) => { const x2 = calc.value(book.active, r, b.c1 + j); return typeof x2 === 'string' ? x2.toLowerCase() : x2; }));
        if (!seen.has(id)) { seen.add(id); kept.push({ r, cells: structuredClone(rowCells(r, b)) }); }
      }
      const removed = b.r2 - start + 1 - kept.length;
      if (!removed) { toast('Aucun doublon.'); return; }
      const done = edit(() => {
        for (let r = start; r <= b.r2; r++) {
          const row = kept[r - start];
          for (let j = 0; j <= b.c2 - b.c1; j++) {
            const k = key(r, b.c1 + j), cell = row?.cells[j];
            if (!cell) { delete sheet().cells[k]; continue; }
            if (cell.f !== undefined) { cell.f = FX.shift(cell.f, r - row.r, 0); delete cell.cached; }
            sheet().cells[k] = cell;
          }
        }
      });
      if (done) toast(`${removed} doublon(s) supprimé(s)`);
    }
    async function textToColumns() {
      commit();
      const b = box(), max = calc.size(book.active);
      const c = b.c1, r1 = b.r1, r2 = Math.min(b.r2, max.r);
      const v = await dialog('Convertir en colonnes', [
        { name: 'sep', label: 'Séparateur', type: 'select', options: [[';', 'Point-virgule'], [',', 'Virgule'], ['\t', 'Tabulation'], [' ', 'Espace'], ['other', 'Autre']] },
        { name: 'other', label: 'Autre séparateur' }], { message: `Colonne ${FX.colName(c)} : le texte est réparti dans les colonnes de droite.` });
      if (!v) return;
      const sep = v.sep === 'other' ? v.other : v.sep === '\\t' || v.sep === '\t' ? '\t' : v.sep;
      if (!sep) return;
      const parts = [];
      for (let r = r1; r <= r2; r++) { const x2 = calc.value(book.active, r, c); if (typeof x2 === 'string' && x2.includes(sep)) parts.push([r, x2.split(sep)]); }
      if (!parts.length) { toast('Aucune cellule de la sélection ne contient ce séparateur.'); return; }
      const overwrites = parts.some(([r, list]) => list.some((_, j) => j && inputText(r, c + j) !== ''));
      if (overwrites && !(await dialog('Remplacer les données ?', [], { message: 'Des cellules à droite contiennent déjà quelque chose.', ok: 'Remplacer' }))) return;
      // Un morceau commençant par = reste du texte : il ne doit pas devenir une formule
      edit(() => parts.forEach(([r, list]) => list.forEach((part, j) => { const t = part.trim(); setInput(r, c + j, t.startsWith('=') ? "'" + t : t); })));
    }
    function pivotSheet(b, rowCol, colCol, valueCol, fn) {
      const source = sheet();
      const abs = (col) => `${FX.quoteSheet(source.name)}!$${FX.colName(col)}$${b.r1 + 2}:$${FX.colName(col)}$${b.r2 + 1}`;
      const labels = (col) => {
        const set = new Map();
        for (let r = b.r1 + 1; r <= b.r2; r++) { const x2 = calc.value(book.active, r, col); if (x2 !== null && x2 !== '' && !(x2 instanceof FX.Err)) set.set(String(x2).toLowerCase(), x2); }
        return [...set.values()].sort(FX.compare);
      };
      const rowLabels = labels(rowCol), colLabels = colCol === null ? [] : labels(colCol);
      if (!rowLabels.length || rowLabels.length > 1000 || colLabels.length > 100) { toast('Il faut entre 1 et 1000 lignes et au plus 100 colonnes différentes.'); return false; }
      const title = (col) => String(calc.value(book.active, b.r1, col) ?? FX.colName(col));
      const [fname, flabel] = { SUM: ['SUMIFS', 'Somme'], COUNT: ['COUNTIFS', 'Nombre'], AVERAGE: ['AVERAGEIFS', 'Moyenne'], MAX: ['MAXIFS', 'Maximum'], MIN: ['MINIFS', 'Minimum'] }[fn];
      const formula = (criteria) => {
        const list = criteria.map(([col, ref]) => `${abs(col)},${ref}`).join(',');
        if (fname === 'COUNTIFS') return `COUNTIFS(${list || `${abs(valueCol)},"<>"`})`;
        if (!list) return `${fn}(${abs(valueCol)})`;
        return `IFERROR(${fname}(${abs(valueCol)},${list}),"")`;
      };
      return edit(() => {
        const out = XLSX.blankSheet(uniqueName('Synthèse'));
        const bold = { b: true, fill: 'DCE6F7' };
        const put = (r, c, cell) => { out.cells[key(r, c)] = cell; };
        const width = colLabels.length || 1;
        put(0, 0, { v: title(rowCol), s: bold });
        if (colLabels.length) colLabels.forEach((label, j) => put(0, j + 1, { v: label, s: bold }));
        else put(0, 1, { v: `${flabel} de ${title(valueCol)}`, s: bold });
        if (colLabels.length) put(0, width + 1, { v: 'Total', s: bold });
        rowLabels.forEach((label, i) => {
          put(i + 1, 0, { v: label });
          for (let j = 0; j < width; j++) put(i + 1, j + 1, { f: formula([[rowCol, `$A${i + 2}`], ...(colLabels.length ? [[colCol, `${FX.colName(j + 1)}$1`]] : [])]) });
          if (colLabels.length) put(i + 1, width + 1, { f: formula([[rowCol, `$A${i + 2}`]]), s: { b: true } });
        });
        const last = rowLabels.length + 1;
        put(last, 0, { v: 'Total', s: bold });
        for (let j = 0; j < width; j++) put(last, j + 1, { f: formula(colLabels.length ? [[colCol, `${FX.colName(j + 1)}$1`]] : []), s: bold });
        if (colLabels.length) put(last, width + 1, { f: formula([]), s: bold });
        out.cols[0] = 160;
        for (let j = 1; j <= width + 1; j++) out.cols[j] = 120;
        book.sheets.splice(book.active + 1, 0, out);
        book.active += 1;
        sel = { r: 0, c: 0, r2: 0, c2: 0 };
        layout = null;
      });
    }
    async function pivotDialog() {
      commit();
      const b = dataBlock();
      if (b.r2 <= b.r1) { toast('Place le curseur dans un tableau avec une ligne de titres.'); return; }
      const columns = Array.from({ length: b.c2 - b.c1 + 1 }, (_, j) => [String(b.c1 + j), String(calc.value(book.active, b.r1, b.c1 + j) ?? FX.colName(b.c1 + j))]);
      const numeric = columns.find(([c]) => typeof calc.value(book.active, b.r1 + 1, +c) === 'number');
      const v = await dialog('Tableau de synthèse', [
        { name: 'row', label: 'Lignes', type: 'select', options: columns },
        { name: 'col', label: 'Colonnes', type: 'select', options: [['', '(aucune)'], ...columns] },
        { name: 'val', label: 'Valeurs', type: 'select', options: columns, value: numeric?.[0] },
        { name: 'fn', label: 'Calcul', type: 'select', options: [['SUM', 'Somme'], ['COUNT', 'Nombre de lignes'], ['AVERAGE', 'Moyenne'], ['MAX', 'Maximum'], ['MIN', 'Minimum']] }],
      { message: `Données : ${XLSX.rangeText(b)}. La synthèse est créée dans une nouvelle feuille.`, ok: 'Créer' });
      if (v) pivotSheet(b, +v.row, v.col === '' ? null : +v.col, +v.val, v.fn);
    }
    // Cherche la valeur d'une cellule pour qu'une formule atteigne un objectif
    function seek(target, goal, variable) {
      const si = book.active, k = key(variable.r, variable.c);
      const before = sheet().cells[k];
      const attempt = (x2) => { sheet().cells[k] = { ...before, v: x2 }; calc.reset(); const out = calc.value(si, target.r, target.c); return typeof out === 'number' ? out - goal : NaN; };
      let x0 = typeof before?.v === 'number' ? before.v : 0, y0 = attempt(x0);
      let x1 = x0 === 0 ? 1 : x0 * 1.01, found = null;
      for (let i = 0; i < 100 && found === null; i++) {
        const y1 = attempt(x1);
        if (Math.abs(y1) < 1e-11 || (Math.abs(y1) < 1e-6 && Math.abs(x1 - x0) < 1e-12 * Math.max(1, Math.abs(x1)))) found = x1;
        else if (!Number.isFinite(y1) || y1 === y0) x1 = x1 * 2 + 1;
        else { const next = x1 - (y1 * (x1 - x0)) / (y1 - y0); x0 = x1; y0 = y1; x1 = next; }
      }
      // Une solution ronde est préférée quand elle convient aussi bien
      if (found !== null) { const neat = +found.toFixed(7); if (Math.abs(attempt(neat)) < 1e-9) found = neat; }
      if (before) sheet().cells[k] = before; else delete sheet().cells[k];
      calc.reset();
      return found === null ? null : +found.toPrecision(12);
    }
    async function goalDialog() {
      commit();
      const v = await dialog('Valeur cible', [{ name: 'cell', label: 'Cellule à définir (avec une formule)', value: FX.addr(sel.r, sel.c) }, { name: 'goal', label: 'Valeur à atteindre' }, { name: 'by', label: 'Cellule à modifier' }], { ok: 'Chercher' });
      if (!v) return;
      const target = FX.parseRef(v.cell.trim()), by = FX.parseRef(v.by.trim()), goal = FX.parseNumber(v.goal);
      if (!target || !by || goal === null || cellAt(target.r, target.c)?.f === undefined || cellAt(by.r, by.c)?.f !== undefined) { toast('Il faut une cellule avec formule, un nombre, et une cellule à modifier sans formule.'); return; }
      const found = seek(target, goal, by);
      if (found === null) { toast('Aucune solution trouvée.'); refresh(); return; }
      if (edit(() => { sheet().cells[key(by.r, by.c)] = { ...cellAt(by.r, by.c), v: found }; })) toast(`Solution : ${FX.addr(by.r, by.c)} = ${FX.general(found).replace('.', ',')}`);
    }

    // ---------- Feuilles ----------
    function switchSheet(i) {
      if (i === book.active) return;
      // Une formule en cours peut viser une autre feuille
      if (editing && !pointing()) commit();
      book.active = i; sel = { r: 0, c: 0, r2: 0, c2: 0 }; selObject = null; layout = null;
      scroller.scrollTop = scroller.scrollLeft = 0;
      refresh();
    }
    function uniqueName(base) { let name = base, i = 2; while (book.sheets.some((x2) => x2.name.toLowerCase() === name.toLowerCase())) name = `${base} (${i++})`; return name; }
    function addSheet() { commit(); edit(() => { let i = book.sheets.length + 1; while (book.sheets.some((x2) => x2.name === 'Feuil' + i)) i++; book.sheets.push(XLSX.blankSheet('Feuil' + i)); book.active = book.sheets.length - 1; sel = { r: 0, c: 0, r2: 0, c2: 0 }; layout = null; }); }
    async function renameSheet(i) {
      const v = await dialog('Renommer la feuille', [{ name: 'name', label: 'Nom', value: book.sheets[i].name }]);
      if (!v) return;
      const name = v.name.trim(), old = book.sheets[i].name;
      if (!name || name.length > 31 || /[\\/?*[\]:]/.test(name) || book.sheets.some((x2, k) => k !== i && x2.name.toLowerCase() === name.toLowerCase())) { toast('Nom non valide ou déjà utilisé (31 caractères maximum, sans \\ / ? * [ ] :).'); return; }
      edit(() => {
        book.sheets[i].name = name;
        const fix = (f) => { try { return FX.tokenize(f).map((t) => { if (t.type !== 'ref' || !t.v.includes('!')) return t.v; const b = FX.refBounds(t.v); return b.sheet.toLowerCase() === old.toLowerCase() ? FX.quoteSheet(name) + t.v.slice(t.v.lastIndexOf('!')) : t.v; }).join(''); } catch (e) { return f; } };
        for (const sh of book.sheets) {
          for (const cell of Object.values(sh.cells)) if (cell.f !== undefined) cell.f = fix(cell.f);
          for (const o of sh.objects.filter((x2) => x2.kind === 'chart')) { if (o.cats) o.cats = fix(o.cats); for (const se of o.series) { se.ref = fix(se.ref); if (se.nameRef) se.nameRef = fix(se.nameRef); } }
          for (const x2 of sh.valid) if (x2.source.includes('!')) x2.source = fix(x2.source);
        }
        for (const n of Object.keys(book.names)) book.names[n] = fix(book.names[n]);
      });
    }
    function duplicateSheet(i) { edit(() => { const copy2 = structuredClone(book.sheets[i]); copy2.name = uniqueName(copy2.name.slice(0, 26)); book.sheets.splice(i + 1, 0, copy2); book.active = i + 1; layout = null; }); }
    function moveSheet(i, d) { edit(() => { const [x2] = book.sheets.splice(i, 1); book.sheets.splice(i + d, 0, x2); book.active = i + d; layout = null; }); }
    async function deleteSheet(i) {
      if (!(await dialog('Supprimer la feuille', [], { message: `Supprimer « ${book.sheets[i].name} » et tout son contenu ?`, ok: 'Supprimer' }))) return;
      edit(() => { book.sheets.splice(i, 1); book.active = Math.max(0, i - 1); layout = null; });
    }

    // ---------- Recherche, somme, fonctions ----------
    async function findDialog() {
      const v = await dialog('Rechercher et remplacer', [{ name: 'q', label: 'Rechercher' }, { name: 'r', label: 'Remplacer par' }, { name: 'all', label: 'Tout remplacer dans la feuille', type: 'checkbox' }]);
      if (!v || !v.q) return;
      const q = v.q.toLowerCase();
      const hits = Object.keys(sheet().cells).map(unkey).filter(([r, c]) => (inputText(r, c) + '\n' + display(r, c).text).toLowerCase().includes(q)).sort((a, z) => a[0] - z[0] || a[1] - z[1]);
      if (!hits.length) { toast('Texte introuvable dans cette feuille.'); return; }
      if (v.all) {
        const re = new RegExp(v.q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
        let count = 0;
        edit(() => { for (const [r, c] of hits) { const before = inputText(r, c); const after = before.replace(re, () => { count++; return v.r; }); if (after !== before) setInput(r, c, after); } });
        toast(`${count} remplacement(s)`);
      } else {
        const next = hits.find(([r, c]) => r > sel.r || (r === sel.r && c > sel.c)) || hits[0];
        select(next[0], next[1]);
        toast(`${hits.length} cellule(s) trouvée(s)`);
      }
      scroller.focus();
    }
    function autoSum(fn) {
      const b = box();
      if (b.r1 !== b.r2) { edit(() => { for (let c = b.c1; c <= b.c2; c++) sheet().cells[key(b.r2 + 1, c)] = { ...cellAt(b.r2 + 1, c), f: `${fn}(${XLSX.rangeText({ r1: b.r1, r2: b.r2, c1: c, c2: c })})` }; }); return; }
      const isNum = (r, c) => typeof calc.value(book.active, r, c) === 'number';
      let r = sel.r - 1;
      while (r >= 0 && isNum(r, sel.c)) r--;
      let ref = '';
      if (r < sel.r - 1) ref = XLSX.rangeText({ r1: r + 1, r2: sel.r - 1, c1: sel.c, c2: sel.c });
      else { let c = sel.c - 1; while (c >= 0 && isNum(sel.r, c)) c--; if (c < sel.c - 1) ref = XLSX.rangeText({ r1: sel.r, r2: sel.r, c1: c + 1, c2: sel.c - 1 }); }
      startEdit('=' + FX.toLocal(`${fn}()`).replace('()', `(${ref})`));
      if (editing) editing.quick = false;
    }
    async function functionDialog() {
      const v = await dialog('Insérer une fonction', [{ name: 'fn', label: `Fonction (${FX.functionNames().length} disponibles)`, type: 'select', options: FX.functionNames() }]);
      if (v) { startEdit(`=${v.fn}(`); if (editing) editing.quick = false; }
    }

    nameBox.addEventListener('keydown', (e) => {
      if (e.key !== 'Enter') return;
      const text = nameBox.value.trim();
      const named = book.names[text.toUpperCase()];
      const b = FX.parseRange(named ? named.split('!').pop() : text);
      if (!b) { toast('Adresse inconnue.'); return; }
      commit();
      select(b.r1, b.c1);
      sel.r2 = b.r2; sel.c2 = b.c2;
      draw(); updateBars(); scroller.focus();
    });
    formulaInput.addEventListener('focus', () => { if (!editing) { startEdit(undefined, true); if (editing) editing.quick = false; else formulaInput.blur(); } });
    formulaInput.addEventListener('input', () => { if (editing) { editing.input.value = formulaInput.value; editing.point = null; } });
    formulaInput.addEventListener('keydown', (e) => { if (!editing) return; if (['Enter', 'Escape', 'Tab'].includes(e.key)) { editorKeys(e); formulaInput.blur(); scroller.focus(); } });

    // ---------- Ruban ----------
    const b_ = (label, title, action, style) => ({ label, title, action, style });
    const bar = ribbon({
      Accueil: [
        ['Historique', [b_('↶', 'Annuler (Ctrl+Z)', undo), b_('↷', 'Rétablir (Ctrl+Y)', redo)]],
        ['Police', [
          { title: 'Police', width: 120, options: ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New'], action: (v) => setStyle({ font: v === 'Calibri' ? null : v }) },
          { title: 'Taille', width: 60, options: [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36], value: 11, action: (v) => setStyle({ size: +v === 11 ? null : +v }) },
          b_('G', 'Gras', () => toggle('b'), 'font-weight:800'), b_('I', 'Italique', () => toggle('i'), 'font-style:italic'), b_('S', 'Souligné', () => toggle('u'), 'text-decoration:underline'), b_('ab', 'Barré', () => toggle('st'), 'text-decoration:line-through'),
          { color: '#c62828', label: 'A', title: 'Couleur du texte', style: 'border-bottom:3px solid #c62828', action: (v) => setStyle({ color: OOXML.hexOf(v) }) },
          { color: '#fff176', label: '▮', title: 'Couleur de remplissage', style: 'color:#e5b800', action: (v) => setStyle({ fill: OOXML.hexOf(v) }) },
          b_('Sans fond', '', () => setStyle({ fill: null })),
          { title: 'Bordures', options: [['', 'Bordures'], ['all', 'Toutes'], ['outer', 'Contour'], ['bottom', 'En bas'], ['none', 'Aucune']], reset: true, action: (v) => v && borders(v) }]],
        ['Alignement', [b_('⯇≡', 'Aligner à gauche', () => setStyle({ h: 'left' })), b_('≡', 'Centrer', () => setStyle({ h: 'center' })), b_('≡⯈', 'Aligner à droite', () => setStyle({ h: 'right' })),
          { title: 'Alignement vertical', options: [['', 'Vertical'], ['top', 'En haut'], ['center', 'Au milieu'], ['bottom', 'En bas']], reset: true, action: (v) => v && setStyle({ v: v === 'bottom' ? null : v }) },
          b_('Renvoi à la ligne', '', () => toggle('wrap')), b_('Fusionner', 'Fusionner ou défusionner', toggleMerge)]],
        ['Nombre', [{ title: 'Format de nombre', width: 150, options: FORMATS, action: (v) => setStyle({ fmt: v || null }) }, b_('+,0', 'Ajouter une décimale', () => decimals(1)), b_('−,0', 'Retirer une décimale', () => decimals(-1))]],
        ['Édition', [{ label: 'Σ Somme', menu: [['Somme', 'SUM'], ['Moyenne', 'AVERAGE'], ['Nombre', 'COUNT'], ['Maximum', 'MAX'], ['Minimum', 'MIN']].map(([label, fn]) => ({ label, action: () => autoSum(fn) })) }, b_('Rechercher', 'Rechercher et remplacer (Ctrl+F)', findDialog)]],
      ],
      Insertion: [['Objets', [b_('Graphique', '', insertChart), b_('Image', '', insertImage), b_('Fonction', '', functionDialog), b_('Commentaire', 'Ajouter, modifier ou supprimer le commentaire de la cellule', commentDialog)]], ['Synthèse', [b_('Tableau de synthèse', 'Regroupe et calcule les données dans une nouvelle feuille', pivotDialog)]]],
      Données: [
        ['Trier et filtrer', [b_('Trier A→Z', '', () => sort(false)), b_('Trier Z→A', '', () => sort(true)), b_('Filtre', 'Activer ou retirer le filtre', toggleFilter)]],
        ['Outils', [b_('Doublons', 'Supprimer les doublons', removeDuplicates), b_('Convertir', 'Répartir un texte dans plusieurs colonnes', textToColumns), b_('Valeur cible', '', goalDialog)]],
        ['Protection', [b_('Protéger la feuille', 'Activer ou retirer la protection', toggleProtection), b_('Verrouillage', 'Verrouiller ou déverrouiller les cellules sélectionnées', toggleLock)]],
        ['Règles', [b_('Mise en forme conditionnelle', '', conditionalDialog), b_('Retirer les règles', '', () => edit(() => { sheet().cond = []; })), b_('Liste déroulante', '', validationDialog), b_('Noms', 'Noms définis', namesDialog)]],
      ],
      Affichage: [['Affichage', [
        b_('Figer les volets', 'Fige les lignes et colonnes avant la cellule active', () => edit(() => { sheet().freeze = { r: sel.r, c: sel.c }; scroller.scrollTop = scroller.scrollLeft = 0; })),
        b_('Libérer les volets', '', () => edit(() => { sheet().freeze = { r: 0, c: 0 }; })),
        { title: 'Zoom', options: [50, 75, 90, 100, 110, 125, 150, 200].map((z) => [z, z + ' %']), value: 100, action: (v) => { zoom = v / 100; draw(); } }]]],
    });

    container.append(bar, h('div.formulabar', {}, nameBox, h('span.fx', {}, 'fx'), formulaInput), scroller, h('div.statusbar', {}, sheetTabs, h('span.spacer'), summary));
    new ResizeObserver(() => schedule()).observe(scroller);
    refresh();
    scroller.focus();

    function load(next) {
      book = { sheets: next.sheets, names: next.names || {}, active: next.active || 0 };
      undoStack = []; redoStack = []; clipboard = null; layout = null; sel = { r: 0, c: 0, r2: 0, c2: 0 };
      refresh();
    }
    // Grille imprimable (valeurs affichées)
    function printContent() {
      commit();
      const m = calc.size(book.active), sh = sheet(), spill = calc.spilled(book.active).map;
      const table = h('table.print-sheet');
      const skip = new Set();
      for (let r = 0; r <= m.r; r++) {
        if (sh.hiddenRows[r]) continue;
        const tr = h('tr');
        for (let c = 0; c <= m.c; c++) {
          if (sh.hiddenCols[c] || skip.has(key(r, c))) continue;
          const sty = cellAt(r, c)?.s || {};
          const td = h('td', { style: `width:${sh.cols[c] || DEF_W}px;${sty.b ? 'font-weight:700;' : ''}${sty.i ? 'font-style:italic;' : ''}${sty.fill ? `background:#${sty.fill};` : ''}${sty.color ? `color:#${sty.color};` : ''}text-align:${sty.h || (typeof calc.value(book.active, r, c) === 'number' ? 'right' : 'left')}` }, cellAt(r, c) || spill.has(key(r, c)) ? display(r, c).text : '');
          const merged = mergeAt(r, c);
          if (merged) { td.colSpan = merged.c2 - merged.c1 + 1; td.rowSpan = merged.r2 - merged.r1 + 1; for (let i = merged.r1; i <= merged.r2; i++) for (let j = merged.c1; j <= merged.c2; j++) skip.add(key(i, j)); }
          tr.append(td);
        }
        table.append(tr);
      }
      UI.setPageStyle('@page { size: A4 landscape; margin: 12mm; }');
      return h('div', {}, h('h3', {}, sh.name), table, ...sh.objects.map((o) => { const node = canvas.querySelector(`[data-obj="${sh.objects.indexOf(o)}"]`)?.firstElementChild; return node ? node.cloneNode(true) : null; }).filter(Boolean));
    }

    return {
      formats: ['xlsx', 'csv'],
      async open(bytes, ext) {
        if (ext === 'csv') {
          let text;
          try { text = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch (e) { text = new TextDecoder('windows-1252').decode(bytes); }
          load({ sheets: [XLSX.blankSheet('Feuil1')] });
          XLSX.parseCSV(text).forEach((row, r) => row.forEach((v, c) => {
            if (v === '') return;
            // Un CSV ne doit jamais créer de formule active
            setInput(r, c, v.startsWith('=') ? "'" + v : v);
          }));
          refresh();
          return [];
        }
        const model = await XLSX.read(bytes);
        load(model);
        return model.warnings;
      },
      async save(ext, title) {
        commit();
        calc.reset();
        if (ext === 'csv') {
          const m = calc.size(book.active), spill = calc.spilled(book.active).map, rows = [];
          for (let r = 0; r <= m.r; r++) rows.push(Array.from({ length: m.c + 1 }, (_, c) => (cellAt(r, c) || spill.has(key(r, c)) ? display(r, c).text.replace(/ /g, '') : '')));
          return new TextEncoder().encode(XLSX.toCSV(rows));
        }
        return XLSX.write(book, { title, valueOf: calc.value, values: calc.range, spilled: calc.spilled });
      },
      print: printContent,
      key(e) { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); findDialog(); } },
      // pour les tests
      debug: { get book() { return book; }, calc, seek, pivot: pivotSheet, protect: toggleProtection, set: (r, c, t) => edit(() => setInput(r, c, t)), text: (r, c) => display(r, c).text, select, structure },
    };
  }
  return { mount, createCalc, drawChart };
})();
