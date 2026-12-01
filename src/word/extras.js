'use strict';
// Outils du traitement de texte sans lien avec l'interface : équations, données de publipostage, formes.
const WordExtras = (() => {
  const esc = (s) => String(s ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  // ============ Équations ============
  // Syntaxe façon LaTeX : \frac{a}{b}  \sqrt{x}  x^2  x_i  \sum_{i=1}^{n} i  \alpha  \pm
  const EQ = (() => {
    const SYM = { alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', theta: 'θ', lambda: 'λ', mu: 'μ', pi: 'π', rho: 'ρ', sigma: 'σ', tau: 'τ', phi: 'φ', omega: 'ω',
      Delta: 'Δ', Sigma: 'Σ', Omega: 'Ω', Pi: 'Π', Gamma: 'Γ', Theta: 'Θ', pm: '±', times: '×', div: '÷', leq: '≤', geq: '≥', neq: '≠', approx: '≈', infty: '∞', cdot: '·',
      to: '→', rightarrow: '→', leftarrow: '←', in: '∈', partial: '∂', nabla: '∇', degree: '°', ldots: '…', forall: '∀', exists: '∃' };
    const NARY = { sum: '∑', prod: '∏', int: '∫', oint: '∮' };
    const NARY_BACK = Object.fromEntries(Object.entries(NARY).map(([k, v]) => [v, k]));
    const SYM_BACK = Object.fromEntries(Object.entries(SYM).map(([k, v]) => [v, k]));

    function parse(src) {
      let i = 0;
      src = String(src || '');
      const group = () => {
        if (src[i] === '{') { i++; const s = seq('}'); if (src[i] === '}') i++; return s; }
        return atom() || { t: 'seq', items: [] };
      };
      function atom() {
        const ch = src[i];
        if (ch === undefined) return null;
        if (ch === '{') return group();
        if (ch === '\\') {
          i++;
          const m = /^[A-Za-z]+/.exec(src.slice(i));
          if (!m) { const lit = src[i++] || ''; return { t: 's', s: lit }; }
          i += m[0].length;
          const name = m[0];
          if (name === 'frac') { const n = group(), d = group(); return { t: 'frac', n, d }; }
          if (name === 'sqrt') return { t: 'sqrt', x: group() };
          if (NARY[name]) return { t: 'nary', op: NARY[name], sub: null, sup: null, body: null };
          if (SYM[name]) return { t: 's', s: SYM[name] };
          return { t: 's', s: name };
        }
        i++;
        return { t: 's', s: ch };
      }
      function item() {
        let a = atom();
        if (!a) return null;
        let sub = null, sup = null;
        while (src[i] === '^' || src[i] === '_') {
          const k = src[i++];
          const g = group();
          if (k === '^') sup = g; else sub = g;
        }
        if (a.t === 'nary') {
          a.sub = sub; a.sup = sup;
          const save = i;
          const body = item();
          a.body = body || (i = save, null);
          return a;
        }
        return sub || sup ? { t: 'sc', b: a, sub, sup } : a;
      }
      function seq(end) {
        const items = [];
        while (i < src.length && src[i] !== end) {
          const a = item();
          if (!a) break;
          items.push(a);
        }
        return { t: 'seq', items };
      }
      return seq(null);
    }

    const html = (n) => {
      if (!n) return '';
      switch (n.t) {
        case 'seq': return n.items.map(html).join('');
        case 's': return /[A-Za-z]/.test(n.s) && n.s.length === 1 ? `<i>${esc(n.s)}</i>` : esc(n.s);
        case 'frac': return `<span class="eq-f"><span>${html(n.n)}</span><span>${html(n.d)}</span></span>`;
        case 'sqrt': return `<span class="eq-r">√<span>${html(n.x)}</span></span>`;
        case 'sc': return `${html(n.b)}${n.sub ? `<sub>${html(n.sub)}</sub>` : ''}${n.sup ? `<sup>${html(n.sup)}</sup>` : ''}`;
        case 'nary': return `<span class="eq-n"><span>${html(n.sup)}</span><span class="op">${n.op}</span><span>${html(n.sub)}</span></span>${html(n.body)}`;
        default: return '';
      }
    };

    const M = (tag, inner) => `<m:${tag}>${inner}</m:${tag}>`;
    const run = (s) => `<m:r><m:t xml:space="preserve">${esc(s)}</m:t></m:r>`;
    function omml(n) {
      if (!n) return '';
      switch (n.t) {
        case 'seq': {
          let out = '', buf = '';
          for (const it of n.items) {
            if (it.t === 's') { buf += it.s; continue; }
            if (buf) { out += run(buf); buf = ''; }
            out += omml(it);
          }
          return out + (buf ? run(buf) : '');
        }
        case 's': return run(n.s);
        case 'frac': return M('f', M('num', omml(n.n)) + M('den', omml(n.d)));
        case 'sqrt': return M('rad', '<m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>' + M('e', omml(n.x)));
        case 'sc':
          if (n.sub && n.sup) return M('sSubSup', M('e', omml(n.b)) + M('sub', omml(n.sub)) + M('sup', omml(n.sup)));
          if (n.sup) return M('sSup', M('e', omml(n.b)) + M('sup', omml(n.sup)));
          return M('sSub', M('e', omml(n.b)) + M('sub', omml(n.sub)));
        case 'nary': return M('nary', `<m:naryPr><m:chr m:val="${n.op}"/><m:limLoc m:val="${n.op === '∫' || n.op === '∮' ? 'subSup' : 'undOvr'}"/>${n.sub ? '' : '<m:subHide m:val="1"/>'}${n.sup ? '' : '<m:supHide m:val="1"/>'}</m:naryPr>`
          + M('sub', omml(n.sub)) + M('sup', omml(n.sup)) + M('e', omml(n.body)));
        default: return '';
      }
    }

    // OMML (Word) -> notre syntaxe
    const lit = (s) => Array.from(s).map((c) => (SYM_BACK[c] ? `\\${SYM_BACK[c]} ` : '{}^_\\'.includes(c) ? '\\' + c : c)).join('');
    function fromOmml(el) {
      const kids = (e) => Array.from(e.children);
      const sub = (e, name) => { const k = kids(e).find((c) => c.localName === name); return k ? kids(k).map(fromOmml).join('') + (kids(k).length ? '' : (k.textContent || '')) : ''; };
      const text = (e) => kids(e).filter((c) => c.localName === 't').map((t) => t.textContent).join('');
      switch (el.localName) {
        case 'r': return lit(text(el));
        case 'f': return `\\frac{${sub(el, 'num')}}{${sub(el, 'den')}}`;
        case 'rad': return `\\sqrt{${sub(el, 'e')}}`;
        case 'sSup': return `{${sub(el, 'e')}}^{${sub(el, 'sup')}}`;
        case 'sSub': return `{${sub(el, 'e')}}_{${sub(el, 'sub')}}`;
        case 'sSubSup': return `{${sub(el, 'e')}}_{${sub(el, 'sub')}}^{${sub(el, 'sup')}}`;
        case 'nary': {
          const chr = Array.from(el.getElementsByTagNameNS('*', 'chr'))[0];
          const op = (chr && (chr.getAttribute('m:val') || chr.getAttribute('val'))) || '∫';
          const name = NARY_BACK[op] || 'int';
          const s = sub(el, 'sub'), u = sub(el, 'sup');
          return `\\${name}${s ? `_{${s}}` : ''}${u ? `^{${u}}` : ''}{${sub(el, 'e')}}`;
        }
        case 'd': {
          const pr = kids(el).find((c) => c.localName === 'dPr');
          const get = (n, d) => { const x = pr && kids(pr).find((c) => c.localName === n); return x ? (x.getAttribute('m:val') ?? x.getAttribute('val') ?? d) : d; };
          return get('begChr', '(') + kids(el).filter((c) => c.localName === 'e').map((e) => kids(e).map(fromOmml).join('')).join(',') + get('endChr', ')');
        }
        case 'oMath': case 'oMathPara': case 'e': case 'num': case 'den': case 'func': case 'fName': case 'lim': case 'box': case 'bar': case 'acc': case 'groupChr':
        case 'limLow': case 'limUpp': case 'eqArr': case 'm': case 'mr':
          return kids(el).filter((c) => !/Pr$/.test(c.localName)).map(fromOmml).join('');
        default: return '';
      }
    }
    return { parse, html, omml, fromOmml };
  })();

  // ============ Données de publipostage (CSV / TSV) ============
  function parseCSV(text) {
    text = String(text).replace(/^﻿/, '');
    const first = text.split(/\r?\n/)[0] || '';
    const sep = [';', '\t', ','].map((c) => [c, first.split(c).length]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = [];
    let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (quoted) {
        if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; } else if (c === '"') quoted = false; else cell += c;
      } else if (c === '"') quoted = true;
      else if (c === sep) { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += c;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    const clean = rows.filter((r) => r.some((x) => x.trim()));
    if (!clean.length) return { fields: [], records: [] };
    const fields = clean[0].map((f) => f.trim());
    return { fields, records: clean.slice(1).map((r) => Object.fromEntries(fields.map((f, i) => [f, (r[i] ?? '').trim()]))) };
  }

  // ============ Formes et zones de texte ============
  const SHAPES = { textbox: 'Zone de texte', rect: 'Rectangle', round: 'Rectangle arrondi', ellipse: 'Ellipse', triangle: 'Triangle', diamond: 'Losange' };
  const PRST = { textbox: 'rect', rect: 'rect', round: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', diamond: 'diamond' };
  const KIND_FROM_PRST = { rect: 'rect', roundRect: 'round', ellipse: 'ellipse', triangle: 'triangle', diamond: 'diamond' };
  function shapeHtml({ kind = 'rect', fill = '', line = '666666', text = '', w = 180, h = 90 }) {
    const lines = String(text).split('\n').map((l) => esc(l)).join('<br>');
    return `<span class="shape" data-kind="${kind}" data-fill="${esc(fill)}" data-line="${esc(line)}" data-text="${esc(text)}" contenteditable="false" style="width:${Math.round(w)}px;height:${Math.round(h)}px;${fill ? `background-color:#${esc(fill)};` : ''}${line ? `border:1px solid #${esc(line)};` : ''}"><span class="st">${lines}</span></span>`;
  }

  return { EQ, parseCSV, SHAPES, PRST, KIND_FROM_PRST, shapeHtml, esc };
})();
if (typeof module !== 'undefined') module.exports = WordExtras;
