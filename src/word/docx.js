'use strict';
// Lecture et écriture des documents Word (.docx) <-> HTML de l'éditeur.
const DOCX = (() => {
  const { esc, kids, kid, all, attr, rattr, num } = OOXML;
  const HIGHLIGHT = { yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000' };
  const ALIGN_IN = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' };
  const LIST_IN = { decimal: 'decimal', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman' };
  const KIND_FROM_PRST = WordExtras.KIND_FROM_PRST;
  const DEFAULT_PAGE = { width: 210, height: 297, top: 25, right: 25, bottom: 25, left: 25 }; // mm
  const twipMm = (t) => Math.round((t / 1440) * 25.4 * 10) / 10;
  const mmTwip = (m) => Math.round((m / 25.4) * 1440);

  // ============ Lecture ============
  const isHex = (v) => /^[0-9a-f]{6}$/i.test(v || '');
  const onOff = (el) => (el ? !['0', 'false', 'off', 'none'].includes(attr(el, 'val') || '1') : undefined);

  function readRPr(rPr, theme) {
    const f = {};
    if (!rPr) return f;
    for (const c of rPr.children) {
      const v = attr(c, 'val');
      switch (c.localName) {
        case 'b': f.b = onOff(c); break;
        case 'i': f.i = onOff(c); break;
        case 'u': f.u = v !== 'none'; break;
        case 'strike': case 'dstrike': f.s = onOff(c); break;
        case 'caps': f.caps = onOff(c); break;
        case 'smallCaps': f.smallCaps = onOff(c); break;
        case 'vanish': f.hidden = onOff(c); break;
        case 'vertAlign': f.vert = v; break;
        case 'color': {
          const t = attr(c, 'themeColor');
          const map = { text1: 'dk1', text2: 'dk2', background1: 'lt1', background2: 'lt2', hyperlink: 'hlink' };
          if (isHex(v)) f.color = v;
          else if (t && theme[map[t] || t]) f.color = theme[map[t] || t];
          break;
        }
        case 'sz': f.size = num(v) / 2; break;
        case 'rFonts': { const n = attr(c, 'ascii') || attr(c, 'hAnsi'); if (n) f.font = n; break; }
        case 'highlight': if (HIGHLIGHT[v]) f.bg = HIGHLIGHT[v]; break;
        case 'shd': { const fill = attr(c, 'fill'); if (isHex(fill)) f.bg = fill; break; }
        case 'rStyle': f.rStyle = v; break;
        default:
      }
    }
    return f;
  }

  function readPPr(pPr) {
    const f = {};
    if (!pPr) return f;
    for (const c of pPr.children) {
      const v = attr(c, 'val');
      if (c.localName === 'jc') f.align = ALIGN_IN[v] || 'left';
      else if (c.localName === 'ind') {
        const l = attr(c, 'left') ?? attr(c, 'start');
        if (l !== null) f.left = num(l) / 20;
        const r = attr(c, 'right') ?? attr(c, 'end');
        if (r !== null) f.right = num(r) / 20;
        if (attr(c, 'firstLine') !== null) f.first = num(attr(c, 'firstLine')) / 20;
        if (attr(c, 'hanging') !== null) f.first = -num(attr(c, 'hanging')) / 20;
      } else if (c.localName === 'spacing') {
        if (attr(c, 'before') !== null) f.before = num(attr(c, 'before')) / 20;
        if (attr(c, 'after') !== null) f.after = num(attr(c, 'after')) / 20;
        if (attr(c, 'line') !== null && (attr(c, 'lineRule') || 'auto') === 'auto') f.line = Math.round((num(attr(c, 'line')) / 240) * 100) / 100;
      } else if (c.localName === 'numPr') {
        const id = attr(kid(c, 'numId'), 'val');
        if (id !== null) f.numId = id;
        f.ilvl = num(attr(kid(c, 'ilvl'), 'val'));
      } else if (c.localName === 'pageBreakBefore') f.breakBefore = onOff(c);
      else if (c.localName === 'shd') { const fill = attr(c, 'fill'); if (isHex(fill)) f.shade = fill; }
      else if (c.localName === 'outlineLvl') f.outline = num(v);
    }
    return f;
  }

  async function read(bytes) {
    const zip = await OOXML.load(bytes);
    const rootRels = await OOXML.rels(zip, 'x');
    const main = Object.values(rootRels).find((r) => r.type === 'officeDocument')?.target || 'word/document.xml';
    const doc = await OOXML.xml(zip, main);
    if (!doc || !kid(doc, 'body')) throw new Error('Ce fichier ne contient pas de document Word.');
    const rels = await OOXML.rels(zip, main);
    const partOf = (type) => Object.values(rels).find((r) => r.type === type)?.target;
    const theme = await OOXML.themeColors(zip, partOf('theme'));
    const stylesXml = partOf('styles') ? await OOXML.xml(zip, partOf('styles')) : null;
    const numberingXml = partOf('numbering') ? await OOXML.xml(zip, partOf('numbering')) : null;
    const warnings = new Set();

    // Styles et héritage (basedOn)
    const rawStyles = {};
    let defaultPara = null;
    for (const s of kids(stylesXml, 'style')) {
      const id = attr(s, 'styleId');
      rawStyles[id] = { name: (attr(kid(s, 'name'), 'val') || id).toLowerCase(), based: attr(kid(s, 'basedOn'), 'val'), p: readPPr(kid(s, 'pPr')), r: readRPr(kid(s, 'rPr'), theme) };
      if (attr(s, 'type') === 'paragraph' && attr(s, 'default') === '1') defaultPara = id;
    }
    const styleCache = {};
    function style(id, seen = new Set()) {
      if (!id || !rawStyles[id] || seen.has(id)) return { p: {}, r: {} };
      if (styleCache[id]) return styleCache[id];
      seen.add(id);
      const s = rawStyles[id];
      const parent = style(s.based, seen);
      styleCache[id] = { name: s.name, p: { ...parent.p, ...s.p }, r: { ...parent.r, ...s.r } };
      return styleCache[id];
    }
    const defR = readRPr(kid(stylesXml, 'docDefaults', 'rPrDefault', 'rPr'), theme);
    const defP = readPPr(kid(stylesXml, 'docDefaults', 'pPrDefault', 'pPr'));
    const baseR = { ...defR, ...style(defaultPara).r };
    const baseP = { ...defP, ...style(defaultPara).p };
    const base = { font: baseR.font || 'Calibri', size: baseR.size || 11, line: baseP.line || 1.15, after: baseP.after ?? 0 };

    // Listes
    const abstract = {};
    for (const a of kids(numberingXml, 'abstractNum')) {
      const levels = {};
      for (const l of kids(a, 'lvl')) levels[attr(l, 'ilvl')] = attr(kid(l, 'numFmt'), 'val') || 'bullet';
      abstract[attr(a, 'abstractNumId')] = levels;
    }
    const nums = {};
    for (const n of kids(numberingXml, 'num')) nums[attr(n, 'numId')] = abstract[attr(kid(n, 'abstractNumId'), 'val')] || {};

    const footnotes = {};
    const notesXml = partOf('footnotes') ? await OOXML.xml(zip, partOf('footnotes')) : null;
    const noteText = (n) => kids(n, 'p').map((p) => all(p, 't').map((t) => t.textContent).join('')).join('\n').trim();
    for (const n of kids(notesXml, 'footnote')) if (!attr(n, 'type')) footnotes['f' + attr(n, 'id')] = noteText(n);
    const endXml = partOf('endnotes') ? await OOXML.xml(zip, partOf('endnotes')) : null;
    for (const n of kids(endXml, 'endnote')) if (!attr(n, 'type')) footnotes['e' + attr(n, 'id')] = noteText(n);

    const comments = [];
    const commentsXml = partOf('comments') ? await OOXML.xml(zip, partOf('comments')) : null;
    for (const c of kids(commentsXml, 'comment')) comments.push({ id: attr(c, 'id'), author: attr(c, 'author') || '', date: attr(c, 'date') || '', text: noteText(c) });
    const ranged = new Set();
    const rev = (c) => `data-author="${esc(attr(c, 'author') || '')}" data-date="${esc(attr(c, 'date') || '')}"`;

    function css(f, ref) {
      const out = [];
      if (f.b !== undefined && f.b !== !!ref.b) out.push(`font-weight:${f.b ? 'bold' : 'normal'}`);
      if (f.i !== undefined && f.i !== !!ref.i) out.push(`font-style:${f.i ? 'italic' : 'normal'}`);
      const deco = [f.u && 'underline', f.s && 'line-through'].filter(Boolean).join(' ');
      if (deco) out.push(`text-decoration:${deco}`);
      if (f.color && f.color !== ref.color) out.push(`color:#${f.color}`);
      if (f.bg) out.push(`background-color:#${f.bg}`);
      if (f.size && f.size !== ref.size) out.push(`font-size:${f.size}pt`);
      if (f.font && f.font !== ref.font) out.push(`font-family:'${f.font.replace(/['";\\<>]/g, '')}'`);
      if (f.caps) out.push('text-transform:uppercase');
      if (f.smallCaps) out.push('font-variant:small-caps');
      return out.join(';');
    }

    async function drawing(el, partRels) {
      const wsp = all(el, 'wsp')[0];
      if (wsp) {
        const geom = attr(all(wsp, 'prstGeom')[0], 'prst') || 'rect';
        const solid = (parent) => {
          const c = kid(parent, 'solidFill')?.firstElementChild;
          if (!c) return '';
          const v = attr(c, 'val');
          return isHex(v) ? v.toUpperCase() : (theme[({ tx1: 'dk1', tx2: 'dk2', bg1: 'lt1', bg2: 'lt2' })[v] || v] || '');
        };
        const spPr = kid(wsp, 'spPr');
        const ext = all(el, 'extent')[0];
        const txt = all(wsp, 'txbxContent')[0];
        const text = txt ? all(txt, 'p').map((p) => all(p, 't').map((t) => t.textContent).join('')).join('\n').trim() : '';
        const fill = solid(spPr);
        const line = solid(kid(spPr, 'ln')) || (kid(spPr, 'ln', 'noFill') ? '' : '666666');
        if (all(el, 'anchor').length) warnings.add('la position des formes flottantes');
        const kind = KIND_FROM_PRST[geom] || 'rect';
        return WordExtras.shapeHtml({ kind: kind === 'rect' && text && !fill ? 'textbox' : kind, fill, line: kind === 'rect' && text && !fill && !kid(spPr, 'ln', 'solidFill') ? '' : line, text, w: ext ? num(attr(ext, 'cx')) / 9525 : 180, h: ext ? num(attr(ext, 'cy')) / 9525 : 90 });
      }
      const blip = all(el, 'blip')[0] || all(el, 'imagedata')[0];
      const id = blip && (rattr(blip, 'embed') || rattr(blip, 'id'));
      const rel = id && partRels[id];
      if (!rel) {
        if (all(el, 'txbxContent').length) return null;
        warnings.add(all(el, 'chart').length ? 'les graphiques' : 'les formes et SmartArt');
        return '';
      }
      const src = rel.external ? null : await OOXML.dataURL(zip, rel.target);
      if (!src) { warnings.add('certaines images (format non pris en charge, ex. EMF)'); return ''; }
      const ext = all(el, 'extent')[0];
      const w = ext ? Math.round(num(attr(ext, 'cx')) / 9525) : 0;
      const h = ext ? Math.round(num(attr(ext, 'cy')) / 9525) : 0;
      if (all(el, 'anchor').length) warnings.add('la position des images flottantes');
      const alt = attr(all(el, 'docPr')[0], 'descr') || '';
      return `<img src="${src}"${w ? ` width="${w}" height="${h}"` : ''} alt="${esc(alt)}">`;
    }

    // Contenu d'un paragraphe -> liste de morceaux HTML ; \f marque un saut de page
    async function inline(el, ref, partRels, chunks) {
      for (const c of el.children) {
        const tag = c.localName;
        if (tag === 'r') await run(c, ref, partRels, chunks);
        else if (tag === 'hyperlink') {
          const rel = partRels[rattr(c, 'id')];
          const anchor = attr(c, 'anchor');
          const href = rel ? rel.target : anchor ? '#' + anchor : '';
          const inner = [''];
          await inline(c, ref, partRels, inner);
          const safe = /^(https?:|mailto:|#)/i.test(href);
          chunks[chunks.length - 1] += safe ? `<a href="${esc(href)}">${inner.join('')}</a>` : inner.join('');
        } else if (['del', 'moveFrom', 'ins', 'moveTo'].includes(tag)) {
          const inner = [''];
          await inline(c, ref, partRels, inner);
          const t = tag === 'del' || tag === 'moveFrom' ? 'del' : 'ins';
          chunks[chunks.length - 1] += `<${t} class="tc" ${rev(c)}>${inner.join('')}</${t}>`;
        } else if (tag === 'commentRangeStart') { ranged.add(attr(c, 'id')); chunks[chunks.length - 1] += `<span class="cmt-s" data-cid="${esc(attr(c, 'id'))}"></span>`; }
        else if (tag === 'commentRangeEnd') chunks[chunks.length - 1] += `<span class="cmt-e" data-cid="${esc(attr(c, 'id'))}"></span>`;
        else if (tag === 'fldSimple' && /MERGEFIELD/i.test(attr(c, 'instr') || '')) {
          const name = /MERGEFIELD\s+"?([^"\s\\]+)/i.exec(attr(c, 'instr'))[1];
          chunks[chunks.length - 1] += `<span class="mf" data-field="${esc(name)}">«${esc(name)}»</span>`;
        } else if (['smartTag', 'fldSimple', 'sdt', 'sdtContent', 'customXml'].includes(tag)) await inline(c, ref, partRels, chunks);
        else if (tag === 'oMath' || tag === 'oMathPara') {
          const src = WordExtras.EQ.fromOmml(c);
          chunks[chunks.length - 1] += `<span class="eq" data-eq="${esc(src)}" contenteditable="false">${WordExtras.EQ.html(WordExtras.EQ.parse(src))}</span>`;
        }
      }
    }

    async function run(r, ref, partRels, chunks) {
      const direct = readRPr(kid(r, 'rPr'), theme);
      const f = { ...ref, ...(direct.rStyle ? style(direct.rStyle).r : {}), ...direct };
      if (f.hidden) return;
      let html = '';
      const flush = () => {
        if (!html) return;
        const s = css(f, ref.tagRef);
        let out = html;
        if (f.vert === 'superscript') out = `<sup>${out}</sup>`;
        if (f.vert === 'subscript') out = `<sub>${out}</sub>`;
        chunks[chunks.length - 1] += s ? `<span style="${s}">${out}</span>` : out;
        html = '';
      };
      const handle = async (c) => {
        switch (c.localName) {
          case 't': case 'delText': html += esc(c.textContent).replace(/ {2}/g, '  '); break;
          case 'tab': html += '<span class="tab">\t</span>'; break;
          case 'br': if (attr(c, 'type') === 'page') { flush(); chunks.push(''); } else html += '<br>'; break;
          case 'cr': html += '<br>'; break;
          case 'noBreakHyphen': html += '‑'; break;
          case 'sym': html += String.fromCharCode(parseInt(attr(c, 'char'), 16) || 63); break;
          case 'footnoteReference': case 'endnoteReference': {
            const note = footnotes[(c.localName === 'footnoteReference' ? 'f' : 'e') + attr(c, 'id')];
            if (note !== undefined) { flush(); chunks[chunks.length - 1] += `<sup class="fn" data-note="${esc(note)}" contenteditable="false"></sup>`; }
            break;
          }
          case 'commentReference': {
            const id = attr(c, 'id');
            if (!ranged.has(id)) { flush(); chunks[chunks.length - 1] += `<span class="cmt-s" data-cid="${esc(id)}"></span><span class="cmt-e" data-cid="${esc(id)}"></span>`; ranged.add(id); }
            break;
          }
          case 'drawing': case 'pict': case 'object': {
            const img = await drawing(c, partRels);
            if (img === null) {
              warnings.add('les zones de texte (texte repris dans le paragraphe)');
              html += esc(all(all(c, 'txbxContent')[0], 't').map((t) => t.textContent).join(' '));
            } else html += img;
            break;
          }
          case 'AlternateContent': {
            const alt = kid(c, 'Choice') || kid(c, 'Fallback');
            for (const x of kids(alt)) await handle(x);
            break;
          }
          default:
        }
      };
      for (const c of r.children) await handle(c);
      flush();
    }

    function tagFor(styleName, outline) {
      const m = /^(?:heading|titre) ([1-6])$/.exec(styleName || '');
      if (m) return { tag: 'h' + m[1] };
      if (styleName === 'title' || styleName === 'titre') return { tag: 'p', cls: 'title' };
      if (styleName === 'subtitle' || styleName === 'sous-titre') return { tag: 'p', cls: 'subtitle' };
      if (/quote|citation/.test(styleName || '')) return { tag: 'blockquote' };
      if (outline !== undefined && outline < 6) return { tag: 'h' + (outline + 1) };
      return { tag: 'p' };
    }

    async function paragraph(p, partRels) {
      const pPr = kid(p, 'pPr');
      const direct = readPPr(pPr);
      const sid = attr(kid(pPr, 'pStyle'), 'val') || defaultPara;
      const st = style(sid);
      const pf = { ...defP, ...st.p, ...direct };
      const t = tagFor(st.name, pf.outline);
      // « tagRef » : ce que l'éditeur affiche déjà par défaut, pour ne pas le répéter en ligne
      const tagRef = t.tag === 'p' && !t.cls ? { font: base.font, size: base.size } : {};
      const ref = { ...defR, ...st.r, tagRef };
      const chunks = [''];
      await inline(p, ref, partRels, chunks);
      const styles = [];
      if (pf.align && pf.align !== 'left') styles.push(`text-align:${pf.align}`);
      const isList = pf.numId && pf.numId !== '0';
      if (!isList && pf.left) styles.push(`margin-left:${pf.left}pt`);
      if (!isList && pf.right) styles.push(`margin-right:${pf.right}pt`);
      if (!isList && pf.first) styles.push(`text-indent:${pf.first}pt`);
      if (pf.before !== undefined && t.tag === 'p' && !t.cls) styles.push(`margin-top:${pf.before}pt`);
      if (pf.after !== undefined && pf.after !== base.after && t.tag === 'p' && !t.cls) styles.push(`margin-bottom:${pf.after}pt`);
      if (pf.line && pf.line !== base.line) styles.push(`line-height:${pf.line}`);
      if (pf.shade) styles.push(`background-color:#${pf.shade}`);
      // Mise en forme du paragraphe vide (sa taille compte pour la mise en page)
      if (t.tag.startsWith('h') || t.cls) {
        const s = css(st.r, {});
        if (s) styles.push(s);
      }
      return { t, styles: styles.join(';'), chunks, list: isList ? { id: pf.numId, level: pf.ilvl || 0 } : null, breakBefore: pf.breakBefore };
    }

    async function table(tbl, partRels) {
      const rows = [];
      const open = {}; // colonne -> cellule en cours de fusion verticale
      for (const tr of kids(tbl, 'tr')) {
        const cells = [];
        let col = num(attr(kid(tr, 'trPr', 'gridBefore'), 'val'));
        for (const tc of kids(tr, 'tc')) {
          const pr = kid(tc, 'tcPr');
          const span = num(attr(kid(pr, 'gridSpan'), 'val'), 1);
          const vm = kid(pr, 'vMerge');
          if (vm && attr(vm, 'val') !== 'restart' && open[col]) open[col].rowspan++;
          else {
            const cell = { colspan: span, rowspan: 1, html: await blocks(tc, partRels), fill: attr(kid(pr, 'shd'), 'fill') };
            open[col] = vm ? cell : null;
            cells.push(cell);
          }
          col += span;
        }
        rows.push(cells);
      }
      const widths = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => num(attr(g, 'w')) / 20);
      const cg = widths.length && widths.every((w) => w > 0) ? `<colgroup>${widths.map((w) => `<col style="width:${w}pt">`).join('')}</colgroup>` : '';
      return `<table>${cg}<tbody>${rows.map((r) => `<tr>${r.map((c) => `<td${c.colspan > 1 ? ` colspan="${c.colspan}"` : ''}${c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : ''}${isHex(c.fill) ? ` style="background-color:#${c.fill}"` : ''}>${c.html || '<p><br></p>'}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    }

    async function blocks(container, partRels) {
      let out = '';
      const stack = []; // listes ouvertes : {tag, level}
      const closeTo = (n) => { while (stack.length > n) out += `</li></${stack.pop().tag}>`; };
      const elements = [];
      const collect = (el) => {
        for (const c of el.children) {
          if (c.localName === 'p' || c.localName === 'tbl') elements.push(c);
          else if (['sdt', 'sdtContent', 'customXml', 'ins'].includes(c.localName)) collect(c);
        }
      };
      collect(container);
      for (const el of elements) {
        if (el.localName === 'tbl') { closeTo(0); out += await table(el, partRels); continue; }
        const p = await paragraph(el, partRels);
        if (p.breakBefore) { closeTo(0); out += PAGEBREAK; }
        if (p.list) {
          const level = Math.min(p.list.level, 8);
          const fmt = nums[p.list.id]?.[level] || 'bullet';
          const tag = LIST_IN[fmt] ? 'ol' : 'ul';
          const listStyle = tag === 'ol' ? ` style="list-style-type:${LIST_IN[fmt]}"` : '';
          closeTo(level + 1);
          if (stack.length === level + 1 && stack[level].tag !== tag) closeTo(level);
          if (stack.length === level + 1) out += '</li><li';
          else {
            while (stack.length < level + 1) {
              out += `<${tag}${listStyle}>`;
              stack.push({ tag });
              if (stack.length < level + 1) out += '<li>';
            }
            out += '<li';
          }
          out += `${p.styles ? ` style="${p.styles}"` : ''}>${p.chunks.join('<br>') || '<br>'}`;
          continue;
        }
        closeTo(0);
        p.chunks.forEach((chunk, i) => {
          if (i > 0) out += PAGEBREAK;
          // Un paragraphe qui ne contient qu'un saut de page ne doit pas ajouter de ligne vide
          if (!chunk && p.chunks.length > 1) return;
          out += `<${p.t.tag}${p.t.cls ? ` class="${p.t.cls}"` : ''}${p.styles ? ` style="${p.styles}"` : ''}>${chunk || '<br>'}</${p.t.tag}>`;
        });
      }
      closeTo(0);
      return out;
    }

    const body = kid(doc, 'body');
    const html = await blocks(body, rels);

    const sect = kid(body, 'sectPr');
    const page = { ...DEFAULT_PAGE };
    const sz = kid(sect, 'pgSz');
    if (sz) { page.width = twipMm(num(attr(sz, 'w'), 11906)); page.height = twipMm(num(attr(sz, 'h'), 16838)); }
    const mar = kid(sect, 'pgMar');
    if (mar) for (const k of ['top', 'right', 'bottom', 'left']) page[k] = Math.max(0, twipMm(num(attr(mar, k), 1440)));
    const columns = Math.max(1, Math.min(6, num(attr(kid(sect, 'cols'), 'num'), 1)));
    if (all(body, 'sectPr').length > 1) warnings.add('les sections multiples (une seule mise en page est gardée)');

    let header = '', footer = '', pageNumbers = false;
    for (const [kind, refName] of [['header', 'headerReference'], ['footer', 'footerReference']]) {
      const refs = kids(sect, refName);
      const refEl = refs.find((r) => attr(r, 'type') === 'default') || refs[0];
      const rel = refEl && rels[rattr(refEl, 'id')];
      const part = rel && (await OOXML.xml(zip, rel.target));
      if (!part) continue;
      const instr = all(part, 'instrText').map((t) => t.textContent).join(' ') + all(part, 'fldSimple').map((f) => attr(f, 'instr')).join(' ');
      const hasPage = /\bPAGE\b/.test(instr);
      if (hasPage) pageNumbers = true;
      let textValue = all(part, 'p').map((p) => all(p, 't').map((t) => t.textContent).join('')).filter(Boolean).join(' ').trim();
      if (hasPage && /^(page)?[\s\d/\-–]*(sur|de|of)?[\s\d]*$/i.test(textValue)) textValue = '';
      if (kind === 'header') header = textValue; else footer = textValue;
      if (all(part, 'blip').length) warnings.add('les images d’en-tête et de pied de page');
    }
    return { html: html || '<p><br></p>', page, header, footer, pageNumbers, base, columns, comments, warnings: [...warnings] };
  }

  const PAGEBREAK = '<div class="pagebreak" contenteditable="false">Saut de page</div>';

  // ============ Écriture ============
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
  const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'UL', 'OL', 'LI', 'TABLE', 'PRE', 'HR', 'SECTION', 'ARTICLE', 'FIGURE', 'NAV']);
  const FONT_SIZES = { 1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36 };

  const toPt = (v) => {
    const m = /^(-?[\d.]+)(pt|px|em|cm|mm|in)?$/.exec(String(v || '').trim());
    if (!m) return null;
    return +m[1] * ({ pt: 1, px: 0.75, em: 11, cm: 28.35, mm: 2.835, in: 72 }[m[2] || 'px']);
  };

  function inlineFmt(el, f) {
    const g = { ...f };
    const tag = el.tagName;
    if (tag === 'B' || tag === 'STRONG') g.b = true;
    if (tag === 'I' || tag === 'EM') g.i = true;
    if (tag === 'U') g.u = true;
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') g.s = true;
    if (tag === 'SUP') g.vert = 'superscript';
    if (tag === 'SUB') g.vert = 'subscript';
    if (tag === 'CODE') g.font = 'Consolas';
    if (tag === 'FONT') {
      if (el.getAttribute('color')) g.color = OOXML.hexOf(el.getAttribute('color'));
      if (el.getAttribute('face')) g.font = el.getAttribute('face').split(',')[0].replace(/['"]/g, '');
      if (FONT_SIZES[el.getAttribute('size')]) g.size = FONT_SIZES[el.getAttribute('size')];
    }
    const s = el.style;
    if (s.fontWeight) g.b = s.fontWeight === 'bold' || +s.fontWeight >= 600;
    if (s.fontStyle) g.i = s.fontStyle === 'italic';
    const deco = s.textDecorationLine || s.textDecoration;
    if (deco) { if (deco.includes('underline')) g.u = true; if (deco.includes('line-through')) g.s = true; }
    if (s.color) g.color = OOXML.hexOf(s.color) || g.color;
    if (s.backgroundColor && !BLOCK.has(tag)) g.bg = OOXML.hexOf(s.backgroundColor);
    if (s.fontSize && toPt(s.fontSize)) g.size = toPt(s.fontSize);
    if (s.fontFamily) g.font = s.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
    if (s.verticalAlign === 'super') g.vert = 'superscript';
    if (s.verticalAlign === 'sub') g.vert = 'subscript';
    if (s.textTransform === 'uppercase') g.caps = true;
    if (s.fontVariant === 'small-caps') g.smallCaps = true;
    return g;
  }

  function rPrXml(f) {
    let x = '';
    if (f.link) x += '<w:rStyle w:val="Hyperlink"/>';
    if (f.font) x += `<w:rFonts w:ascii="${esc(f.font)}" w:hAnsi="${esc(f.font)}" w:cs="${esc(f.font)}"/>`;
    if (f.b !== undefined) x += f.b ? '<w:b/>' : '<w:b w:val="0"/>';
    if (f.i !== undefined) x += f.i ? '<w:i/>' : '<w:i w:val="0"/>';
    if (f.caps) x += '<w:caps/>';
    if (f.smallCaps) x += '<w:smallCaps/>';
    if (f.s) x += '<w:strike/>';
    if (f.color) x += `<w:color w:val="${f.color}"/>`;
    if (f.size) x += `<w:sz w:val="${Math.round(f.size * 2)}"/><w:szCs w:val="${Math.round(f.size * 2)}"/>`;
    if (f.u) x += '<w:u w:val="single"/>';
    if (f.bg) x += `<w:shd w:val="clear" w:color="auto" w:fill="${f.bg}"/>`;
    if (f.vert) x += `<w:vertAlign w:val="${f.vert}"/>`;
    return x ? `<w:rPr>${x}</w:rPr>` : '';
  }

  async function write(model) {
    const { root, page = DEFAULT_PAGE, header = '', footer = '', pageNumbers = false, base = { font: 'Calibri', size: 11, line: 1.15, after: 8 }, title = 'Document', columns = 1, comments = [] } = model;
    const commentById = new Map(comments.map((c) => [String(c.id), c]));
    const usedComments = [], footnotesOut = [];
    let revId = 1000, shapeId = 500;
    const isoNow = () => new Date().toISOString().slice(0, 19) + 'Z';
    const commentWid = (cid) => {
      const c = commentById.get(String(cid));
      if (!c) return null;
      let i = usedComments.indexOf(c);
      if (i < 0) { usedComments.push(c); i = usedComments.length - 1; }
      return i;
    };
    const zip = new JSZip();
    const rels = [{ id: 'rIdStyles', type: 'styles', target: 'styles.xml' }, { id: 'rIdNum', type: 'numbering', target: 'numbering.xml' }];
    let relId = 0, imageId = 0;
    const lists = []; // une définition par liste de premier niveau (numérotation indépendante)
    const bookmarks = new Map();
    const contentWidth = mmTwip(page.width - page.left - page.right);

    function imageXml(img) {
      const data = OOXML.parseDataURL(img.getAttribute('src'));
      if (!data) return '';
      const n = ++imageId;
      zip.file(`word/media/image${n}.${data.ext}`, data.base64, { base64: true });
      rels.push({ id: `rIdImg${n}`, type: 'image', target: `media/image${n}.${data.ext}` });
      let w = parseFloat(img.getAttribute('width')) || img.width || img.naturalWidth || 300;
      let ht = parseFloat(img.getAttribute('height')) || (img.naturalWidth ? (w * img.naturalHeight) / img.naturalWidth : img.height) || 200;
      const styled = toPt(img.style.width);
      if (styled) { const px = styled / 0.75; ht *= px / w; w = px; }
      const maxPx = contentWidth / 15;
      if (w > maxPx) { ht *= maxPx / w; w = maxPx; }
      const cx = Math.round(w * 9525), cy = Math.round(ht * 9525);
      return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Image ${n}" descr="${esc(img.alt || '')}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${n}" name="Image ${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg${n}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    }

    function shapeXml(node) {
      const w = parseFloat(node.style.width) || 180, h = parseFloat(node.style.height) || 90;
      const cx = Math.round(w * 9525), cy = Math.round(h * 9525);
      const n = ++shapeId;
      const prst = WordExtras.PRST[node.dataset.kind] || 'rect';
      const fill = OOXML.hexOf('#' + (node.dataset.fill || '')) || null;
      const line = OOXML.hexOf('#' + (node.dataset.line || '')) || null;
      const paras = String(node.dataset.text || '').split('\n').map((l) => `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${textRun(l, {}, true)}</w:p>`).join('');
      return `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Forme ${n}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>'}<a:ln w="9525">${line ? `<a:solidFill><a:srgbClr val="${line}"/></a:solidFill>` : '<a:noFill/>'}</a:ln></wps:spPr><wps:txbx><w:txbxContent>${paras || '<w:p/>'}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:t></w:t></mc:Fallback></mc:AlternateContent></w:r>`;
    }

    function textRun(textValue, f, pre) {
      const value = pre ? textValue : textValue.replace(/[ \n\r]+/g, ' ');
      if (!value) return '';
      const tt = f.del ? 'w:delText' : 'w:t';
      const parts = value.split(/(\t|\n)/).map((s) => (s === '\t' ? '<w:tab/>' : s === '\n' ? '<w:br/>' : s ? `<${tt} xml:space="preserve">${esc(s)}</${tt}>` : ''));
      return `<w:r>${rPrXml(f)}${parts.join('')}</w:r>`;
    }

    function inlineXml(node, f, pre) {
      if (node.nodeType === 3) return textRun(node.nodeValue, f, pre);
      if (node.nodeType !== 1) return '';
      if (node.tagName === 'BR') {
        // Le dernier <br> d'un bloc ne sert qu'à le rendre cliquable
        return !node.nextSibling && (BLOCK.has(node.parentNode.tagName) || /^T[DH]$/.test(node.parentNode.tagName)) ? '' : '<w:r><w:br/></w:r>';
      }
      if (node.tagName === 'IMG') return imageXml(node);
      const cl = node.classList;
      if (cl.contains('cmt-s') || cl.contains('cmt-e')) {
        const id = commentWid(node.dataset.cid);
        if (id === null) return '';
        return cl.contains('cmt-s') ? `<w:commentRangeStart w:id="${id}"/>` : `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
      }
      if (cl.contains('fn')) {
        footnotesOut.push(node.dataset.note || '');
        return `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${footnotesOut.length}"/></w:r>`;
      }
      if ((node.tagName === 'INS' || node.tagName === 'DEL') && cl.contains('tc')) {
        const t = node.tagName.toLowerCase();
        const g = { ...f, del: t === 'del' };
        const inner = Array.from(node.childNodes).map((c) => inlineXml(c, g, pre)).join('');
        return inner ? `<w:${t} w:id="${++revId}" w:author="${esc(node.dataset.author || 'Auteur')}" w:date="${esc(/^\d{4}-/.test(node.dataset.date || '') ? node.dataset.date : isoNow())}">${inner}</w:${t}>` : '';
      }
      if (cl.contains('eq')) return `<m:oMath>${WordExtras.EQ.omml(WordExtras.EQ.parse(node.dataset.eq))}</m:oMath>`;
      if (cl.contains('mf')) { const n = esc(node.dataset.field || ''); return `<w:fldSimple w:instr=" MERGEFIELD ${n} "><w:r><w:t>«${n}»</w:t></w:r></w:fldSimple>`; }
      if (cl.contains('shape')) return shapeXml(node);
      if (node.classList.contains('tab')) return `<w:r>${rPrXml(inlineFmt(node, f))}<w:tab/></w:r>`;
      const g = inlineFmt(node, f);
      const content = () => Array.from(node.childNodes).map((c) => inlineXml(c, g, pre)).join('');
      if (node.tagName === 'A') {
        const href = node.getAttribute('href') || '';
        g.link = true;
        if (href.startsWith('#')) return `<w:hyperlink w:anchor="${esc(href.slice(1))}">${content()}</w:hyperlink>`;
        if (/^(https?:|mailto:)/i.test(href)) {
          const id = `rIdLink${++relId}`;
          rels.push({ id, type: 'hyperlink', target: href, external: true });
          return `<w:hyperlink r:id="${id}">${content()}</w:hyperlink>`;
        }
        g.link = false;
      }
      return content();
    }

    function pPrXml(el, { styleId, list, breakBefore }) {
      let x = '';
      const s = el ? el.style : {};
      if (styleId) x += `<w:pStyle w:val="${styleId}"/>`;
      if (breakBefore) x += '<w:pageBreakBefore/>';
      if (list) x += `<w:numPr><w:ilvl w:val="${list.level}"/><w:numId w:val="${list.numId}"/></w:numPr>`;
      const shd = s.backgroundColor && OOXML.hexOf(s.backgroundColor);
      if (shd) x += `<w:shd w:val="clear" w:color="auto" w:fill="${shd}"/>`;
      const sp = [];
      if (toPt(s.marginTop) !== null) sp.push(`w:before="${Math.round(toPt(s.marginTop) * 20)}"`);
      if (toPt(s.marginBottom) !== null) sp.push(`w:after="${Math.round(toPt(s.marginBottom) * 20)}"`);
      if (s.lineHeight && /^[\d.]+$/.test(s.lineHeight)) sp.push(`w:line="${Math.round(+s.lineHeight * 240)}" w:lineRule="auto"`);
      if (sp.length) x += `<w:spacing ${sp.join(' ')}/>`;
      const ind = [];
      if (!list && toPt(s.marginLeft)) ind.push(`w:left="${Math.round(toPt(s.marginLeft) * 20)}"`);
      if (!list && toPt(s.marginRight)) ind.push(`w:right="${Math.round(toPt(s.marginRight) * 20)}"`);
      const first = toPt(s.textIndent);
      if (first) ind.push(first > 0 ? `w:firstLine="${Math.round(first * 20)}"` : `w:hanging="${Math.round(-first * 20)}"`);
      if (ind.length) x += `<w:ind ${ind.join(' ')}/>`;
      const al = (s.textAlign || el?.getAttribute('align') || '').toLowerCase();
      const jc = { center: 'center', right: 'right', justify: 'both', left: 'left' }[al];
      if (jc) x += `<w:jc w:val="${jc}"/>`;
      return x ? `<w:pPr>${x}</w:pPr>` : '';
    }

    const state = { breakBefore: false };
    function paraXml(el, nodes, opts = {}) {
      const tag = el?.tagName || 'P';
      let styleId = null;
      if (/^H[1-6]$/.test(tag)) styleId = 'Heading' + tag[1];
      else if (el?.classList.contains('title')) styleId = 'Title';
      else if (el?.classList.contains('subtitle')) styleId = 'Subtitle';
      else if (tag === 'BLOCKQUOTE' || opts.quote) styleId = 'Quote';
      else if (opts.list) styleId = 'ListParagraph';
      // La mise en forme posée sur le bloc lui-même s'applique à tout son texte
      let f = {};
      if (el) {
        const own = inlineFmt(el, {});
        delete own.bg;
        f = own;
      }
      if (tag === 'TH') f.b = true;
      if (tag === 'PRE') f.font = 'Consolas';
      let content = nodes.map((n) => inlineXml(n, f, tag === 'PRE')).join('');
      if (el?.id) {
        const id = bookmarks.size;
        bookmarks.set(el.id, id);
        content = `<w:bookmarkStart w:id="${id}" w:name="${esc(el.id)}"/>${content}<w:bookmarkEnd w:id="${id}"/>`;
      }
      const breakBefore = state.breakBefore;
      state.breakBefore = false;
      return `<w:p>${pPrXml(el, { styleId, list: opts.list, breakBefore })}${content}</w:p>`;
    }

    function listXml(el, level, numId) {
      if (numId === undefined) {
        lists.push({ levels: [] });
        numId = lists.length;
      }
      const def = lists[numId - 1];
      if (!def.levels[level]) {
        const ordered = el.tagName === 'OL';
        const type = el.style.listStyleType;
        const fmt = ordered ? Object.keys(LIST_IN).find((k) => LIST_IN[k] === type) || 'decimal' : 'bullet';
        def.levels[level] = fmt;
      }
      let out = '';
      for (const li of el.children) {
        if (li.tagName === 'UL' || li.tagName === 'OL') { out += listXml(li, Math.min(level + 1, 8), numId); continue; }
        let pending = [];
        let numbered = false;
        const flush = () => {
          if (!pending.length) return;
          out += paraXml(li, pending, { list: numbered ? null : { level, numId } });
          numbered = true;
          pending = [];
        };
        for (const c of li.childNodes) {
          if (c.tagName === 'UL' || c.tagName === 'OL') { flush(); out += listXml(c, Math.min(level + 1, 8), numId); }
          else if (c.tagName && BLOCK.has(c.tagName)) { flush(); pending = Array.from(c.childNodes); flush(); }
          else if (c.nodeType === 1 || c.nodeValue.trim()) pending.push(c);
        }
        flush();
      }
      return out;
    }

    function tableXml(el) {
      const rows = Array.from(el.rows);
      const grid = [];
      rows.forEach((tr, r) => {
        grid[r] = grid[r] || [];
        let c = 0;
        for (const cell of tr.cells) {
          while (grid[r][c]) c++;
          for (let i = 0; i < cell.rowSpan; i++) {
            grid[r + i] = grid[r + i] || [];
            for (let j = 0; j < cell.colSpan; j++) grid[r + i][c + j] = { cell, first: i === 0, head: j === 0 };
          }
          c += cell.colSpan;
        }
      });
      const cols = Math.max(1, ...grid.map((r) => r.length));
      const declared = Array.from(el.querySelectorAll(':scope > colgroup > col')).map((c) => toPt(c.style.width));
      const widths = declared.length === cols && declared.every(Boolean) ? declared.map((w) => Math.round(w * 20)) : Array(cols).fill(Math.floor(contentWidth / cols));
      let out = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' + widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('') + '</w:tblGrid>';
      for (let r = 0; r < rows.length; r++) {
        out += '<w:tr>';
        for (let c = 0; c < cols; c++) {
          const slot = grid[r][c];
          if (!slot) { out += '<w:tc><w:p/></w:tc>'; continue; }
          if (!slot.head) continue;
          const { cell, first } = slot;
          const width = widths.slice(c, c + cell.colSpan).reduce((a, b) => a + b, 0);
          let pr = `<w:tcW w:w="${width}" w:type="dxa"/>`;
          if (cell.colSpan > 1) pr += `<w:gridSpan w:val="${cell.colSpan}"/>`;
          if (cell.rowSpan > 1) pr += first ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
          const fill = cell.style.backgroundColor && OOXML.hexOf(cell.style.backgroundColor);
          if (fill) pr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
          let inner = first ? blocksXml(cell, {}) : '';
          if (!inner.endsWith('</w:p>')) inner += '<w:p/>'; // exigé par Word
          out += `<w:tc><w:tcPr>${pr}</w:tcPr>${inner}</w:tc>`;
        }
        out += '</w:tr>';
      }
      return out + '</w:tbl>';
    }

    function blocksXml(container, opts) {
      let out = '';
      let loose = [];
      const flush = () => {
        if (loose.some((n) => n.nodeType === 1 || n.nodeValue.trim())) {
          out += paraXml(container.tagName === 'TD' || container.tagName === 'TH' ? container : null, loose, opts);
        }
        loose = [];
      };
      for (const n of container.childNodes) {
        const tag = n.tagName;
        const isBlock = tag && (BLOCK.has(tag) || n.classList.contains('pagebreak'));
        if (!isBlock) { if (n.nodeType === 1 || n.nodeType === 3) loose.push(n); continue; }
        flush();
        if (n.classList.contains('pagebreak')) {
          if (state.breakBefore) out += '<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>';
          state.breakBefore = true;
        } else if (tag === 'UL' || tag === 'OL') out += listXml(n, 0);
        else if (tag === 'TABLE') out += tableXml(n);
        else if (tag === 'HR') out += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="999999"/></w:pBdr></w:pPr></w:p>';
        else if (Array.from(n.children).some((c) => BLOCK.has(c.tagName))) out += blocksXml(n, { quote: tag === 'BLOCKQUOTE' || opts.quote });
        else out += paraXml(n, Array.from(n.childNodes), opts);
      }
      flush();
      return out;
    }

    let bodyXml = blocksXml(root, {});
    if (state.breakBefore) bodyXml += '<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>';
    if (!bodyXml || bodyXml.endsWith('</w:tbl>')) bodyXml += '<w:p/>';

    function writeNotes() {
      if (usedComments.length) {
        zip.file('word/comments.xml', `${OOXML.HEAD}<w:comments ${W}>${usedComments.map((c, i) => `<w:comment w:id="${i}" w:author="${esc(c.author || 'Auteur')}" w:date="${esc(/^\d{4}-/.test(c.date || '') ? c.date : isoNow())}" w:initials="${esc((c.author || 'A').split(/\s+/).map((x) => x[0]).join('').slice(0, 3).toUpperCase())}">${String(c.text || '').split('\n').map((l, k) => `<w:p>${k ? '' : '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'}${textRun(l, {}, true)}</w:p>`).join('')}</w:comment>`).join('')}</w:comments>`);
        rels.push({ id: 'rIdComments', type: 'comments', target: 'comments.xml' });
        overrides.push(['word/comments.xml', 'wordprocessingml.comments']);
      }
      if (footnotesOut.length) {
        const sep = (id, type, inner) => `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r>${inner}</w:r></w:p></w:footnote>`;
        zip.file('word/footnotes.xml', `${OOXML.HEAD}<w:footnotes ${W}>${sep(-1, 'separator', '<w:separator/>')}${sep(0, 'continuationSeparator', '<w:continuationSeparator/>')}${footnotesOut.map((t, i) => `<w:footnote w:id="${i + 1}">${String(t).split('\n').map((l, k) => `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>${k ? '' : '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'}${textRun((k ? '' : ' ') + l, {}, true)}</w:p>`).join('')}</w:footnote>`).join('')}</w:footnotes>`);
        zip.file('word/settings.xml', `${OOXML.HEAD}<w:settings ${W}><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr></w:settings>`);
        rels.push({ id: 'rIdFootnotes', type: 'footnotes', target: 'footnotes.xml' }, { id: 'rIdSettings', type: 'settings', target: 'settings.xml' });
        overrides.push(['word/footnotes.xml', 'wordprocessingml.footnotes'], ['word/settings.xml', 'wordprocessingml.settings']);
      }
    }

    const overrides = [['word/document.xml', 'wordprocessingml.document.main'], ['word/styles.xml', 'wordprocessingml.styles'], ['word/numbering.xml', 'wordprocessingml.numbering']];
    let refs = '';
    if (header) {
      zip.file('word/header1.xml', `${OOXML.HEAD}<w:hdr ${W}><w:p><w:pPr><w:jc w:val="center"/></w:pPr>${textRun(header, {}, true)}</w:p></w:hdr>`);
      rels.push({ id: 'rIdHeader', type: 'header', target: 'header1.xml' });
      overrides.push(['word/header1.xml', 'wordprocessingml.header']);
      refs += '<w:headerReference w:type="default" r:id="rIdHeader"/>';
    }
    if (footer || pageNumbers) {
      const pn = pageNumbers ? '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>' : '';
      const ft = footer ? `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${textRun(footer, {}, true)}</w:p>` : '';
      zip.file('word/footer1.xml', `${OOXML.HEAD}<w:ftr ${W}>${ft}${pn}</w:ftr>`);
      rels.push({ id: 'rIdFooter', type: 'footer', target: 'footer1.xml' });
      overrides.push(['word/footer1.xml', 'wordprocessingml.footer']);
      refs += '<w:footerReference w:type="default" r:id="rIdFooter"/>';
    }

    const landscape = page.width > page.height ? ' w:orient="landscape"' : '';
    zip.file('word/document.xml', `${OOXML.HEAD}<w:document ${W}><w:body>${bodyXml}<w:sectPr>${refs}<w:pgSz w:w="${mmTwip(page.width)}" w:h="${mmTwip(page.height)}"${landscape}/><w:pgMar w:top="${mmTwip(page.top)}" w:right="${mmTwip(page.right)}" w:bottom="${mmTwip(page.bottom)}" w:left="${mmTwip(page.left)}" w:header="708" w:footer="708" w:gutter="0"/>${columns > 1 ? `<w:cols w:num="${columns}" w:space="708"/>` : ''}</w:sectPr></w:body></w:document>`);
    writeNotes();

    const pStyle = (id, name, rpr, ppr = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`;
    const heading = (n, size, color) => pStyle('Heading' + n, 'heading ' + n, `<w:b/><w:color w:val="${color}"/><w:sz w:val="${size * 2}"/>`, `<w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="${n - 1}"/>`);
    const font = esc(base.font);
    zip.file('word/styles.xml', `${OOXML.HEAD}<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:eastAsia="${font}"/><w:sz w:val="${Math.round(base.size * 2)}"/><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="${Math.round(base.after * 20)}" w:line="${Math.round(base.line * 240)}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      heading(1, 20, '1F4E8C') + heading(2, 16, '1F4E8C') + heading(3, 13, '1F4E8C') + heading(4, 12, '1F4E8C') + heading(5, 11, '1F4E8C') + heading(6, 11, '555555') +
      pStyle('Title', 'Title', '<w:sz w:val="52"/>', '<w:spacing w:after="120"/>') + pStyle('Subtitle', 'Subtitle', '<w:color w:val="5A6270"/><w:sz w:val="28"/>') +
      pStyle('Quote', 'Quote', '<w:i/><w:color w:val="4A5160"/>', '<w:ind w:left="567" w:right="567"/>') + pStyle('ListParagraph', 'List Paragraph', '', '<w:spacing w:after="40"/><w:ind w:left="720"/>') +
      '<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
      '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join('') + '</w:tblBorders></w:tblPr></w:style></w:styles>');

    const BULLETS = ['•', '◦', '▪'];
    const levelXml = (fmt, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${fmt === 'bullet' ? BULLETS[i % 3] : `%${i + 1}.`}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
    zip.file('word/numbering.xml', `${OOXML.HEAD}<w:numbering ${W}>` +
      lists.map((l, n) => `<w:abstractNum w:abstractNumId="${n}">${Array.from({ length: 9 }, (_, i) => levelXml(l.levels[i] || l.levels.filter(Boolean)[0], i)).join('')}</w:abstractNum>`).join('') +
      lists.map((_, n) => `<w:num w:numId="${n + 1}"><w:abstractNumId w:val="${n}"/></w:num>`).join('') + '</w:numbering>');

    overrides.push(OOXML.base(zip, 'word/document.xml', title));
    zip.file('word/_rels/document.xml.rels', OOXML.relsXml(rels));
    zip.file('[Content_Types].xml', OOXML.contentTypes(overrides));
    return OOXML.generate(zip);
  }

  return { read, write, DEFAULT_PAGE, PAGEBREAK };
})();
