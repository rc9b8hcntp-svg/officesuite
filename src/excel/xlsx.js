'use strict';
// Lecture et écriture des classeurs Excel (.xlsx) et du CSV.
const XLSX = (() => {
  const { esc, kids, kid, all, attr, rattr, num } = OOXML;
  const BUILTIN = { 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '#,##0 €', 6: '#,##0 €', 7: '#,##0.00 €', 8: '#,##0.00 €', 9: '0%', 10: '0.00%', 11: '0.00E+00', 14: 'dd/mm/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'dd/mm/yyyy hh:mm', 37: '#,##0', 38: '#,##0;[Red]-#,##0', 39: '#,##0.00', 40: '#,##0.00;[Red]-#,##0.00', 44: '#,##0.00 €', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss', 48: '0.0E+0', 49: '@' };
  const INDEXED = { 0: '000000', 1: 'FFFFFF', 2: 'FF0000', 3: '00FF00', 4: '0000FF', 5: 'FFFF00', 6: 'FF00FF', 7: '00FFFF', 8: '000000', 9: 'FFFFFF', 10: 'FF0000', 11: '00FF00', 12: '0000FF', 13: 'FFFF00', 22: 'C0C0C0', 23: '808080' };
  const NEWER = new Set(['XLOOKUP', 'XMATCH', 'IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'IFNA', 'DAYS', 'XOR', 'LET', 'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'VSTACK', 'HSTACK', 'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'TOCOL', 'TOROW', 'WRAPROWS', 'WRAPCOLS', 'EXPAND', 'TEXTBEFORE', 'TEXTAFTER', 'TEXTSPLIT', 'ARRAYTOTEXT', 'VALUETOTEXT', 'CEILING.MATH', 'FLOOR.MATH', 'CEILING.PRECISE', 'FLOOR.PRECISE', 'COMBINA', 'ARABIC', 'BASE', 'DECIMAL', 'ISOWEEKNUM', 'UNICHAR', 'UNICODE', 'NUMBERVALUE', 'ACOSH', 'BITAND', 'BITOR', 'BITXOR', 'BITLSHIFT', 'BITRSHIFT', 'PDURATION', 'RRI', 'ISFORMULA', 'MUNIT', 'AGGREGATE', 'COVARIANCE.P', 'COVARIANCE.S', 'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV', 'BINOM.DIST', 'POISSON.DIST', 'EXPON.DIST', 'CONFIDENCE.NORM', 'PERCENTRANK.INC', 'RANK.EQ', 'RANK.AVG', 'MODE.SNGL', 'PERCENTILE.INC', 'QUARTILE.INC', 'FORECAST.LINEAR']);
  const CHART_COLORS = ['3267E3', 'E8833A', '14855A', '8E55C7', 'D14343', '1B9AAA', 'B58B00', '5C6B7A'];

  const blankSheet = (name) => ({ name, cells: {}, cols: {}, rows: {}, merges: [], freeze: { r: 0, c: 0 }, objects: [], cond: [], valid: [], filter: null, hiddenRows: {}, hiddenCols: {}, comments: {}, protected: false });
  const key = (r, c) => r + ',' + c;
  const rangeText = (b) => FX.addr(b.r1, b.c1) + (b.r1 === b.r2 && b.c1 === b.c2 ? '' : ':' + FX.addr(b.r2, b.c2));
  const isTrue = (el) => !!el && !['0', 'false'].includes(attr(el, 'val') || '1');

  // ============ Lecture ============
  async function read(bytes) {
    const zip = await OOXML.load(bytes);
    const rootRels = await OOXML.rels(zip, 'x');
    const main = Object.values(rootRels).find((r) => r.type === 'officeDocument')?.target || 'xl/workbook.xml';
    const wb = await OOXML.xml(zip, main);
    if (!wb || !kid(wb, 'sheets')) throw new Error('Ce fichier ne contient pas de classeur Excel.');
    const rels = await OOXML.rels(zip, main);
    const partOf = (type) => Object.values(rels).find((r) => r.type === type)?.target;
    const theme = await OOXML.themeColors(zip, partOf('theme'));
    const order = [theme.lt1, theme.dk1, theme.lt2, theme.dk2, theme.accent1, theme.accent2, theme.accent3, theme.accent4, theme.accent5, theme.accent6, theme.hlink, theme.folHlink];
    const warnings = new Set();
    const names = Object.keys(zip.files);
    if (names.some((p) => /vbaProject/.test(p))) warnings.add('les macros VBA');
    if (names.some((p) => /pivotTable/.test(p))) warnings.add('les tableaux croisés dynamiques (seules leurs valeurs restent)');
    if (names.some((p) => /threadedComment/.test(p))) warnings.add('les réponses aux commentaires (le texte est gardé en commentaire simple)');
    if (names.some((p) => /\/tables\/table/.test(p))) warnings.add('les « tableaux » structurés (les cellules restent)');

    const color = (el) => {
      if (!el) return null;
      const rgb = attr(el, 'rgb');
      if (rgb) return /^([0-9a-f]{2})?[0-9a-f]{6}$/i.test(rgb) ? rgb.slice(-6) : null;
      const t = attr(el, 'theme');
      if (t !== null) return OOXML.shade(order[+t] || '000000', { tint: num(attr(el, 'tint')) });
      return INDEXED[attr(el, 'indexed')] || null;
    };

    const shared = kids(partOf('sharedStrings') ? await OOXML.xml(zip, partOf('sharedStrings')) : null, 'si')
      .map((si) => all(si, 't').filter((t) => t.parentElement.localName !== 'rPh').map((t) => t.textContent).join(''));

    // Styles
    const st = partOf('styles') ? await OOXML.xml(zip, partOf('styles')) : null;
    const numFmts = { ...BUILTIN };
    for (const f of kids(kid(st, 'numFmts'), 'numFmt')) numFmts[attr(f, 'numFmtId')] = attr(f, 'formatCode');
    const fonts = kids(kid(st, 'fonts'), 'font').map((f) => {
      const o = {};
      if (isTrue(kid(f, 'b'))) o.b = true;
      if (isTrue(kid(f, 'i'))) o.i = true;
      if (kid(f, 'u')) o.u = true;
      if (isTrue(kid(f, 'strike'))) o.st = true;
      const sz = num(attr(kid(f, 'sz'), 'val'), 11);
      if (sz !== 11) o.size = sz;
      const nm = attr(kid(f, 'name'), 'val');
      if (nm && nm !== 'Calibri') o.font = nm;
      const c = color(kid(f, 'color'));
      if (c && c !== '000000') o.color = c;
      return o;
    });
    const fills = kids(kid(st, 'fills'), 'fill').map((f) => {
      const p = kid(f, 'patternFill');
      const type = attr(p, 'patternType');
      return type && type !== 'none' && type !== 'gray125' ? color(kid(p, 'fgColor')) : null;
    });
    const borders = kids(kid(st, 'borders'), 'border').map((b) => {
      const o = {};
      for (const [k, names2] of [['bt', ['top']], ['br', ['right', 'end']], ['bb', ['bottom']], ['bl', ['left', 'start']]]) {
        const e = names2.map((n) => kid(b, n)).find(Boolean);
        if (e && attr(e, 'style')) o[k] = color(kid(e, 'color')) || '000000';
      }
      return o;
    });
    const xfs = kids(kid(st, 'cellXfs'), 'xf').map((x) => {
      const o = { ...fonts[num(attr(x, 'fontId'))], ...borders[num(attr(x, 'borderId'))] };
      const fill = fills[num(attr(x, 'fillId'))];
      if (fill) o.fill = fill;
      const fmt = numFmts[attr(x, 'numFmtId')];
      if (fmt && fmt !== 'General') o.fmt = fmt;
      const al = kid(x, 'alignment');
      const h = attr(al, 'horizontal');
      if (['left', 'center', 'right'].includes(h)) o.h = h;
      const v = attr(al, 'vertical');
      if (v === 'top' || v === 'center') o.v = v;
      if (attr(al, 'wrapText') === '1' || attr(al, 'wrapText') === 'true') o.wrap = true;
      if (['0', 'false'].includes(attr(kid(x, 'protection'), 'locked'))) o.unlocked = true;
      return Object.keys(o).length ? o : null;
    });
    const dxfs = kids(kid(st, 'dxfs'), 'dxf').map((d) => ({ fill: color(kid(d, 'fill', 'patternFill', 'bgColor')) || color(kid(d, 'fill', 'patternFill', 'fgColor')), color: color(kid(d, 'font', 'color')) }));

    const date1904 = ['1', 'true'].includes(attr(kid(wb, 'workbookPr'), 'date1904'));
    const cleanF = (f) => f.replace(/_xlfn\.(_xlws\.)?|_xlpm\./g, '');

    const sheets = [];
    const sheetEls = kids(kid(wb, 'sheets'), 'sheet');
    for (const el of sheetEls) {
      const rel = rels[rattr(el, 'id')];
      const sheet = blankSheet(attr(el, 'name'));
      sheets.push(sheet);
      if (!rel || rel.type !== 'worksheet') { warnings.add('les feuilles de type graphique'); continue; }
      const ws = await OOXML.xml(zip, rel.target);
      const wsRels = await OOXML.rels(zip, rel.target);

      const view = kid(ws, 'sheetViews', 'sheetView');
      const pane = kid(view, 'pane');
      if (pane && /frozen/i.test(attr(pane, 'state') || '')) sheet.freeze = { r: num(attr(pane, 'ySplit')), c: num(attr(pane, 'xSplit')) };
      for (const col of kids(kid(ws, 'cols'), 'col')) {
        const min = num(attr(col, 'min')) - 1, max = Math.min(num(attr(col, 'max')) - 1, min + 200);
        const hidden = attr(col, 'hidden') === '1';
        const w = num(attr(col, 'width'));
        for (let c = min; c <= max; c++) {
          if (hidden) sheet.hiddenCols[c] = 1;
          if (w) sheet.cols[c] = Math.round(w * 7 + 5);
        }
      }

      const masters = {}, arrays = [];
      let rowIndex = -1;
      for (const row of kids(kid(ws, 'sheetData'), 'row')) {
        rowIndex = attr(row, 'r') ? num(attr(row, 'r')) - 1 : rowIndex + 1;
        if (attr(row, 'customHeight') === '1') sheet.rows[rowIndex] = Math.round((num(attr(row, 'ht')) * 4) / 3);
        if (attr(row, 'hidden') === '1') sheet.hiddenRows[rowIndex] = 1;
        let colIndex = -1;
        for (const c of kids(row, 'c')) {
          const ref = attr(c, 'r') ? FX.parseRef(attr(c, 'r')) : null;
          colIndex = ref ? ref.c : colIndex + 1;
          const type = attr(c, 't') || 'n';
          const vEl = kid(c, 'v'), fEl = kid(c, 'f');
          let value = null;
          if (type === 'inlineStr') value = all(kid(c, 'is'), 't').map((t) => t.textContent).join('');
          else if (vEl) {
            const raw = vEl.textContent;
            value = type === 's' ? shared[+raw] ?? '' : type === 'str' || type === 'd' ? raw : type === 'b' ? raw === '1' : type === 'e' ? new FX.Err(raw) : Number(raw);
          }
          const style = xfs[num(attr(c, 's'))];
          if (date1904 && typeof value === 'number' && style?.fmt && FX.isDateFormat(style.fmt)) value += 1462;
          let f = null;
          if (fEl) {
            const si = attr(fEl, 'si');
            if (fEl.textContent) {
              f = cleanF(fEl.textContent);
              if (attr(fEl, 't') === 'shared') masters[si] = { f, r: rowIndex, c: colIndex };
              if (attr(fEl, 't') === 'array') {
                const area = FX.parseRange(attr(fEl, 'ref') || '');
                if (area && (area.r2 > area.r1 || area.c2 > area.c1)) {
                  if (FX.isDynamic(f)) arrays.push({ ...area, r: rowIndex, c: colIndex });
                  else warnings.add('certaines formules matricielles');
                }
              }
            } else if (si !== null && masters[si]) f = FX.shift(masters[si].f, rowIndex - masters[si].r, colIndex - masters[si].c);
          }
          const cell = {};
          if (f !== null) {
            cell.f = f;
            // Valeur calculée par Excel : sert de secours si une fonction n'est pas gérée ici
            if (value !== null) cell.cached = value instanceof FX.Err ? value.code : value;
          } else if (value !== null) cell.v = value instanceof FX.Err ? value.code : value;
          if (style) cell.s = { ...style };
          if (Object.keys(cell).length) sheet.cells[key(rowIndex, colIndex)] = cell;
        }
      }

      // Les cellules remplies par une formule propagée seront recalculées
      for (const a of arrays) for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 100000); r++) for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 700); c++) {
        const cell = sheet.cells[key(r, c)];
        if ((r === a.r && c === a.c) || !cell || cell.f !== undefined) continue;
        delete cell.v;
        if (!cell.s) delete sheet.cells[key(r, c)];
      }

      const protection = kid(ws, 'sheetProtection');
      if (protection && ['1', 'true'].includes(attr(protection, 'sheet'))) {
        sheet.protected = true;
        if (attr(protection, 'password') || attr(protection, 'hashValue')) warnings.add('le mot de passe de protection des feuilles (la protection reste, sans mot de passe)');
      }
      for (const rel2 of Object.values(wsRels).filter((r) => r.type === 'comments')) {
        const doc = await OOXML.xml(zip, rel2.target);
        for (const note of kids(kid(doc, 'commentList'), 'comment')) {
          const ref = FX.parseRef(attr(note, 'ref') || '');
          if (ref) sheet.comments[key(ref.r, ref.c)] = all(note, 't').map((t) => t.textContent).join('');
        }
      }

      for (const m of kids(kid(ws, 'mergeCells'), 'mergeCell')) { const b = FX.parseRange(attr(m, 'ref')); if (b) sheet.merges.push(b); }
      const af = kid(ws, 'autoFilter');
      if (af) sheet.filter = { range: attr(af, 'ref') };
      for (const cf of kids(ws, 'conditionalFormatting')) {
        for (const range of (attr(cf, 'sqref') || '').split(/\s+/)) {
          for (const rule of kids(cf, 'cfRule')) {
            const type = attr(rule, 'type');
            const formulas = kids(rule, 'formula').map((x) => x.textContent);
            const look = dxfs[num(attr(rule, 'dxfId'), -1)] || {};
            const ops = { greaterThan: 'gt', lessThan: 'lt', equal: 'eq', between: 'between' };
            const lit = (s) => (s === undefined ? '' : s.replace(/^"(.*)"$/s, '$1'));
            if (type === 'cellIs' && ops[attr(rule, 'operator')]) sheet.cond.push({ range, type: ops[attr(rule, 'operator')], a: lit(formulas[0]), b: lit(formulas[1]), fill: look.fill, color: look.color });
            else if (type === 'containsText') sheet.cond.push({ range, type: 'contains', a: attr(rule, 'text') || '', fill: look.fill, color: look.color });
            else if (type === 'colorScale') { const cs = kids(kid(rule, 'colorScale'), 'color').map(color); sheet.cond.push({ range, type: 'scale', c1: cs[0] || 'FFFFFF', c2: cs[cs.length - 1] || '63BE7B' }); }
            else warnings.add('certaines mises en forme conditionnelles');
          }
        }
      }
      for (const dv of kids(kid(ws, 'dataValidations'), 'dataValidation')) {
        const f1 = kid(dv, 'formula1')?.textContent;
        if (attr(dv, 'type') !== 'list' || !f1) { warnings.add('certaines validations de données'); continue; }
        for (const range of (attr(dv, 'sqref') || '').split(/\s+/)) sheet.valid.push({ range, source: f1 });
      }

      // Graphiques et images
      for (const dr of Object.values(wsRels).filter((r) => r.type === 'drawing')) {
        const d = await OOXML.xml(zip, dr.target);
        const dRels = await OOXML.rels(zip, dr.target);
        for (const anchor of kids(d)) {
          const from = kid(anchor, 'from'), to = kid(anchor, 'to'), ext = kid(anchor, 'ext');
          const r = num(kid(from, 'row')?.textContent), c = num(kid(from, 'col')?.textContent);
          let w = ext ? num(attr(ext, 'cx')) / 9525 : to ? (num(kid(to, 'col')?.textContent) - c) * 88 : 480;
          let ht = ext ? num(attr(ext, 'cy')) / 9525 : to ? (num(kid(to, 'row')?.textContent) - r) * 21 : 288;
          w = Math.max(60, Math.round(w)); ht = Math.max(40, Math.round(ht));
          const chartEl = all(anchor, 'chart')[0], blip = all(anchor, 'blip')[0];
          if (chartEl && dRels[rattr(chartEl, 'id')]) {
            const chart = readChart(await OOXML.xml(zip, dRels[rattr(chartEl, 'id')].target));
            if (chart) sheet.objects.push({ kind: 'chart', ...chart, r, c, w, h: ht }); else warnings.add('certains types de graphiques');
          } else if (blip && dRels[rattr(blip, 'embed')]) {
            const src = await OOXML.dataURL(zip, dRels[rattr(blip, 'embed')].target);
            if (src) sheet.objects.push({ kind: 'image', src, r, c, w, h: ht });
          } else warnings.add('les formes et zones de texte');
        }
      }
    }

    const defined = {};
    for (const d of kids(kid(wb, 'definedNames'), 'definedName')) {
      const n = attr(d, 'name');
      if (!n.startsWith('_xlnm') && attr(d, 'localSheetId') === null) defined[n.toUpperCase()] = d.textContent;
    }
    if (!sheets.length) sheets.push(blankSheet('Feuil1'));
    return { sheets, names: defined, active: Math.min(num(attr(kid(wb, 'bookViews', 'workbookView'), 'activeTab')), sheets.length - 1), warnings: [...warnings] };
  }

  function readChart(root) {
    const plot = all(root, 'plotArea')[0];
    const group = kids(plot).find((e) => /Chart$/.test(e.localName));
    if (!group) return null;
    const dir = attr(kid(group, 'barDir'), 'val');
    const type = { barChart: dir === 'bar' ? 'bar' : 'column', bar3DChart: dir === 'bar' ? 'bar' : 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter' }[group.localName];
    if (!type) return null;
    const f = (el) => all(el, 'f')[0]?.textContent || null;
    let cats = null;
    const series = kids(group, 'ser').map((s) => {
      const tx = kid(s, 'tx');
      cats = cats || f(kid(s, 'cat') || kid(s, 'xVal'));
      return { nameRef: f(tx), name: all(tx, 'v')[0]?.textContent || '', ref: f(kid(s, 'val') || kid(s, 'yVal')) };
    }).filter((s) => s.ref);
    if (!series.length) return null;
    const title = all(kid(root, 'chart', 'title'), 't').map((t) => t.textContent).join('');
    return { type, title, cats, series, stacked: /stacked/i.test(attr(kid(group, 'grouping'), 'val') || '') };
  }

  // ============ Écriture ============
  const S_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

  function chartXml(o, values, externalId) {
    const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const rich = (t) => `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${esc(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
    const cache = (tag, ref, list, numeric) => `<c:${tag}><c:${numeric ? 'num' : 'str'}Ref><c:f>${esc(ref)}</c:f><c:${numeric ? 'num' : 'str'}Cache><c:ptCount val="${list.length}"/>${list.map((v, i) => (v === null || v === '' || (numeric && typeof v !== 'number') ? '' : `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`)).join('')}</c:${numeric ? 'num' : 'str'}Cache></c:${numeric ? 'num' : 'str'}Ref></c:${tag}>`;
    const scatter = o.type === 'scatter', round = o.type === 'pie' || o.type === 'doughnut';
    const fill = (hex) => `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr>`;
    const ser = o.series.map((s, i) => {
      const hex = CHART_COLORS[i % CHART_COLORS.length];
      let x = `<c:idx val="${i}"/><c:order val="${i}"/>`;
      x += s.nameRef ? cache('tx', s.nameRef, values(s.nameRef), false) : `<c:tx><c:v>${esc(s.name || `Série ${i + 1}`)}</c:v></c:tx>`;
      if (round) x += values(s.ref).map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/>${fill(CHART_COLORS[k % CHART_COLORS.length])}</c:dPt>`).join('');
      else if (o.type === 'line') x += `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></a:ln></c:spPr>`;
      else if (scatter) x += '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
      else x += fill(hex);
      if (o.cats) x += cache(scatter ? 'xVal' : 'cat', o.cats, values(o.cats), scatter);
      x += cache(scatter ? 'yVal' : 'val', s.ref, values(s.ref), true);
      return `<c:ser>${x}</c:ser>`;
    }).join('');
    const axes = '<c:axId val="1001"/><c:axId val="1002"/>';
    const grouping = (def) => `<c:grouping val="${o.stacked ? 'stacked' : def}"/>`;
    const plot = {
      column: `<c:barChart><c:barDir val="col"/>${grouping('clustered')}<c:varyColors val="0"/>${ser}${o.stacked ? '<c:overlap val="100"/>' : ''}${axes}</c:barChart>`,
      bar: `<c:barChart><c:barDir val="bar"/>${grouping('clustered')}<c:varyColors val="0"/>${ser}${o.stacked ? '<c:overlap val="100"/>' : ''}${axes}</c:barChart>`,
      line: `<c:lineChart>${grouping('standard')}<c:varyColors val="0"/>${ser}<c:marker val="1"/>${axes}</c:lineChart>`,
      area: `<c:areaChart>${grouping('standard')}<c:varyColors val="0"/>${ser}${axes}</c:areaChart>`,
      pie: `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`,
      doughnut: `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>`,
      scatter: `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${axes}</c:scatterChart>`,
    }[o.type];
    const ax = (tag, id, cross, pos, extra) => `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${extra}<c:crossAx val="${cross}"/></c:${tag}>`;
    const grid = '<c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/>';
    const axisXml = round ? '' : (scatter ? ax('valAx', 1001, 1002, 'b', '') : ax('catAx', 1001, 1002, o.type === 'bar' ? 'l' : 'b', '')) + ax('valAx', 1002, 1001, o.type === 'bar' ? 'b' : 'l', grid);
    return `${OOXML.HEAD}<c:chartSpace ${C}><c:chart>${o.title ? rich(o.title) + '<c:autoTitleDeleted val="0"/>' : '<c:autoTitleDeleted val="1"/>'}<c:plotArea><c:layout/>${plot}${axisXml}</c:plotArea>${o.series.length > 1 || round ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : ''}<c:plotVisOnly val="1"/></c:chart>${externalId ? `<c:externalData r:id="${externalId}"><c:autoUpdate val="0"/></c:externalData>` : ''}</c:chartSpace>`;
  }

  // book : le classeur ; valueOf(index, r, c) : valeur calculée ; values(ref, index) : valeurs d'une plage
  async function write(book, { valueOf, values, spilled, title = 'Classeur' }) {
    const zip = new JSZip();
    const strings = [], stringIds = new Map();
    const sid = (s) => { if (!stringIds.has(s)) { stringIds.set(s, strings.length); strings.push(s); } return stringIds.get(s); };

    const table = (first) => { const list = [...first], ids = new Map(list.map((x, i) => [x, i])); return { list, id(x) { if (!ids.has(x)) { ids.set(x, list.length); list.push(x); } return ids.get(x); } }; };
    const rgb = (tag, hex) => `<${tag} rgb="FF${hex}"/>`;
    const fontXml = (s) => `<font>${s.b ? '<b/>' : ''}${s.i ? '<i/>' : ''}${s.st ? '<strike/>' : ''}${s.u ? '<u/>' : ''}<sz val="${s.size || 11}"/>${s.color ? rgb('color', s.color) : ''}<name val="${esc(s.font || 'Calibri')}"/></font>`;
    const fonts = table([fontXml({})]);
    const fills = table(['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']);
    const side = (tag, c) => (c ? `<${tag} style="thin">${rgb('color', c)}</${tag}>` : `<${tag}/>`);
    const borderXml = (s) => `<border>${side('left', s.bl)}${side('right', s.br)}${side('top', s.bt)}${side('bottom', s.bb)}<diagonal/></border>`;
    const borders = table([borderXml({})]);
    const fmts = [];
    const fmtId = (code) => {
      if (!code) return 0;
      const builtin = [1, 2, 3, 4, 9, 10, 11, 14, 20, 21, 49].find((i) => BUILTIN[i] === code);
      if (builtin) return builtin;
      if (!fmts.includes(code)) fmts.push(code);
      return 164 + fmts.indexOf(code);
    };
    const xfs = table(['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']);
    const styleId = (s) => {
      if (!s) return 0;
      const nf = fmtId(s.fmt), fo = fonts.id(fontXml(s)), fi = s.fill ? fills.id(`<fill><patternFill patternType="solid">${rgb('fgColor', s.fill)}<bgColor indexed="64"/></patternFill></fill>`) : 0, bo = borders.id(borderXml(s));
      const al = (s.h ? ` horizontal="${s.h}"` : '') + (s.v ? ` vertical="${s.v}"` : '') + (s.wrap ? ' wrapText="1"' : '');
      const inner = (al ? `<alignment${al}/>` : '') + (s.unlocked ? '<protection locked="0"/>' : '');
      return xfs.id(`<xf numFmtId="${nf}" fontId="${fo}" fillId="${fi}" borderId="${bo}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"${al ? ' applyAlignment="1"' : ''}${s.unlocked ? ' applyProtection="1"' : ''}${inner ? `>${inner}</xf>` : '/>'}`);
    };
    const dxfs = [];
    const exportF = (f) => {
      try {
        const vars = FX.letNames(f);
        return FX.tokenize(f).map((t) => {
          if (t.type === 'name' && vars.has(t.v.toUpperCase())) return '_xlpm.' + t.v;
          const n = t.v.toUpperCase();
          if (t.type !== 'func' || !NEWER.has(n)) return t.v;
          return (n === 'FILTER' || n === 'SORT' ? '_xlfn._xlws.' : '_xlfn.') + t.v;
        }).join('');
      } catch (e) { return f; }
    };

    const overrides = [['xl/workbook.xml', 'spreadsheetml.sheet.main'], ['xl/styles.xml', 'spreadsheetml.styles'], ['xl/sharedStrings.xml', 'spreadsheetml.sharedStrings']];
    let drawingCount = 0, chartCount = 0, imageCount = 0, commentCount = 0, hasArrays = false;
    book.sheets.forEach((sheet, index) => {
      const n = index + 1;
      const rowsMap = new Map();
      for (const k of Object.keys(sheet.cells)) {
        const [r, c] = k.split(',').map(Number);
        if (!rowsMap.has(r)) rowsMap.set(r, []);
        rowsMap.get(r).push(c);
      }
      for (const r of [...Object.keys(sheet.rows), ...Object.keys(sheet.hiddenRows)]) if (!rowsMap.has(+r)) rowsMap.set(+r, []);
      const spill = spilled ? spilled(index) : { map: new Map(), areas: new Map() };
      for (const k of spill.map.keys()) {
        const [r, c] = k.split(',').map(Number);
        if (!rowsMap.has(r)) rowsMap.set(r, []);
        if (!sheet.cells[k]) rowsMap.get(r).push(c);
      }
      let data = '';
      for (const r of [...rowsMap.keys()].sort((a, b) => a - b)) {
        const ht = sheet.rows[r] ? ` ht="${(sheet.rows[r] * 3) / 4}" customHeight="1"` : '';
        data += `<row r="${r + 1}"${ht}${sheet.hiddenRows[r] ? ' hidden="1"' : ''}>`;
        for (const c of rowsMap.get(r).sort((a, b) => a - b)) {
          const cell = sheet.cells[key(r, c)] || {};
          const s = styleId(cell.s);
          const from = spill.map.get(key(r, c));
          if (from && cell.f === undefined) {
            const v = from.v;
            const open2 = `<c r="${FX.addr(r, c)}"${s ? ` s="${s}"` : ''}`;
            if (v instanceof FX.Err) data += `${open2} t="e"><v>${esc(v.code)}</v></c>`;
            else if (typeof v === 'string') data += `${open2} t="str"><v>${esc(v)}</v></c>`;
            else if (typeof v === 'boolean') data += `${open2} t="b"><v>${+v}</v></c>`;
            else data += `${open2}><v>${v}</v></c>`;
            continue;
          }
          let open = `<c r="${FX.addr(r, c)}"${s ? ` s="${s}"` : ''}`;
          if (cell.f !== undefined) {
            const v = valueOf(index, r, c);
            const area = spill.areas.get(key(r, c));
            if (area) { hasArrays = true; open += ' cm="1"'; }
            const f = `<f${area ? ` t="array" ref="${rangeText({ r1: r, c1: c, r2: r + area.h - 1, c2: c + area.w - 1 })}"` : ''}>${esc(exportF(cell.f))}</f>`;
            if (v instanceof FX.Err) data += `${open} t="e">${f}<v>${esc(v.code === FX.E.cycle ? FX.E.ref : v.code)}</v></c>`;
            else if (typeof v === 'string') data += `${open} t="str">${f}<v>${esc(v)}</v></c>`;
            else if (typeof v === 'boolean') data += `${open} t="b">${f}<v>${+v}</v></c>`;
            else data += `${open}>${f}<v>${v ?? 0}</v></c>`;
          } else if (typeof cell.v === 'number') data += `${open}><v>${cell.v}</v></c>`;
          else if (typeof cell.v === 'boolean') data += `${open} t="b"><v>${+cell.v}</v></c>`;
          else if (cell.v !== undefined && cell.v !== '') data += `${open} t="s"><v>${sid(String(cell.v))}</v></c>`;
          else data += `${open}/>`;
        }
        data += '</row>';
      }

      const { r: fr, c: fc } = sheet.freeze;
      const pane = fr || fc ? `<pane${fc ? ` xSplit="${fc}"` : ''}${fr ? ` ySplit="${fr}"` : ''} topLeftCell="${FX.addr(fr, fc)}" activePane="${fr && fc ? 'bottomRight' : fr ? 'bottomLeft' : 'topRight'}" state="frozen"/>` : '';
      const colIds = [...new Set([...Object.keys(sheet.cols), ...Object.keys(sheet.hiddenCols)].map(Number))].sort((a, b) => a - b);
      let x = `${OOXML.HEAD}<worksheet ${S_NS}><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>`;
      if (colIds.length) x += `<cols>${colIds.map((c) => `<col min="${c + 1}" max="${c + 1}" width="${(((sheet.cols[c] || 88) - 5) / 7).toFixed(2)}" customWidth="1"${sheet.hiddenCols[c] ? ' hidden="1"' : ''}/>`).join('')}</cols>`;
      x += `<sheetData>${data}</sheetData>`;
      if (sheet.protected) x += '<sheetProtection sheet="1" objects="1" scenarios="1"/>';
      if (sheet.filter) x += `<autoFilter ref="${esc(sheet.filter.range)}"/>`;
      if (sheet.merges.length) x += `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${rangeText(m)}"/>`).join('')}</mergeCells>`;
      sheet.cond.forEach((rule, k) => {
        const first = rule.range.split(':')[0];
        const lit = (v) => esc(FX.parseNumber(v) !== null ? String(FX.parseNumber(v)) : `"${String(v).replace(/"/g, '""')}"`);
        let body;
        if (rule.type === 'scale') body = `<cfRule type="colorScale" priority="${k + 1}"><colorScale><cfvo type="min"/><cfvo type="max"/>${rgb('color', rule.c1)}${rgb('color', rule.c2)}</colorScale></cfRule>`;
        else {
          const dxf = dxfs.push(`<dxf>${rule.color ? `<font>${rgb('color', rule.color)}</font>` : ''}${rule.fill ? `<fill><patternFill>${rgb('bgColor', rule.fill)}</patternFill></fill>` : ''}</dxf>`) - 1;
          if (rule.type === 'contains') body = `<cfRule type="containsText" dxfId="${dxf}" priority="${k + 1}" operator="containsText" text="${esc(rule.a)}"><formula>NOT(ISERROR(SEARCH("${esc(String(rule.a).replace(/"/g, '""'))}",${first})))</formula></cfRule>`;
          else body = `<cfRule type="cellIs" dxfId="${dxf}" priority="${k + 1}" operator="${{ gt: 'greaterThan', lt: 'lessThan', eq: 'equal', between: 'between' }[rule.type]}"><formula>${lit(rule.a)}</formula>${rule.type === 'between' ? `<formula>${lit(rule.b)}</formula>` : ''}</cfRule>`;
        }
        x += `<conditionalFormatting sqref="${esc(rule.range)}">${body}</conditionalFormatting>`;
      });
      if (sheet.valid.length) x += `<dataValidations count="${sheet.valid.length}">${sheet.valid.map((v) => `<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="${esc(v.range)}"><formula1>${esc(v.source)}</formula1></dataValidation>`).join('')}</dataValidations>`;
      x += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';

      const sheetRels = [];
      if (sheet.objects.length) {
        const d = ++drawingCount;
        const dRels = [];
        const anchors = sheet.objects.map((o, k) => {
          const id = `rId${k + 1}`;
          const cx = Math.round(o.w * 9525), cy = Math.round(o.h * 9525);
          const open = `<xdr:oneCellAnchor><xdr:from><xdr:col>${o.c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${o.r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/>`;
          if (o.kind === 'chart') {
            const c = ++chartCount;
            zip.file(`xl/charts/chart${c}.xml`, chartXml(o, (ref) => values(ref, index)));
            overrides.push([`xl/charts/chart${c}.xml`, 'drawingml.chart']);
            dRels.push({ id, type: 'chart', target: `../charts/chart${c}.xml` });
            return `${open}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="Graphique ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${id}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`;
          }
          const img = OOXML.parseDataURL(o.src);
          if (!img) return '';
          const m = ++imageCount;
          zip.file(`xl/media/image${m}.${img.ext}`, img.base64, { base64: true });
          dRels.push({ id, type: 'image', target: `../media/image${m}.${img.ext}` });
          return `${open}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${k + 2}" name="Image ${k + 1}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
        }).join('');
        zip.file(`xl/drawings/drawing${d}.xml`, `${OOXML.HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OOXML.XMLNS_R}">${anchors}</xdr:wsDr>`);
        zip.file(`xl/drawings/_rels/drawing${d}.xml.rels`, OOXML.relsXml(dRels));
        sheetRels.push({ id: 'rId1', type: 'drawing', target: `../drawings/drawing${d}.xml` });
        overrides.push([`xl/drawings/drawing${d}.xml`, 'drawing']);
        x += '<drawing r:id="rId1"/>';
      }
      const notes = Object.entries(sheet.comments || {}).map(([k, t]) => [...k.split(',').map(Number), t]).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      if (notes.length) {
        const m = ++commentCount;
        zip.file(`xl/comments${m}.xml`, `${OOXML.HEAD}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Office Suite</author></authors><commentList>${notes.map(([r, c, t]) => `<comment ref="${FX.addr(r, c)}" authorId="0"><text><r><t xml:space="preserve">${esc(t)}</t></r></text></comment>`).join('')}</commentList></comments>`);
        zip.file(`xl/drawings/vmlDrawing${m}.vml`, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${m}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${notes.map(([r, c], k) => `<v:shape id="_x0000_s${m * 1024 + k + 1}" type="#_x0000_t202" style="position:absolute;width:160pt;height:70pt;z-index:${k + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`).join('')}</xml>`);
        sheetRels.push({ id: 'rId2', type: 'vmlDrawing', target: `../drawings/vmlDrawing${m}.vml` }, { id: 'rId3', type: 'comments', target: `../comments${m}.xml` });
        overrides.push([`xl/comments${m}.xml`, 'spreadsheetml.comments']);
        x += '<legacyDrawing r:id="rId2"/>';
      }
      if (sheetRels.length) zip.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, OOXML.relsXml(sheetRels));
      zip.file(`xl/worksheets/sheet${n}.xml`, x + '</worksheet>');
      overrides.push([`xl/worksheets/sheet${n}.xml`, 'spreadsheetml.worksheet']);
    });

    const definedNames = Object.entries(book.names).map(([k, v]) => `<definedName name="${esc(k)}">${esc(v)}</definedName>`).join('') +
      book.sheets.map((s, i) => (s.filter ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${esc(FX.quoteSheet(s.name))}!${esc(s.filter.range.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2'))}</definedName>` : '')).join('');
    zip.file('xl/workbook.xml', `${OOXML.HEAD}<workbook ${S_NS}><bookViews><workbookView activeTab="${book.active}"/></bookViews><sheets>${book.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${definedNames ? `<definedNames>${definedNames}</definedNames>` : ''}<calcPr fullCalcOnLoad="1"/></workbook>`);
    zip.file('xl/styles.xml', `${OOXML.HEAD}<styleSheet ${S_NS}>${fmts.length ? `<numFmts count="${fmts.length}">${fmts.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(f)}"/>`).join('')}</numFmts>` : ''}<fonts count="${fonts.list.length}">${fonts.list.join('')}</fonts><fills count="${fills.list.length}">${fills.list.join('')}</fills><borders count="${borders.list.length}">${borders.list.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.list.length}">${xfs.list.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs></styleSheet>`);
    zip.file('xl/sharedStrings.xml', `${OOXML.HEAD}<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}</sst>`);
    zip.file('xl/_rels/workbook.xml.rels', OOXML.relsXml([
      ...book.sheets.map((_, i) => ({ id: `rId${i + 1}`, type: 'worksheet', target: `worksheets/sheet${i + 1}.xml` })),
      { id: 'rIdStyles', type: 'styles', target: 'styles.xml' }, { id: 'rIdStrings', type: 'sharedStrings', target: 'sharedStrings.xml' },
      ...(hasArrays ? [{ id: 'rIdMeta', type: 'sheetMetadata', target: 'metadata.xml' }] : [])]));
    // Indique à Excel que ces formules sont des tableaux dynamiques
    if (hasArrays) {
      zip.file('xl/metadata.xml', `${OOXML.HEAD}<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`);
      overrides.push(['xl/metadata.xml', 'spreadsheetml.sheetMetadata']);
    }
    overrides.push(OOXML.base(zip, 'xl/workbook.xml', title));
    zip.file('[Content_Types].xml', OOXML.contentTypes(overrides));
    return OOXML.generate(zip);
  }

  // ---------- CSV ----------
  function parseCSV(text) {
    text = text.replace(/^﻿/, '');
    const first = text.split('\n')[0];
    const sep = [';', '\t', ','].map((s) => [s, first.split(s).length]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = [[]];
    let field = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (quoted) { if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else quoted = false; } else field += ch; }
      else if (ch === '"' && !field) quoted = true;
      else if (ch === sep) { rows[rows.length - 1].push(field); field = ''; }
      else if (ch === '\n') { rows[rows.length - 1].push(field); field = ''; rows.push([]); }
      else if (ch !== '\r') field += ch;
    }
    rows[rows.length - 1].push(field);
    if (rows[rows.length - 1].length === 1 && !rows[rows.length - 1][0]) rows.pop();
    return rows;
  }
  const toCSV = (rows) => '﻿' + rows.map((r) => r.map((v) => {
    let s = String(v ?? '');
    // Évite qu'un texte soit exécuté comme formule par un autre tableur
    if (/^[=+@\t\r]/.test(s) || /^-(?![\d,. ]+$)/.test(s)) s = "'" + s;
    return /[;"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  }).join(';')).join('\r\n');

  return { read, write, parseCSV, toCSV, blankSheet, rangeText, chartXml, CHART_COLORS };
})();
