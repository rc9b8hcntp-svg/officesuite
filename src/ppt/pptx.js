'use strict';
// Lecture et écriture des présentations PowerPoint (.pptx). Unité du modèle : le point (1 pt = 12700 EMU).
const PPTX = (() => {
  const { esc, kids, kid, all, attr, rattr, num } = OOXML;
  const EMU = 12700;
  const SHAPES = ['rect', 'roundRect', 'ellipse', 'triangle', 'rtTriangle', 'diamond', 'parallelogram', 'pentagon', 'hexagon', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'chevron', 'star5', 'wedgeRectCallout', 'plus'];
  const ANIM_ID = { appear: 1, fly: 2, fade: 10 };
  const pt = (v) => Math.round((num(v) / EMU) * 100) / 100;
  const emu = (v) => Math.round(v * EMU);

  // ============ Lecture ============
  async function read(bytes) {
    const zip = await OOXML.load(bytes);
    const rootRels = await OOXML.rels(zip, 'x');
    const main = Object.values(rootRels).find((r) => r.type === 'officeDocument')?.target || 'ppt/presentation.xml';
    const pres = await OOXML.xml(zip, main);
    if (!pres || pres.localName !== 'presentation') throw new Error('Ce fichier ne contient pas de présentation PowerPoint.');
    const presRels = await OOXML.rels(zip, main);
    const sz = kid(pres, 'sldSz');
    const size = { w: pt(attr(sz, 'cx') || 12192000), h: pt(attr(sz, 'cy') || 6858000) };
    const warnings = new Set();
    const parts = new Map();
    async function part(path) {
      if (!parts.has(path)) parts.set(path, { path, xml: await OOXML.xml(zip, path), rels: await OOXML.rels(zip, path) });
      return parts.get(path);
    }
    const related = async (p, type) => { const r = p && Object.values(p.rels).find((x) => x.type === type); return r ? part(r.target) : null; };

    const slides = [];
    for (const id of kids(kid(pres, 'sldIdLst'), 'sldId')) {
      const rel = presRels[rattr(id, 'id')];
      if (!rel) continue;
      const slide = await part(rel.target);
      const layout = await related(slide, 'slideLayout');
      const master = await related(layout, 'slideMaster');
      const themePart = Object.values(master?.rels || {}).find((x) => x.type === 'theme');
      const theme = await OOXML.themeColors(zip, themePart?.target);
      const themeXml = themePart ? await OOXML.xml(zip, themePart.target) : null;
      const fontOf = (n) => attr(kid(all(themeXml, n)[0], 'latin'), 'typeface') || 'Calibri';
      const fonts = { '+mj-lt': fontOf('majorFont'), '+mn-lt': fontOf('minorFont') };
      const clrMap = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
      const mapEl = kid(master?.xml, 'clrMap');
      if (mapEl) for (const k of Object.keys(clrMap)) clrMap[k] = attr(mapEl, k) || clrMap[k];

      // Couleur DrawingML -> RRGGBB
      const color = (holder, phClr) => {
        const c = kids(holder).find((e) => /Clr$/.test(e.localName));
        if (!c) return null;
        let hex;
        if (c.localName === 'srgbClr') hex = attr(c, 'val');
        else if (c.localName === 'sysClr') hex = attr(c, 'lastClr') || '000000';
        else if (c.localName === 'schemeClr') { const v = attr(c, 'val'); hex = v === 'phClr' ? phClr : theme[clrMap[v] || v]; }
        else if (c.localName === 'prstClr') hex = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00' }[attr(c, 'val')] || '808080';
        if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
        const mod = (n) => { const e = kid(c, n); return e ? num(attr(e, 'val')) / 100000 : undefined; };
        const lumMod = mod('lumMod'), lumOff = mod('lumOff'), tint = mod('tint'), shadeV = mod('shade');
        if (lumMod !== undefined || lumOff !== undefined) hex = OOXML.shade(hex, { lumMod: lumMod ?? 1, lumOff: lumOff ?? 0 });
        if (tint !== undefined) hex = OOXML.shade(hex, { tint: 1 - tint });
        if (shadeV !== undefined) hex = OOXML.shade(hex, { lumMod: shadeV });
        return hex.toUpperCase();
      };
      const fillOf = (pr, phClr) => {
        if (!pr) return undefined;
        if (kid(pr, 'noFill')) return null;
        if (kid(pr, 'solidFill')) return color(kid(pr, 'solidFill'), phClr);
        const grad = kid(pr, 'gradFill');
        if (grad) { warnings.add('les dégradés (remplacés par une couleur unie)'); return color(all(grad, 'gs')[0], phClr); }
        return undefined;
      };

      const phKey = (sp) => { const ph = all(kids(sp).find((e) => /^nv/.test(e.localName)), 'ph')[0]; return ph ? { type: attr(ph, 'type') || 'body', idx: attr(ph, 'idx') } : null; };
      const findPh = (p, ph) => {
        if (!p || !ph) return null;
        const list = all(p.xml, 'sp').map((sp) => ({ sp, ph: phKey(sp) })).filter((x) => x.ph);
        const norm = (t) => ({ ctrTitle: 'title', subTitle: 'body', obj: 'body' }[t] || t);
        return (ph.idx && list.find((x) => x.ph.idx === ph.idx))?.sp || list.find((x) => norm(x.ph.type) === norm(ph.type))?.sp || null;
      };

      const xfrmOf = (el) => {
        const x = kid(el, 'spPr', 'xfrm') || kid(el, 'xfrm') || kid(el, 'grpSpPr', 'xfrm');
        const off = kid(x, 'off'), ext = kid(x, 'ext');
        if (!off || !ext) return null;
        return { x: pt(attr(off, 'x')), y: pt(attr(off, 'y')), w: pt(attr(ext, 'cx')), h: pt(attr(ext, 'cy')), rot: num(attr(x, 'rot')) / 60000, flipH: attr(x, 'flipH') === '1', flipV: attr(x, 'flipV') === '1' };
      };

      // Paragraphes, avec l'héritage maître -> disposition -> forme
      function textOf(txBody, chain, kind, p0, styleColor) {
        const masterStyle = kid(master?.xml, 'txStyles', kind === 'title' ? 'titleStyle' : kind === 'body' ? 'bodyStyle' : 'otherStyle');
        const lists = [masterStyle, ...chain.map((c) => kid(c, 'txBody', 'lstStyle')), kid(txBody, 'lstStyle')].filter(Boolean);
        const scale = num(attr(kid(txBody, 'bodyPr', 'normAutofit'), 'fontScale'), 100000) / 100000;
        return kids(txBody, 'p').map((p) => {
          const pPr = kid(p, 'pPr');
          const level = num(attr(pPr, 'lvl'));
          const levels = [...lists.map((l) => kid(l, `lvl${level + 1}pPr`)), pPr].filter(Boolean);
          let align = 'left', bullet = 'none';
          let def = { size: 18, color: styleColor || theme[clrMap.tx1], font: fonts[kind === 'title' ? '+mj-lt' : '+mn-lt'] };
          const readR = (r, into) => {
            if (!r) return into;
            const o = { ...into };
            if (attr(r, 'sz')) o.size = num(attr(r, 'sz')) / 100;
            if (attr(r, 'b')) o.b = attr(r, 'b') === '1';
            if (attr(r, 'i')) o.i = attr(r, 'i') === '1';
            if (attr(r, 'u')) o.u = attr(r, 'u') !== 'none';
            if (attr(r, 'strike')) o.s = attr(r, 'strike') !== 'noStrike';
            if (attr(r, 'baseline')) o.base = num(attr(r, 'baseline')) > 0 ? 'super' : num(attr(r, 'baseline')) < 0 ? 'sub' : null;
            const c = color(kid(r, 'solidFill'));
            if (c) o.color = c;
            const face = attr(kid(r, 'latin'), 'typeface');
            if (face) o.font = fonts[face] || face;
            return o;
          };
          for (const l of levels) {
            const al = attr(l, 'algn');
            if (al) align = { ctr: 'center', r: 'right', just: 'justify' }[al] || 'left';
            if (kid(l, 'buNone')) bullet = 'none';
            else if (kid(l, 'buAutoNum')) bullet = 'number';
            else if (kid(l, 'buChar') || kid(l, 'buBlip')) bullet = 'bullet';
            def = readR(kid(l, 'defRPr'), def);
          }
          const runs = [];
          for (const c of p.children) {
            if (c.localName === 'r' || c.localName === 'fld') {
              const rPr = kid(c, 'rPr');
              const o = readR(rPr, def);
              const link = kid(rPr, 'hlinkClick');
              const target = link && p0.rels[rattr(link, 'id')];
              if (target?.external) o.link = target.target;
              runs.push({ ...o, size: Math.round(o.size * scale * 10) / 10, t: kid(c, 't')?.textContent || '' });
            } else if (c.localName === 'br') runs.push({ ...def, t: '\n' });
          }
          if (!runs.length) { const e = readR(kid(p, 'endParaRPr'), def); runs.push({ ...e, size: e.size * scale, t: '' }); }
          if (!runs.some((r) => r.t)) bullet = 'none';
          return { align, bullet, level, runs };
        });
      }

      const timing = {};
      for (const ctn of all(kid(slide.xml, 'timing'), 'cTn')) {
        if (attr(ctn, 'presetClass') !== 'entr') continue;
        const target = all(ctn, 'spTgt')[0];
        if (target) timing[attr(target, 'spid')] = Object.keys(ANIM_ID).find((k) => ANIM_ID[k] === num(attr(ctn, 'presetID'))) || 'fade';
      }

      async function shapes(tree, p, transform, inherited) {
        const out = [];
        for (let el of kids(tree)) {
          if (el.localName === 'AlternateContent') { el = kid(el, 'Fallback')?.firstElementChild || kid(el, 'Choice')?.firstElementChild; if (!el) continue; }
          const tag = el.localName;
          if (!['sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame'].includes(tag)) continue;
          const ph = phKey(el);
          if (inherited && ph) continue;
          const chain = ph ? [findPh(master, ph), findPh(layout, ph)].filter(Boolean) : [];
          let box = xfrmOf(el) || [...chain].reverse().map(xfrmOf).find(Boolean);
          if (tag === 'grpSp') {
            const x = kid(el, 'grpSpPr', 'xfrm'), chOff = kid(x, 'chOff'), chExt = kid(x, 'chExt');
            let inner = transform;
            if (box && chOff && chExt) {
              const sx = box.w / (pt(attr(chExt, 'cx')) || box.w || 1), sy = box.h / (pt(attr(chExt, 'cy')) || box.h || 1);
              const ox = pt(attr(chOff, 'x')), oy = pt(attr(chOff, 'y')), gx = box.x, gy = box.y;
              inner = (b) => transform({ ...b, x: gx + (b.x - ox) * sx, y: gy + (b.y - oy) * sy, w: b.w * sx, h: b.h * sy });
            }
            out.push(...(await shapes(el, p, inner, inherited)));
            continue;
          }
          if (!box) box = { x: 40, y: 40, w: 400, h: 80, rot: 0 };
          box = transform(box);
          const spid = attr(all(el, 'cNvPr')[0], 'id');
          const anim = !inherited && timing[spid] ? { anim: timing[spid] } : {};

          if (tag === 'graphicFrame') {
            const tbl = all(el, 'tbl')[0];
            if (!tbl) { warnings.add('les graphiques, SmartArt et objets intégrés'); continue; }
            const colW = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => pt(attr(g, 'w')));
            const styled = !!kid(tbl, 'tblPr', 'tableStyleId');
            const rows = kids(tbl, 'tr').map((tr, ri) => kids(tr, 'tc').map((tc) => {
              const own = fillOf(kid(tc, 'tcPr'));
              // En-tête d'un tableau stylé : texte blanc et gras, sauf mise en forme propre
              const head = styled && ri === 0 && own === undefined;
              const cell = { paras: textOf(kid(tc, 'txBody'), [], 'other', p, head ? 'FFFFFF' : null), fill: own };
              if (head) cell.paras.forEach((q) => q.runs.forEach((r) => { if (r.b === undefined) r.b = true; }));
              if (cell.fill === undefined) cell.fill = styled ? (ri === 0 ? theme.accent1 : OOXML.shade(theme.accent1, { tint: ri % 2 ? 0.8 : 0.9 })) : null;
              if (num(attr(tc, 'gridSpan')) > 1) cell.colSpan = num(attr(tc, 'gridSpan'));
              if (num(attr(tc, 'rowSpan')) > 1) cell.rowSpan = num(attr(tc, 'rowSpan'));
              if (attr(tc, 'hMerge') === '1') cell.merged = 'h';
              else if (attr(tc, 'vMerge') === '1') cell.merged = 'v';
              return cell;
            }));
            out.push({ type: 'table', ...box, colW, rows, ...anim });
            continue;
          }
          if (tag === 'pic') {
            if (all(el, 'videoFile').length || all(el, 'audioFile').length) warnings.add('les vidéos et sons');
            const blip = all(el, 'blip')[0];
            const rel = blip && p.rels[rattr(blip, 'embed')];
            const src = rel && !rel.external ? await OOXML.dataURL(zip, rel.target) : null;
            if (src) out.push({ type: 'image', ...box, src, ...anim });
            else warnings.add('certaines images (format non pris en charge)');
            continue;
          }
          const spPr = kid(el, 'spPr'), style = kid(el, 'style');
          const inheritedPr = [...chain].reverse().map((c) => kid(c, 'spPr'));
          let fill = [spPr, ...inheritedPr].map((x) => fillOf(x)).find((v) => v !== undefined);
          const fillRef = kid(style, 'fillRef');
          if (fill === undefined) fill = fillRef && attr(fillRef, 'idx') !== '0' ? color(fillRef) : null;
          const ln = kid(spPr, 'ln');
          let line = fillOf(ln);
          const lnRef = kid(style, 'lnRef');
          if (line === undefined) line = lnRef && attr(lnRef, 'idx') !== '0' ? color(lnRef) : null;
          const lineW = attr(ln, 'w') ? pt(attr(ln, 'w')) : 1;
          if (tag === 'cxnSp') {
            out.push({ type: 'line', ...box, line: line || '000000', lineW, arrow: !!attr(kid(ln, 'tailEnd'), 'type') && attr(kid(ln, 'tailEnd'), 'type') !== 'none', ...anim });
            continue;
          }
          const prst = attr(kid(spPr, 'prstGeom'), 'prst') || 'rect';
          if (!SHAPES.includes(prst) && prst !== 'line') warnings.add('certaines formes (affichées en rectangle)');
          if (kid(spPr, 'custGeom')) warnings.add('les formes libres (affichées en rectangle)');
          if (prst === 'line') { out.push({ type: 'line', ...box, line: line || '000000', lineW, ...anim }); continue; }
          const kind = ph ? (/title/i.test(ph.type) && ph.type !== 'subTitle' ? 'title' : ['body', 'obj', 'subTitle'].includes(ph.type) ? 'body' : 'other') : 'other';
          const txBody = kid(el, 'txBody');
          const paras = txBody ? textOf(txBody, chain, kind, p, color(kid(style, 'fontRef'))) : null;
          const hasText = paras && paras.some((x) => x.runs.some((r) => r.t.trim()));
          if (ph && !hasText && !fill && !line) continue; // espace réservé vide
          const anchor = [kid(txBody, 'bodyPr'), ...[...chain].reverse().map((c) => kid(c, 'txBody', 'bodyPr'))].map((b) => attr(b, 'anchor')).find(Boolean);
          const isBox = !fill && !line && (prst === 'rect');
          out.push({ type: isBox ? 'text' : 'shape', shape: SHAPES.includes(prst) ? prst : 'rect', ...box, fill, line, lineW, paras: paras || [], valign: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top', ...(kind === 'title' ? { role: 'title' } : {}), ...anim });
        }
        return out;
      }

      const identity = (b) => b;
      const els = [];
      // Décor du modèle (logos, bandeaux), puis le contenu de la diapo
      const showMaster = attr(slide.xml, 'showMasterSp') !== '0' && attr(layout?.xml, 'showMasterSp') !== '0';
      if (showMaster && master) els.push(...(await shapes(kid(master.xml, 'cSld', 'spTree'), master, identity, true)));
      if (layout) els.push(...(await shapes(kid(layout.xml, 'cSld', 'spTree'), layout, identity, true)));
      els.push(...(await shapes(kid(slide.xml, 'cSld', 'spTree'), slide, identity, false)));

      let bg = 'FFFFFF', bgImage = null;
      for (const p of [slide, layout, master]) {
        const bgEl = kid(p?.xml, 'cSld', 'bg');
        if (!bgEl) continue;
        const pr = kid(bgEl, 'bgPr');
        const blip = pr && all(pr, 'blip')[0];
        if (blip) { const r = p.rels[rattr(blip, 'embed')]; bgImage = r ? await OOXML.dataURL(zip, r.target) : null; }
        else bg = (pr ? fillOf(pr) : color(kid(bgEl, 'bgRef'))) || 'FFFFFF';
        break;
      }

      let notes = '';
      const notesPart = await related(slide, 'notesSlide');
      if (notesPart) {
        const body = all(notesPart.xml, 'sp').find((sp) => phKey(sp)?.type === 'body');
        notes = kids(kid(body, 'txBody'), 'p').map((p) => all(p, 't').map((t) => t.textContent).join('')).join('\n');
      }
      const tr = all(slide.xml, 'transition')[0];
      const effect = tr?.firstElementChild?.localName;
      slides.push({ bg, bgImage, notes, transition: tr ? (['push', 'wipe'].includes(effect) ? effect : 'fade') : 'none', hidden: attr(slide.xml, 'show') === '0', els });
      if (Object.values(slide.rels).some((r) => r.type === 'comments')) warnings.add('les commentaires');
    }
    if (!slides.length) slides.push({ bg: 'FFFFFF', notes: '', transition: 'none', els: [] });
    return { size, slides, warnings: [...warnings] };
  }

  // ============ Écriture ============
  const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const GROUP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
  const solid = (hex) => (hex ? `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>` : '<a:noFill/>');
  const xfrm = (e, tag = 'a:xfrm') => `<${tag}${e.rot ? ` rot="${Math.round((((e.rot % 360) + 360) % 360) * 60000)}"` : ''}${e.flipH ? ' flipH="1"' : ''}${e.flipV ? ' flipV="1"' : ''}><a:off x="${emu(e.x)}" y="${emu(e.y)}"/><a:ext cx="${Math.max(0, emu(e.w))}" cy="${Math.max(0, emu(e.h))}"/></${tag}>`;

  function parasXml(paras, link) {
    const list = paras && paras.length ? paras : [{ runs: [{ t: '' }] }];
    return list.map((p) => {
      const algn = { center: 'ctr', right: 'r', justify: 'just' }[p.align] || 'l';
      const level = p.level || 0;
      let bu = '<a:buNone/>', indent = level ? ` marL="${level * 457200}" indent="0"` : ' marL="0" indent="0"';
      if (p.bullet === 'bullet' || p.bullet === 'number') {
        bu = p.bullet === 'bullet' ? '<a:buFont typeface="Arial"/><a:buChar char="•"/>' : '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>';
        indent = ` marL="${(level + 1) * 342900}" indent="-342900"`;
      }
      const rPr = (r, tag = 'a:rPr') => {
        const attrs = ` lang="fr-FR"${r.size ? ` sz="${Math.round(r.size * 100)}"` : ''}${r.b !== undefined ? ` b="${r.b ? 1 : 0}"` : ''}${r.i ? ' i="1"' : ''}${r.u ? ' u="sng"' : ''}${r.s ? ' strike="sngStrike"' : ''}${r.base ? ` baseline="${r.base === 'super' ? 30000 : -25000}"` : ''}`;
        const inner = (r.color ? solid(r.color) : '') + (r.font ? `<a:latin typeface="${esc(r.font)}"/><a:cs typeface="${esc(r.font)}"/>` : '') + (r.link && tag === 'a:rPr' && /^(https?:|mailto:)/i.test(r.link) ? `<a:hlinkClick r:id="${link(r.link)}"/>` : '');
        return `<${tag}${attrs}>${inner}</${tag}>`;
      };
      const runs = p.runs.map((r) => String(r.t).split('\n').map((t) => (t ? `<a:r>${rPr(r)}<a:t>${esc(t)}</a:t></a:r>` : '')).join(`<a:br>${rPr(r)}</a:br>`)).join('');
      return `<a:p><a:pPr algn="${algn}" lvl="${level}"${indent}>${bu}</a:pPr>${runs}${rPr(p.runs[p.runs.length - 1] || {}, 'a:endParaRPr')}</a:p>`;
    }).join('');
  }

  function timingXml(animated) {
    if (!animated.length) return '';
    let id = 3;
    const pars = animated.map(({ spid, anim }) => {
      const a = ++id, b = ++id, c = ++id;
      const target = `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;
      let behaviors = `<p:set><p:cBhvr><p:cTn id="${++id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>${target}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
      if (anim === 'fade') behaviors += `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${++id}" dur="500"/>${target}</p:cBhvr></p:animEffect>`;
      if (anim === 'fly') behaviors += `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${++id}" dur="500" fill="hold"/>${target}<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="1+#ppt_h/2"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>`;
      return `<p:par><p:cTn id="${a}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${b}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${c}" presetID="${ANIM_ID[anim]}" presetClass="entr" presetSubtype="${anim === 'fly' ? 4 : 0}" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${behaviors}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
    }).join('');
    return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${pars}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  }

  function themeXml() {
    const c = (n, v) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`;
    const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
    return `${OOXML.HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Suite"><a:themeElements><a:clrScheme name="Office Suite">${c('dk1', '000000')}${c('lt1', 'FFFFFF')}${c('dk2', '1F2A44')}${c('lt2', 'EEF0F4')}${c('accent1', '3267E3')}${c('accent2', 'E8833A')}${c('accent3', '14855A')}${c('accent4', '8E55C7')}${c('accent5', 'D14343')}${c('accent6', '1B9AAA')}${c('hlink', '0563C1')}${c('folHlink', '954F72')}</a:clrScheme><a:fontScheme name="Office Suite"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office Suite"><a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst><a:lnStyleLst>${`<a:ln w="9525">${fill}</a:ln>`.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
  }

  async function write(deck, title = 'Présentation') {
    const zip = new JSZip();
    const overrides = [['ppt/presentation.xml', 'presentationml.presentation.main'], ['ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster'], ['ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout'], ['ppt/theme/theme1.xml', 'theme'], ['ppt/theme/theme2.xml', 'theme'], ['ppt/notesMasters/notesMaster1.xml', 'presentationml.notesMaster']];
    let media = 0;
    const clrMap = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';

    deck.slides.forEach((slide, index) => {
      const n = index + 1;
      const rels = [{ id: 'rId1', type: 'slideLayout', target: '../slideLayouts/slideLayout1.xml' }];
      let rid = 1;
      const addRel = (type, target, external) => { const id = `rId${++rid}`; rels.push({ id, type, target, external }); return id; };
      const addImage = (src) => {
        const img = OOXML.parseDataURL(src);
        if (!img) return null;
        const name = `image${++media}.${img.ext}`;
        zip.file(`ppt/media/${name}`, img.base64, { base64: true });
        return addRel('image', `../media/${name}`);
      };
      const link = (url) => addRel('hyperlink', url, true);
      const animated = [];
      let titleUsed = false;
      const shapes = slide.els.map((e, k) => {
        const id = k + 2;
        const nv = (name) => `<p:cNvPr id="${id}" name="${name} ${id}"/>`;
        if (e.anim && e.anim !== 'none') animated.push({ spid: id, anim: e.anim });
        if (e.type === 'image') {
          const r = addImage(e.src);
          return r ? `<p:pic><p:nvPicPr>${nv('Image')}<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${r}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(e)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` : '';
        }
        if (e.type === 'line') return `<p:cxnSp><p:nvCxnSpPr>${nv('Ligne')}<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(e)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${emu(e.lineW || 2)}">${solid(e.line || '000000')}${e.arrow ? '<a:tailEnd type="triangle"/>' : ''}</a:ln></p:spPr></p:cxnSp>`;
        if (e.type === 'table') {
          const rowH = emu(e.h / Math.max(1, e.rows.length));
          const edge = (t) => `<a:${t} w="9525">${solid('9AA1AD')}</a:${t}>`;
          const rows = e.rows.map((row) => `<a:tr h="${rowH}">${row.map((c) => `<a:tc${c.colSpan > 1 ? ` gridSpan="${c.colSpan}"` : ''}${c.rowSpan > 1 ? ` rowSpan="${c.rowSpan}"` : ''}${c.merged ? ` ${c.merged === 'v' ? 'vMerge' : 'hMerge'}="1"` : ''}><a:txBody><a:bodyPr/><a:lstStyle/>${parasXml(c.paras, link)}</a:txBody><a:tcPr>${['lnL', 'lnR', 'lnT', 'lnB'].map(edge).join('')}${solid(c.fill)}</a:tcPr></a:tc>`).join('')}</a:tr>`).join('');
          return `<p:graphicFrame><p:nvGraphicFramePr>${nv('Tableau')}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(e, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${e.colW.map((w) => `<a:gridCol w="${emu(w)}"/>`).join('')}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
        }
        const isTitle = e.role === 'title' && !titleUsed;
        if (isTitle) titleUsed = true;
        const anchor = { middle: 'ctr', bottom: 'b' }[e.valign] || 't';
        return `<p:sp><p:nvSpPr>${nv(isTitle ? 'Titre' : e.type === 'text' ? 'Texte' : 'Forme')}<p:cNvSpPr${e.type === 'text' ? ' txBox="1"' : ''}/><p:nvPr>${isTitle ? '<p:ph type="title"/>' : ''}</p:nvPr></p:nvSpPr><p:spPr>${xfrm(e)}<a:prstGeom prst="${e.shape || 'rect'}"><a:avLst/></a:prstGeom>${solid(e.fill)}<a:ln${e.line ? ` w="${emu(e.lineW || 1)}"` : ''}>${solid(e.line)}</a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="${anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${parasXml(e.paras, link)}</p:txBody></p:sp>`;
      }).join('');

      let bg = `<p:bg><p:bgPr>${solid(slide.bg || 'FFFFFF')}<a:effectLst/></p:bgPr></p:bg>`;
      if (slide.bgImage) { const r = addImage(slide.bgImage); if (r) bg = `<p:bg><p:bgPr><a:blipFill><a:blip r:embed="${r}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`; }
      const transition = slide.transition && slide.transition !== 'none' ? `<p:transition><p:${slide.transition}/></p:transition>` : '';
      if (slide.notes) {
        const nr = addRel('notesSlide', `../notesSlides/notesSlide${n}.xml`);
        void nr;
        zip.file(`ppt/notesSlides/notesSlide${n}.xml`, `${OOXML.HEAD}<p:notes ${NS}><p:cSld><p:spTree>${GROUP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${slide.notes.split('\n').map((l) => `<a:p><a:r><a:rPr lang="fr-FR"/><a:t>${esc(l)}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld></p:notes>`);
        zip.file(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`, OOXML.relsXml([{ id: 'rId1', type: 'notesMaster', target: '../notesMasters/notesMaster1.xml' }, { id: 'rId2', type: 'slide', target: `../slides/slide${n}.xml` }]));
        overrides.push([`ppt/notesSlides/notesSlide${n}.xml`, 'presentationml.notesSlide']);
      }
      zip.file(`ppt/slides/slide${n}.xml`, `${OOXML.HEAD}<p:sld ${NS}${slide.hidden ? ' show="0"' : ''}><p:cSld>${bg}<p:spTree>${GROUP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${transition}${timingXml(animated)}</p:sld>`);
      zip.file(`ppt/slides/_rels/slide${n}.xml.rels`, OOXML.relsXml(rels));
      overrides.push([`ppt/slides/slide${n}.xml`, 'presentationml.slide']);
    });

    const titlePh = (xf) => `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Titre"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xf ? xfrm({ x: 48, y: 24, w: deck.size.w - 96, h: 90 }) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' : ''}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="fr-FR"/></a:p></p:txBody></p:sp>`;
    const lvl = (size) => `<a:lvl1pPr><a:defRPr sz="${size}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`;
    zip.file('ppt/slideMasters/slideMaster1.xml', `${OOXML.HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr>${solid('FFFFFF')}<a:effectLst/></p:bgPr></p:bg><p:spTree>${GROUP}${titlePh(true)}</p:spTree></p:cSld><p:clrMap ${clrMap}/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle>${lvl(4000)}</p:titleStyle><p:bodyStyle>${lvl(2400)}</p:bodyStyle><p:otherStyle>${lvl(1800)}</p:otherStyle></p:txStyles></p:sldMaster>`);
    zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', OOXML.relsXml([{ id: 'rId1', type: 'slideLayout', target: '../slideLayouts/slideLayout1.xml' }, { id: 'rId2', type: 'theme', target: '../theme/theme1.xml' }]));
    zip.file('ppt/slideLayouts/slideLayout1.xml', `${OOXML.HEAD}<p:sldLayout ${NS} type="titleOnly"><p:cSld name="Titre seul"><p:spTree>${GROUP}${titlePh(false)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
    zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', OOXML.relsXml([{ id: 'rId1', type: 'slideMaster', target: '../slideMasters/slideMaster1.xml' }]));
    zip.file('ppt/theme/theme1.xml', themeXml());
    zip.file('ppt/theme/theme2.xml', themeXml());
    zip.file('ppt/notesMasters/notesMaster1.xml', `${OOXML.HEAD}<p:notesMaster ${NS}><p:cSld><p:spTree>${GROUP}</p:spTree></p:cSld><p:clrMap ${clrMap}/></p:notesMaster>`);
    zip.file('ppt/notesMasters/_rels/notesMaster1.xml.rels', OOXML.relsXml([{ id: 'rId1', type: 'theme', target: '../theme/theme2.xml' }]));

    const count = deck.slides.length;
    zip.file('ppt/presentation.xml', `${OOXML.HEAD}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rIdNotes"/></p:notesMasterIdLst><p:sldIdLst>${deck.slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${emu(deck.size.w)}" cy="${emu(deck.size.h)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', OOXML.relsXml([
      ...Array.from({ length: count }, (_, i) => ({ id: `rId${i + 1}`, type: 'slide', target: `slides/slide${i + 1}.xml` })),
      { id: 'rIdMaster', type: 'slideMaster', target: 'slideMasters/slideMaster1.xml' }, { id: 'rIdNotes', type: 'notesMaster', target: 'notesMasters/notesMaster1.xml' }, { id: 'rIdTheme', type: 'theme', target: 'theme/theme1.xml' }]));
    overrides.push(OOXML.base(zip, 'ppt/presentation.xml', title));
    zip.file('[Content_Types].xml', OOXML.contentTypes(overrides));
    return OOXML.generate(zip);
  }

  return { read, write, SHAPES };
})();
