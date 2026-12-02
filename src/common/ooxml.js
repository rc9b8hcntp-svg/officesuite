'use strict';
// Outils communs aux formats Office Open XML (.docx, .xlsx, .pptx).
const OOXML = (() => {
  const XMLNS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const REL = XMLNS_R + '/';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  // Les caractères de contrôle sont interdits en XML : un seul rendrait le fichier illisible
  const esc = (s) => String(s ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('XML illisible');
    return doc.documentElement;
  }
  // Recherche par nom local : les préfixes d'espace de noms varient d'un logiciel à l'autre
  const kids = (el, name) => (el ? Array.from(el.children).filter((c) => !name || c.localName === name) : []);
  const kid = (el, ...path) => path.reduce((cur, name) => (cur ? Array.from(cur.children).find((c) => c.localName === name) || null : null), el);
  const all = (el, name) => (el ? Array.from(el.getElementsByTagNameNS('*', name)) : []);
  function attr(el, name) {
    if (!el) return null;
    if (el.hasAttribute(name)) return el.getAttribute(name);
    for (const a of el.attributes) if (a.localName === name) return a.value;
    return null;
  }
  // Attribut de relation (r:id, r:embed) : à ne pas confondre avec un simple « id »
  const rattr = (el, name) => (el ? el.getAttributeNS(XMLNS_R, name) || el.getAttribute('r:' + name) : null);
  const num = (v, d = 0) => { const n = parseFloat(v); return Number.isFinite(n) ? n : d; };

  async function load(bytes) {
    try { return await JSZip.loadAsync(bytes); }
    catch (e) { throw new Error('Ce fichier n’est pas un document Office valide (ou il est protégé par mot de passe).'); }
  }
  const text = async (zip, p) => (zip.file(p) ? zip.file(p).async('string') : null);
  async function xml(zip, p) { const t = await text(zip, p); return t === null ? null : parseXml(t); }

  function resolve(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/').slice(0, -1);
    for (const seg of target.split('/')) {
      if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg);
    }
    return parts.join('/');
  }
  // Relations d'une partie : { rId: {type, target, external} }
  async function rels(zip, part) {
    const i = part.lastIndexOf('/');
    const root = await xml(zip, `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`);
    const out = {};
    for (const r of kids(root, 'Relationship')) {
      const external = attr(r, 'TargetMode') === 'External';
      const target = attr(r, 'Target');
      out[attr(r, 'Id')] = { type: attr(r, 'Type').split('/').pop(), external, target: external ? target : resolve(part, target) };
    }
    return out;
  }

  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };
  async function dataURL(zip, p) {
    const f = zip.file(p);
    const mime = MIME[p.split('.').pop().toLowerCase()];
    return f && mime ? `data:${mime};base64,${await f.async('base64')}` : null;
  }
  function parseDataURL(src) {
    const m = /^data:image\/(png|jpe?g|gif|bmp|svg\+xml|webp);base64,(.*)$/s.exec(src || '');
    if (!m) return null;
    return { ext: m[1] === 'jpg' ? 'jpeg' : m[1] === 'svg+xml' ? 'svg' : m[1], base64: m[2] };
  }

  const relsXml = (list) => HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    list.map((r) => `<Relationship Id="${r.id}" Type="${r.type.includes(':') ? r.type : REL + r.type}" Target="${esc(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('') +
    '</Relationships>';

  const OFFICE = 'application/vnd.openxmlformats-officedocument.';
  const contentTypes = (overrides) => HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' +
    '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>' +
    Object.entries({ mp4: 'video/mp4', webm: 'video/webm', mp3: 'audio/mpeg', wav: 'audio/wav', ogg: 'audio/ogg', m4a: 'audio/mp4' }).map(([e, m]) => `<Default Extension="${e}" ContentType="${m}"/>`).join('') +
    Object.entries(MIME).map(([e, m]) => `<Default Extension="${e}" ContentType="${m}"/>`).join('') +
    overrides.map(([p, t]) => `<Override PartName="/${p}" ContentType="${t.startsWith('application/') ? t : OFFICE + t + '+xml'}"/>`).join('') +
    '</Types>';

  function base(zip, mainPart, title) {
    zip.file('_rels/.rels', relsXml([
      { id: 'rId1', type: 'officeDocument', target: mainPart },
      { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' },
    ]));
    zip.file('docProps/core.xml', HEAD + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
      `<dc:title>${esc(title)}</dc:title><dc:creator>Office Suite</dc:creator></cp:coreProperties>`);
    return ['docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'];
  }
  const generate = (zip) => zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

  // ---------- Couleurs et thème ----------
  async function themeColors(zip, p) {
    const out = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
    const root = p ? await xml(zip, p) : null;
    for (const c of kids(all(root, 'clrScheme')[0])) {
      const v = c.firstElementChild;
      const hex = attr(v, 'lastClr') || attr(v, 'val');
      if (/^[0-9A-F]{6}$/i.test(hex || '')) out[c.localName] = hex;
    }
    return out;
  }
  // Applique les nuances DrawingML / SpreadsheetML (éclaircir, assombrir)
  function shade(hex, { lumMod = 1, lumOff = 0, tint = 0 } = {}) {
    let [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
    const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min;
    let hue = 0, l = (max + min) / 2;
    const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
    if (d) hue = max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    l = l * lumMod + lumOff;
    if (tint > 0) l = l * (1 - tint) + tint; else if (tint < 0) l *= 1 + tint;
    l = Math.max(0, Math.min(1, l));
    const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs((hue % 2) - 1)), m = l - c / 2;
    [r, g, b] = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(hue) % 6];
    return [r, g, b].map((v) => Math.round((v + m) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  // Couleur CSS quelconque -> RRGGBB (ou null si transparente)
  function hexOf(css) {
    if (!css || css === 'transparent') return null;
    if (/^#[0-9a-f]{6}$/i.test(css)) return css.slice(1).toUpperCase();
    if (/^#[0-9a-f]{3}$/i.test(css)) return css.slice(1).split('').map((c) => c + c).join('').toUpperCase();
    let m = /rgba?\(\s*(\d+)[, ]+(\d+)[, ]+(\d+)(?:[,/ ]+([\d.]+))?/.exec(css);
    if (!m) {
      const ctx = document.createElement('canvas').getContext('2d');
      ctx.fillStyle = '#010203';
      ctx.fillStyle = css;
      return ctx.fillStyle === '#010203' ? null : hexOf(ctx.fillStyle);
    }
    if (m[4] !== undefined && +m[4] === 0) return null;
    return [m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase();
  }

  return { HEAD, XMLNS_R, REL, esc, parseXml, kids, kid, all, attr, rattr, num, load, text, xml, rels, resolve, dataURL, parseDataURL, relsXml, contentTypes, base, generate, themeColors, shade, hexOf };
})();
