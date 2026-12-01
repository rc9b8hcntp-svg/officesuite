'use strict';
// Moteur de formules : analyse, calcul, déplacement des références et formats de nombres.
const FX = (() => {
  class Err { constructor(code) { this.code = code; } toString() { return this.code; } }
  const E = { div: '#DIV/0!', val: '#VALUE!', ref: '#REF!', name: '#NAME?', na: '#N/A', num: '#NUM!', cycle: '#CYCLE!', nul: '#NULL!', spill: '#SPILL!', calc: '#CALC!' };
  const fail = (code) => { throw new Err(code); };

  // ---------- Références ----------
  const colName = (c) => { let s = ''; for (c += 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
  const colIndex = (s) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const addr = (r, c) => colName(c) + (r + 1);
  const MAXR = 1048575, MAXC = 16383;
  function parseRef(s) {
    const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(s);
    return m ? { c: colIndex(m[2]), r: +m[4] - 1, ac: !!m[1], ar: !!m[3] } : null;
  }
  function parseRange(s) {
    const [a, b] = String(s).replace(/\$/g, '').split(':').map(parseRef);
    if (!a) return null;
    const z = b || a;
    return { r1: Math.min(a.r, z.r), c1: Math.min(a.c, z.c), r2: Math.max(a.r, z.r), c2: Math.max(a.c, z.c) };
  }
  const quoteSheet = (n) => (/^[A-Za-z_À-ÿ][\wÀ-ÿ.]*$/.test(n) && !parseRef(n) ? n : `'${n.replace(/'/g, "''")}'`);

  // ---------- Noms français ----------
  const FR = {
    SOMME: 'SUM', MOYENNE: 'AVERAGE', SI: 'IF', NB: 'COUNT', NBVAL: 'COUNTA', 'NB.VIDE': 'COUNTBLANK', 'NB.SI': 'COUNTIF', 'NB.SI.ENS': 'COUNTIFS', 'SOMME.SI': 'SUMIF', 'SOMME.SI.ENS': 'SUMIFS', 'MOYENNE.SI': 'AVERAGEIF', 'MOYENNE.SI.ENS': 'AVERAGEIFS', 'MAX.SI.ENS': 'MAXIFS', 'MIN.SI.ENS': 'MINIFS', SOMMEPROD: 'SUMPRODUCT', PRODUIT: 'PRODUCT', 'SOMME.CARRES': 'SUMSQ',
    ARRONDI: 'ROUND', 'ARRONDI.SUP': 'ROUNDUP', 'ARRONDI.INF': 'ROUNDDOWN', ENT: 'INT', TRONQUE: 'TRUNC', PLAFOND: 'CEILING', PLANCHER: 'FLOOR', RACINE: 'SQRT', PUISSANCE: 'POWER', MOD: 'MOD', ABS: 'ABS', SIGNE: 'SIGN', PAIR: 'EVEN', IMPAIR: 'ODD', ALEA: 'RAND', 'ALEA.ENTRE.BORNES': 'RANDBETWEEN', FACT: 'FACT', COMBIN: 'COMBIN', PGCD: 'GCD', PPCM: 'LCM', LN: 'LN', LOG: 'LOG', LOG10: 'LOG10', EXP: 'EXP', PI: 'PI', QUOTIENT: 'QUOTIENT', 'ARRONDI.AU.MULTIPLE': 'MROUND',
    ET: 'AND', OU: 'OR', NON: 'NOT', OUX: 'XOR', VRAI: 'TRUE', FAUX: 'FALSE', SIERREUR: 'IFERROR', 'SI.NON.DISP': 'IFNA', 'SI.CONDITIONS': 'IFS', 'SI.MULTIPLE': 'SWITCH', CHOISIR: 'CHOOSE',
    ESTVIDE: 'ISBLANK', ESTNUM: 'ISNUMBER', ESTTEXTE: 'ISTEXT', ESTERREUR: 'ISERROR', ESTERR: 'ISERR', ESTNA: 'ISNA', ESTLOGIQUE: 'ISLOGICAL', ESTNONTEXTE: 'ISNONTEXT', 'EST.PAIR': 'ISEVEN', 'EST.IMPAIR': 'ISODD', NA: 'NA', N: 'N', T: 'T',
    MIN: 'MIN', MAX: 'MAX', MEDIANE: 'MEDIAN', MODE: 'MODE', ECARTYPE: 'STDEV', 'ECARTYPE.STANDARD': 'STDEV.S', ECARTYPEP: 'STDEVP', VAR: 'VAR', 'VAR.P': 'VARP', 'GRANDE.VALEUR': 'LARGE', 'PETITE.VALEUR': 'SMALL', RANG: 'RANK', 'MOYENNE.GEOMETRIQUE': 'GEOMEAN', CENTILE: 'PERCENTILE', QUARTILE: 'QUARTILE', 'COEFFICIENT.CORRELATION': 'CORREL', PENTE: 'SLOPE', 'ORDONNEE.ORIGINE': 'INTERCEPT', PREVISION: 'FORECAST',
    CONCATENER: 'CONCATENATE', CONCAT: 'CONCAT', 'JOINDRE.TEXTE': 'TEXTJOIN', GAUCHE: 'LEFT', DROITE: 'RIGHT', STXT: 'MID', NBCAR: 'LEN', MAJUSCULE: 'UPPER', MINUSCULE: 'LOWER', NOMPROPRE: 'PROPER', SUPPRESPACE: 'TRIM', SUBSTITUE: 'SUBSTITUTE', REMPLACER: 'REPLACE', CHERCHE: 'SEARCH', TROUVE: 'FIND', REPT: 'REPT', TEXTE: 'TEXT', CNUM: 'VALUE', EXACT: 'EXACT', CAR: 'CHAR', CODE: 'CODE', EPURAGE: 'CLEAN',
    RECHERCHEV: 'VLOOKUP', RECHERCHEH: 'HLOOKUP', RECHERCHEX: 'XLOOKUP', RECHERCHE: 'LOOKUP', INDEX: 'INDEX', EQUIV: 'MATCH', EQUIVX: 'XMATCH', LIGNE: 'ROW', COLONNE: 'COLUMN', LIGNES: 'ROWS', COLONNES: 'COLUMNS', DECALER: 'OFFSET', INDIRECT: 'INDIRECT',
    AUJOURDHUI: 'TODAY', MAINTENANT: 'NOW', DATE: 'DATE', ANNEE: 'YEAR', MOIS: 'MONTH', JOUR: 'DAY', HEURE: 'HOUR', MINUTE: 'MINUTE', SECONDE: 'SECOND', TEMPS: 'TIME', JOURSEM: 'WEEKDAY', 'NO.SEMAINE': 'WEEKNUM', JOURS: 'DAYS', 'MOIS.DECALER': 'EDATE', 'FIN.MOIS': 'EOMONTH', 'NB.JOURS.OUVRES': 'NETWORKDAYS', 'SERIE.JOUR.OUVRE': 'WORKDAY', DATEDIF: 'DATEDIF', DATEVAL: 'DATEVALUE',
    TRANSPOSE: 'TRANSPOSE', FILTRE: 'FILTER', TRIER: 'SORT', TRIERPAR: 'SORTBY', UNIQUE: 'UNIQUE', 'TABLEAU.ALEAT': 'RANDARRAY', 'ASSEMB.V': 'VSTACK', 'ASSEMB.H': 'HSTACK', PRENDRE: 'TAKE', EXCLURE: 'DROP', CHOISIRLIGNES: 'CHOOSEROWS', CHOISIRCOLS: 'CHOOSECOLS', DANSCOL: 'TOCOL', DANSLIGNE: 'TOROW', 'TEXTE.AVANT': 'TEXTBEFORE', 'TEXTE.APRES': 'TEXTAFTER', 'FRACTIONNER.TEXTE': 'TEXTSPLIT',
    ROMAIN: 'ROMAN', ARABE: 'ARABIC', CTXT: 'FIXED', EURO: 'DOLLAR', VALEURNOMBRE: 'NUMBERVALUE', UNICAR: 'UNICHAR', CONVERSION: 'CONVERT', FREQUENCE: 'FREQUENCY', PRODUITMAT: 'MMULT', DETERMAT: 'MDETERM', INVERSEMAT: 'MINVERSE', ADRESSE: 'ADDRESS', LIEN_HYPERTEXTE: 'HYPERLINK', ESTREF: 'ISREF', ESTFORMULE: 'ISFORMULA', 'TYPE.ERREUR': 'ERROR.TYPE', AGREGAT: 'AGGREGATE',
    'MOYENNE.HARMONIQUE': 'HARMEAN', 'MOYENNE.REDUITE': 'TRIMMEAN', 'ECART.MOYEN': 'AVEDEV', 'SOMME.CARRES.ECARTS': 'DEVSQ', 'COEFFICIENT.ASYMETRIE': 'SKEW', 'COEFFICIENT.DETERMINATION': 'RSQ', 'LOI.NORMALE.N': 'NORM.DIST', 'LOI.NORMALE.INVERSE.N': 'NORM.INV', 'LOI.NORMALE.STANDARD.N': 'NORM.S.DIST', 'LOI.NORMALE.STANDARD.INVERSE.N': 'NORM.S.INV', 'LOI.BINOMIALE.N': 'BINOM.DIST', 'LOI.POISSON.N': 'POISSON.DIST', 'CENTREE.REDUITE': 'STANDARDIZE', TENDANCE: 'TREND',
    BINDEC: 'BIN2DEC', DECBIN: 'DEC2BIN', HEXDEC: 'HEX2DEC', DECHEX: 'DEC2HEX', OCTDEC: 'OCT2DEC', DECOCT: 'DEC2OCT',
    INTPER: 'IPMT', PRINCPER: 'PPMT', TAUX: 'RATE', AMORLIN: 'SLN', AMORDEG: 'SYD', DDB: 'DDB', DB: 'DB', 'TAUX.EFFECTIF': 'EFFECT', 'TAUX.NOMINAL': 'NOMINAL', 'VAN.PAIEMENTS': 'XNPV', 'TRI.PAIEMENTS': 'XIRR', TRIM: 'MIRR', JOURS360: 'DAYS360', 'NO.SEMAINE.ISO': 'ISOWEEKNUM', TEMPSVAL: 'TIMEVALUE', 'FRACTION.ANNEE': 'YEARFRAC',
    BDSOMME: 'DSUM', BDMOYENNE: 'DAVERAGE', BDNB: 'DCOUNT', BDNBVAL: 'DCOUNTA', BDMAX: 'DMAX', BDMIN: 'DMIN', BDPRODUIT: 'DPRODUCT', BDLIRE: 'DGET',
    VPM: 'PMT', VC: 'FV', VA: 'PV', NPM: 'NPER', VAN: 'NPV', TRI: 'IRR', 'SOUS.TOTAL': 'SUBTOTAL',
  };
  const EN_TO_FR = Object.fromEntries(Object.entries(FR).map(([f, e]) => [e, f]));
  const FR_ERR = { '#VALEUR!': E.val, '#NOM?': E.name, '#NOMBRE!': E.num, '#NUL!': E.nul, '#PROPAGATION!': E.spill };
  const ERR_FR = Object.fromEntries(Object.entries(FR_ERR).map(([f, e]) => [e, f]));
  const showError = (code) => ERR_FR[code] || code;

  // ---------- Découpage ----------
  const SHEET = "(?:'(?:[^']|'')+'|[A-Za-z_À-ÿ][\\wÀ-ÿ.]*)!";
  const CELL = '\\$?[A-Za-z]{1,3}\\$?\\d+';
  const PATTERNS = [
    ['ws', /^\s+/],
    ['str', /^"(?:[^"]|"")*"/],
    ['err', /^#(?:REF!|DIV\/0!|VALUE!|VALEUR!|NAME\?|NOM\?|N\/A|NUM!|NOMBRE!|NULL!|NUL!|CYCLE!|SPILL!|PROPAGATION!|CALC!)/],
    ['ref', new RegExp(`^(?:${SHEET})?(?:${CELL}(?::${CELL})?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d+:\\$?\\d+)(?![\\wÀ-ÿ(!])`)],
    ['func', /^[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*(?=\()/],
    ['num', /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/],
    ['name', /^[A-Za-zÀ-ÿ_\\][\wÀ-ÿ.]*/],
    ['op', /^(?:<>|<=|>=|[-+*/^&=<>%():,;{}])/],
  ];
  function tokenize(src) {
    const out = [];
    let s = src;
    while (s) {
      let found = false;
      for (const [type, re] of PATTERNS) {
        const m = re.exec(s);
        if (m) { out.push({ type, v: m[0] }); s = s.slice(m[0].length); found = true; break; }
      }
      if (!found) fail(E.name);
    }
    return out;
  }
  const join = (toks) => toks.map((t) => t.v).join('');
  const plain = (name) => name.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, '').normalize('NFD').replace(/[̀-ͯ]/g, '');

  // Formule saisie (française ou anglaise) -> forme enregistrée dans les fichiers (anglaise)
  function fromLocal(input) {
    const bare = input.replace(/"(?:[^"]|"")*"/g, '""');
    const french = bare.includes(';') || (/\d,\d/.test(bare) && !bare.includes('('));
    let s = input;
    // En saisie française, la virgule entre deux chiffres est décimale
    if (french) s = s.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : p.replace(/(\d),(?=\d)/g, '$1.'))).join('');
    let toks;
    try { toks = tokenize(s); } catch (e) { return input; }
    let braces = 0;
    for (const t of toks) {
      if (t.v === '{') braces++;
      if (t.v === '}') braces--;
      if (t.type === 'func') { const n = plain(t.v); t.v = n === 'TRIM' && !french ? 'TRIM' : FR[n] || n; }
      else if (t.type === 'op' && t.v === ';' && !braces) t.v = ',';
      else if (t.type === 'name' && /^(VRAI|FAUX|TRUE|FALSE)$/i.test(t.v)) t.v = /^(VRAI|TRUE)$/i.test(t.v) ? 'TRUE' : 'FALSE';
      else if (t.type === 'err' && FR_ERR[t.v]) t.v = FR_ERR[t.v];
      else if (t.type === 'ref') t.v = t.v.replace(/(\$?[a-z]+\$?\d*)(?=$|:)/g, (x) => x.toUpperCase());
    }
    return join(toks);
  }
  function toLocal(f) {
    let toks;
    try { toks = tokenize(f); } catch (e) { return f; }
    for (const t of toks) {
      if (t.type === 'func') { const n = plain(t.v); t.v = EN_TO_FR[n] || n; }
      else if (t.v === ',' && t.type === 'op') t.v = ';';
      else if (t.type === 'num') t.v = t.v.replace('.', ',');
      else if (t.type === 'name' && t.v === 'TRUE') t.v = 'VRAI';
      else if (t.type === 'name' && t.v === 'FALSE') t.v = 'FAUX';
      else if (t.type === 'err') t.v = showError(t.v);
    }
    return join(toks);
  }

  const splitSheet = (text) => {
    const i = text.lastIndexOf('!');
    if (i < 0) return { sheet: null, rest: text };
    let sheet = text.slice(0, i);
    if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    return { sheet, rest: text.slice(i + 1) };
  };
  function refBounds(text) {
    const { sheet, rest } = splitSheet(text);
    const parts = rest.split(':');
    const part = (p, end) => {
      const cell = parseRef(p);
      if (cell) return cell;
      const x = p.replace(/\$/g, '');
      return /^\d+$/.test(x) ? { r: +x - 1, c: end ? MAXC : 0 } : { r: end ? MAXR : 0, c: colIndex(x) };
    };
    const a = part(parts[0], false), b = parts[1] ? part(parts[1], true) : a;
    return { sheet, r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c), single: parts.length === 1 };
  }

  // Réécrit chaque référence d'une formule
  function mapRefs(f, fn) {
    let toks;
    try { toks = tokenize(f); } catch (e) { return f; }
    for (const t of toks) {
      if (t.type !== 'ref') continue;
      const { sheet, rest } = splitSheet(t.v);
      const prefix = t.v.slice(0, t.v.length - rest.length);
      let broken = false;
      const parts = rest.split(':').map((p) => {
        const m = /^(\$?)([A-Za-z]*)(\$?)(\d*)$/.exec(p);
        let col = m[2] ? colIndex(m[2]) : null, row = m[4] ? +m[4] - 1 : null;
        let ac = !!m[1], ar = !!m[3];
        if (col === null) { ar = ar || ac; ac = false; }
        const res = fn({ sheet, r: row, c: col, ar, ac });
        if (!res || (res.r !== null && (res.r < 0 || res.r > MAXR)) || (res.c !== null && (res.c < 0 || res.c > MAXC))) { broken = true; return ''; }
        return (res.c === null ? '' : (ac ? '$' : '') + colName(res.c)) + (res.r === null ? '' : (ar ? '$' : '') + (res.r + 1));
      });
      t.v = broken ? E.ref : prefix + parts.join(':');
    }
    return join(toks);
  }
  // Copier / recopier : seules les références relatives bougent
  const shift = (f, dr, dc) => mapRefs(f, (x) => ({ r: x.r === null || x.ar ? x.r : x.r + dr, c: x.c === null || x.ac ? x.c : x.c + dc }));
  // Insertion (count > 0) ou suppression (count < 0) de lignes / colonnes dans la feuille « target »
  function adjust(f, own, target, axis, at, count) {
    return mapRefs(f, (x) => {
      if ((x.sheet || own).toLowerCase() !== target.toLowerCase() || x[axis] === null) return x;
      let v = x[axis];
      if (count > 0) { if (v >= at) v += count; }
      else if (v >= at - count) v += count;
      else if (v >= at) return null;
      return { ...x, [axis]: v };
    });
  }

  // ---------- Analyse ----------
  const cache = new Map();
  function parse(f) {
    if (cache.has(f)) return cache.get(f);
    const toks = tokenize(f).filter((t) => t.type !== 'ws');
    let i = 0;
    const peek = () => toks[i];
    const is = (...v) => toks[i] && toks[i].type === 'op' && v.includes(toks[i].v);
    const eat = (v) => { if (!is(v)) fail(E.name); i++; };
    const binary = (next, ops) => () => {
      let left = next();
      while (is(...ops)) { const op = toks[i++].v; left = { k: 'bin', op, a: left, b: next() }; }
      return left;
    };
    const primary = () => {
      const t = toks[i++];
      if (!t) fail(E.name);
      if (t.type === 'num') return { k: 'lit', v: parseFloat(t.v) };
      if (t.type === 'str') return { k: 'lit', v: t.v.slice(1, -1).replace(/""/g, '"') };
      if (t.type === 'err') return { k: 'err', v: t.v };
      if (t.type === 'ref') return { k: 'ref', v: refBounds(t.v) };
      if (t.type === 'name') {
        const u = t.v.toUpperCase();
        if (u === 'TRUE' || u === 'VRAI') return { k: 'lit', v: true };
        if (u === 'FALSE' || u === 'FAUX') return { k: 'lit', v: false };
        return { k: 'name', v: u };
      }
      if (t.type === 'func') {
        eat('(');
        const args = [];
        if (!is(')')) {
          for (;;) {
            args.push(is(',', ';', ')') ? { k: 'lit', v: null } : expr());
            if (is(',', ';')) { i++; continue; }
            break;
          }
        }
        eat(')');
        const n = plain(t.v);
        return { k: 'call', name: n === 'TRIM' ? 'TRIM' : FR[n] || n, args };
      }
      if (t.v === '(') { const e = expr(); eat(')'); return e; }
      if (t.v === '{') {
        const rows = [[]];
        while (!is('}')) {
          rows[rows.length - 1].push(unary());
          if (is(';')) { i++; rows.push([]); } else if (is(',')) i++; else break;
        }
        eat('}');
        return { k: 'array', rows };
      }
      return fail(E.name);
    };
    const percent = () => { let e = primary(); while (is('%')) { i++; e = { k: 'pct', a: e }; } return e; };
    const unary = () => {
      if (is('-', '+')) { const op = toks[i++].v; return { k: 'un', op, a: unary() }; }
      return percent();
    };
    const power = binary(unary, ['^']);
    const mul = binary(power, ['*', '/']);
    const add = binary(mul, ['+', '-']);
    const cat = binary(add, ['&']);
    const expr = binary(cat, ['=', '<>', '<', '>', '<=', '>=']);
    const ast = expr();
    if (peek()) fail(E.name);
    cache.set(f, ast);
    return ast;
  }

  // ---------- Conversions ----------
  const isRange = (v) => v !== null && typeof v === 'object' && Array.isArray(v.rows);
  const scalar = (v) => {
    if (isRange(v)) { if (v.rows.length === 1 && v.rows[0].length === 1) v = v.rows[0][0]; else fail(E.val); }
    if (v instanceof Err) throw v;
    return v;
  };
  const EPOCH = Date.UTC(1899, 11, 30);
  const toSerial = (y, m, d) => (Date.UTC(y, m, d) - EPOCH) / 864e5;
  const fromSerial = (n) => new Date(EPOCH + Math.round(n * 864e5));
  function parseNumber(s) {
    const t = String(s).trim().replace(/[\s  ]/g, '');
    if (!t) return null;
    let m = /^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/.exec(t);
    if (m) { const y = m[3].length === 2 ? 2000 + +m[3] : +m[3]; return +m[2] <= 12 && +m[1] <= 31 ? toSerial(y, +m[2] - 1, +m[1]) : null; }
    m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(t);
    if (m) return toSerial(+m[1], +m[2] - 1, +m[3]);
    m = /^(\d{1,2}):(\d\d)(?::(\d\d))?$/.exec(t);
    if (m) return (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400;
    const u = t.replace(',', '.').replace(/[€$]$/, '');
    if (/^[+-]?(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?%?$/i.test(u)) return u.endsWith('%') ? parseFloat(u) / 100 : parseFloat(u);
    return null;
  }
  const n = (v) => {
    v = scalar(v);
    if (v === null) return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    const x = parseNumber(v);
    return x === null ? fail(E.val) : x;
  };
  const str = (v) => { v = scalar(v); return v === null ? '' : typeof v === 'boolean' ? (v ? 'VRAI' : 'FAUX') : typeof v === 'number' ? String(+v.toPrecision(15)).replace('.', ',') : String(v); };
  const bool = (v) => { v = scalar(v); if (typeof v === 'string') { if (/^(vrai|true)$/i.test(v)) return true; if (/^(faux|false)$/i.test(v)) return false; fail(E.val); } return !!v; };
  const flat = (v) => (isRange(v) ? v.rows.flat() : [v]);
  const matrix = (v) => (isRange(v) ? v.rows : [[v]]);
  // Nombres d'une liste d'arguments : dans une plage, le texte et les vides sont ignorés
  const nums = (args) => {
    const out = [];
    for (const a of args) {
      if (isRange(a)) { for (const row of a.rows) for (const v of row) { if (v instanceof Err) throw v; if (typeof v === 'number') out.push(v); } }
      else if (a !== null) out.push(n(a));
    }
    return out;
  };
  const sum = (a) => a.reduce((x, y) => x + y, 0);
  const mean = (a) => (a.length ? sum(a) / a.length : fail(E.div));
  const variance = (a, sample) => { if (a.length < (sample ? 2 : 1)) fail(E.div); const m = mean(a); return sum(a.map((x) => (x - m) ** 2)) / (a.length - (sample ? 1 : 0)); };
  const median = (a) => { if (!a.length) fail(E.num); const s = [...a].sort((x, y) => x - y); const h = s.length >> 1; return s.length % 2 ? s[h] : (s[h - 1] + s[h]) / 2; };
  const percentile = (a, p) => { if (!a.length || p < 0 || p > 1) fail(E.num); const s = [...a].sort((x, y) => x - y); const k = (s.length - 1) * p; const f = Math.floor(k); return s[f] + (s[Math.min(f + 1, s.length - 1)] - s[f]) * (k - f); };
  const round = (x, d, mode = Math.round) => { const p = 10 ** Math.trunc(d); const v = Math.abs(x) * p; return (Math.sign(x) * mode(+v.toPrecision(15))) / p; };
  function compare(a, b) {
    if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
    if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
    const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (rank(a) !== rank(b)) return rank(a) - rank(b);
    if (typeof a === 'string') return a.localeCompare(b, 'fr', { sensitivity: 'accent' });
    return a === b ? 0 : a < b ? -1 : 1;
  }
  const wildcard = (p) => new RegExp('^' + p.split(/([*?])/).map((s) => (s === '*' ? '.*' : s === '?' ? '.' : s.replace(/[.+^${}()|[\]\\]/g, '\\$&'))).join('') + '$', 'i');
  // Critère de NB.SI, SOMME.SI… : ">5", "<>x", "ab*"
  function criterion(c) {
    c = scalar(c);
    if (typeof c !== 'string') return (v) => v === c || (typeof c === 'number' && typeof v === 'string' && parseNumber(v) === c);
    const m = /^(<>|<=|>=|=|<|>)?(.*)$/s.exec(c);
    const op = m[1] || '=';
    const num_ = parseNumber(m[2]);
    const re = wildcard(m[2]);
    const equal = (v) => (m[2] === '' ? v === null || v === '' : num_ !== null && typeof v === 'number' ? v === num_ : typeof v === 'string' && re.test(v));
    if (op === '=') return equal;
    if (op === '<>') return (v) => !equal(v);
    return (v) => {
      const target = num_ !== null ? num_ : m[2];
      if (v === null || typeof v !== typeof target) return false;
      const d = compare(v, target);
      return op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0;
    };
  }
  function matching(pairs) {
    const first = flat(pairs[0][0]);
    const keep = first.map(() => true);
    for (const [range, crit] of pairs) {
      const vals = flat(range);
      if (vals.length !== first.length) fail(E.val);
      const test = criterion(crit);
      vals.forEach((v, i) => { if (keep[i] && !test(v)) keep[i] = false; });
    }
    return keep.map((k, i) => (k ? i : -1)).filter((i) => i >= 0);
  }
  const pairsOf = (a) => { const out = []; for (let i = 0; i + 1 < a.length; i += 2) out.push([a[i], a[i + 1]]); return out; };
  const pick = (range, idx) => { const v = flat(range); return idx.map((i) => v[i]).filter((x) => typeof x === 'number'); };
  // Position d'une valeur : mode 0 exact, 1 plus grand <= x, -1 plus petit >= x
  function position(list, x, mode) {
    x = scalar(x);
    if (mode === 0) {
      const re = typeof x === 'string' && /[*?]/.test(x) ? wildcard(x) : null;
      return list.findIndex((v) => (re ? typeof v === 'string' && re.test(v) : v !== null && typeof v === typeof x && compare(v, x) === 0));
    }
    let best = -1;
    for (let i = 0; i < list.length; i++) {
      const v = list[i];
      if (v === null || typeof v !== typeof x) continue;
      const d = compare(v, x);
      if (d === 0) return i;
      if ((mode > 0 ? d < 0 : d > 0) && (best < 0 || compare(v, list[best]) * mode >= 0)) best = i;
    }
    return best;
  }
  const ymdParts = (v) => { const d = fromSerial(Math.floor(n(v) + 1e-9)); return [d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCDay()]; };
  const clock = (v) => Math.round((n(v) % 1) * 86400);
  const now = () => { const d = new Date(); return toSerial(d.getFullYear(), d.getMonth(), d.getDate()) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; };
  const addMonths = (v, months, end) => { const [y, m, d] = ymdParts(v); const t = m + Math.trunc(months); const last = new Date(Date.UTC(y, t + 1, 0)).getUTCDate(); return toSerial(y, t, end ? last : Math.min(d, last)); };
  const workday = (serial, holidays) => { const day = fromSerial(serial).getUTCDay(); return day !== 0 && day !== 6 && !holidays.includes(serial); };
  const fact = (x) => { if (x < 0 || x > 170) fail(E.num); let r = 1; for (let i = 2; i <= x; i++) r *= i; return r; };
  const gcd = (a, b) => (b ? gcd(b, a % b) : Math.abs(a));
  const finite = (x) => (Number.isFinite(x) ? x : fail(E.num));
  const xy = (ys, xs) => {
    const a = flat(ys), b = flat(xs), p = [];
    a.forEach((y, i) => { if (typeof y === 'number' && typeof b[i] === 'number') p.push([b[i], y]); });
    if (p.length < 2) fail(E.div);
    const mx = mean(p.map((q) => q[0])), my = mean(p.map((q) => q[1]));
    const sxy = sum(p.map(([x, y]) => (x - mx) * (y - my))), sxx = sum(p.map(([x]) => (x - mx) ** 2)), syy = sum(p.map(([, y]) => (y - my) ** 2));
    return { mx, my, sxy, sxx, syy };
  };

  // ---------- Fonctions ----------
  const F = {
    SUM: (...a) => sum(nums(a)), AVERAGE: (...a) => mean(nums(a)), MIN: (...a) => { const x = nums(a); return x.length ? x.reduce((p, q) => Math.min(p, q)) : 0; }, MAX: (...a) => { const x = nums(a); return x.length ? x.reduce((p, q) => Math.max(p, q)) : 0; },
    COUNT: (...a) => a.flatMap(flat).filter((v) => typeof v === 'number').length, COUNTA: (...a) => a.flatMap(flat).filter((v) => v !== null && v !== '').length, COUNTBLANK: (r) => flat(r).filter((v) => v === null || v === '').length,
    PRODUCT: (...a) => nums(a).reduce((x, y) => x * y, 1), SUMSQ: (...a) => sum(nums(a).map((x) => x * x)),
    SUMPRODUCT: (...a) => { const l = a.map(flat); if (l.some((x) => x.length !== l[0].length)) fail(E.val); return sum(l[0].map((_, i) => l.reduce((p, x) => p * (typeof x[i] === 'number' ? x[i] : 0), 1))); },
    COUNTIF: (r, c) => matching([[r, c]]).length, COUNTIFS: (...a) => matching(pairsOf(a)).length,
    SUMIF: (r, c, s) => sum(pick(s ?? r, matching([[r, c]]))), SUMIFS: (s, ...a) => sum(pick(s, matching(pairsOf(a)))),
    AVERAGEIF: (r, c, s) => mean(pick(s ?? r, matching([[r, c]]))), AVERAGEIFS: (s, ...a) => mean(pick(s, matching(pairsOf(a)))),
    MAXIFS: (s, ...a) => F.MAX(...pick(s, matching(pairsOf(a)))), MINIFS: (s, ...a) => F.MIN(...pick(s, matching(pairsOf(a)))),
    MEDIAN: (...a) => median(nums(a)),
    MODE: (...a) => { const c = new Map(); for (const x of nums(a)) c.set(x, (c.get(x) || 0) + 1); const best = [...c].sort((x, y) => y[1] - x[1])[0]; return best && best[1] > 1 ? best[0] : fail(E.na); },
    STDEV: (...a) => Math.sqrt(variance(nums(a), true)), 'STDEV.S': (...a) => Math.sqrt(variance(nums(a), true)), STDEVP: (...a) => Math.sqrt(variance(nums(a), false)), 'STDEV.P': (...a) => Math.sqrt(variance(nums(a), false)),
    VAR: (...a) => variance(nums(a), true), 'VAR.S': (...a) => variance(nums(a), true), VARP: (...a) => variance(nums(a), false), 'VAR.P': (...a) => variance(nums(a), false),
    LARGE: (r, k) => [...nums([r])].sort((x, y) => y - x)[n(k) - 1] ?? fail(E.num), SMALL: (r, k) => [...nums([r])].sort((x, y) => x - y)[n(k) - 1] ?? fail(E.num),
    RANK: (v, r, order = 0) => { const x = n(v), l = nums([r]); if (!l.includes(x)) fail(E.na); return 1 + l.filter((y) => (n(order) ? y < x : y > x)).length; },
    GEOMEAN: (...a) => { const l = nums(a); if (!l.length || l.some((x) => x <= 0)) fail(E.num); return Math.exp(mean(l.map(Math.log))); },
    PERCENTILE: (r, p) => percentile(nums([r]), n(p)), QUARTILE: (r, q) => percentile(nums([r]), n(q) / 4),
    CORREL: (a, b) => { const s = xy(a, b); return s.sxx && s.syy ? s.sxy / Math.sqrt(s.sxx * s.syy) : fail(E.div); },
    SLOPE: (y, x) => { const s = xy(y, x); return s.sxx ? s.sxy / s.sxx : fail(E.div); }, INTERCEPT: (y, x) => { const s = xy(y, x); return s.sxx ? s.my - (s.sxy / s.sxx) * s.mx : fail(E.div); },
    FORECAST: (v, y, x) => F.INTERCEPT(y, x) + F.SLOPE(y, x) * n(v),

    ROUND: (x, d = 0) => round(n(x), n(d)), ROUNDUP: (x, d = 0) => round(n(x), n(d), Math.ceil), ROUNDDOWN: (x, d = 0) => round(n(x), n(d), Math.floor), TRUNC: (x, d = 0) => round(n(x), n(d), Math.floor),
    INT: (x) => Math.floor(n(x)), CEILING: (x, s = 1) => (n(s) ? Math.ceil(n(x) / n(s)) * n(s) : 0), FLOOR: (x, s = 1) => (n(s) ? Math.floor(n(x) / n(s)) * n(s) : fail(E.div)), MROUND: (x, s) => (n(s) ? Math.round(n(x) / n(s)) * n(s) : 0),
    SQRT: (x) => finite(Math.sqrt(n(x))), POWER: (x, y) => finite(n(x) ** n(y)), EXP: (x) => finite(Math.exp(n(x))), LN: (x) => finite(Math.log(n(x))), LOG10: (x) => finite(Math.log10(n(x))), LOG: (x, b = 10) => finite(Math.log(n(x)) / Math.log(n(b))),
    ABS: (x) => Math.abs(n(x)), SIGN: (x) => Math.sign(n(x)), MOD: (a, b) => { const y = n(b); if (!y) fail(E.div); return n(a) - y * Math.floor(n(a) / y); }, QUOTIENT: (a, b) => (n(b) ? Math.trunc(n(a) / n(b)) : fail(E.div)),
    EVEN: (x) => Math.sign(n(x)) * Math.ceil(Math.abs(n(x)) / 2) * 2, ODD: (x) => (Math.sign(n(x)) || 1) * (Math.ceil((Math.abs(n(x)) + 1) / 2) * 2 - 1),
    PI: () => Math.PI, SIN: (x) => Math.sin(n(x)), COS: (x) => Math.cos(n(x)), TAN: (x) => Math.tan(n(x)), ASIN: (x) => finite(Math.asin(n(x))), ACOS: (x) => finite(Math.acos(n(x))), ATAN: (x) => Math.atan(n(x)), ATAN2: (x, y) => Math.atan2(n(y), n(x)), RADIANS: (x) => (n(x) * Math.PI) / 180, DEGREES: (x) => (n(x) * 180) / Math.PI,
    RAND: () => Math.random(), RANDBETWEEN: (a, b) => Math.floor(Math.random() * (n(b) - n(a) + 1)) + n(a),
    FACT: (x) => fact(Math.trunc(n(x))), COMBIN: (a, b) => Math.round(fact(n(a)) / (fact(n(b)) * fact(n(a) - n(b)))), GCD: (...a) => nums(a).reduce(gcd, 0), LCM: (...a) => nums(a).reduce((x, y) => (x && y ? Math.abs(x * y) / gcd(x, y) : 0), 1),

    AND: (...a) => a.flatMap(flat).filter((v) => v !== null).every(bool), OR: (...a) => a.flatMap(flat).filter((v) => v !== null).some(bool), XOR: (...a) => a.flatMap(flat).filter(bool).length % 2 === 1, NOT: (x) => !bool(x), TRUE: () => true, FALSE: () => false, NA: () => fail(E.na),

    CONCATENATE: (...a) => a.map(str).join(''), CONCAT: (...a) => a.flatMap(flat).map(str).join(''), TEXTJOIN: (sep, skip, ...a) => a.flatMap(flat).map(str).filter((s) => !bool(skip) || s !== '').join(str(sep)),
    LEFT: (s, k = 1) => str(s).slice(0, Math.max(0, n(k))), RIGHT: (s, k = 1) => { const t = str(s); return t.slice(Math.max(0, t.length - n(k))); }, MID: (s, a, k) => { if (n(a) < 1 || n(k) < 0) fail(E.val); return str(s).substr(n(a) - 1, n(k)); },
    LEN: (s) => str(s).length, UPPER: (s) => str(s).toUpperCase(), LOWER: (s) => str(s).toLowerCase(), PROPER: (s) => str(s).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, p, c) => p + c.toUpperCase()), TRIM: (s) => str(s).trim().replace(/ +/g, ' '), CLEAN: (s) => str(s).replace(/[\x00-\x1f]/g, ''),
    SUBSTITUTE: (s, a, b, k) => { const t = str(s), from = str(a); if (!from) return t; if (k === undefined) return t.split(from).join(str(b)); let c = 0; return t.split(from).reduce((acc, part, i) => (i === 0 ? part : acc + (++c === n(k) ? str(b) : from) + part), ''); },
    REPLACE: (s, a, k, b) => str(s).slice(0, n(a) - 1) + str(b) + str(s).slice(n(a) - 1 + n(k)),
    FIND: (a, s, from = 1) => { const i = str(s).indexOf(str(a), n(from) - 1); return i < 0 ? fail(E.val) : i + 1; }, SEARCH: (a, s, from = 1) => { const re = new RegExp(wildcard(str(a)).source.slice(1, -1), 'i'); const m = re.exec(str(s).slice(n(from) - 1)); return m ? m.index + n(from) : fail(E.val); },
    REPT: (s, k) => { if (n(k) < 0 || str(s).length * n(k) > 32767) fail(E.val); return str(s).repeat(n(k)); }, EXACT: (a, b) => str(a) === str(b), CHAR: (k) => String.fromCharCode(n(k)), CODE: (s) => (str(s) ? str(s).charCodeAt(0) : fail(E.val)), VALUE: (s) => n(s), TEXT: (v, f) => format(scalar(v), str(f)).text, T: (v) => (typeof scalar(v) === 'string' ? scalar(v) : ''), N: (v) => (typeof scalar(v) === 'number' ? scalar(v) : scalar(v) === true ? 1 : 0),

    VLOOKUP: (x, t, col, approx = true) => { const m = matrix(t), i = position(m.map((r) => r[0]), x, bool(approx) ? 1 : 0), c = n(col) - 1; if (i < 0) fail(E.na); return c >= 0 && c < m[i].length ? m[i][c] : fail(E.ref); },
    HLOOKUP: (x, t, row, approx = true) => { const m = matrix(t), i = position(m[0], x, bool(approx) ? 1 : 0), r = n(row) - 1; if (i < 0) fail(E.na); return r >= 0 && r < m.length ? m[r][i] : fail(E.ref); },
    XLOOKUP: (x, keys, values, missing, mode = 0) => { const k = flat(keys), md = n(mode); const i = position(k, x, md === -1 ? 1 : md === 1 ? -1 : 0); if (i < 0) return missing === undefined || missing === null ? fail(E.na) : scalar(missing); const m = matrix(values); return m.length === k.length ? (m[i].length === 1 ? m[i][0] : { rows: [m[i]] }) : flat(values)[i]; },
    LOOKUP: (x, keys, values) => { const i = position(flat(keys), x, 1); return i < 0 ? fail(E.na) : flat(values ?? keys)[i]; },
    MATCH: (x, r, type = 1) => { const i = position(flat(r), x, Math.sign(n(type))); return i < 0 ? fail(E.na) : i + 1; }, XMATCH: (x, r, mode = 0) => { const i = position(flat(r), x, -n(mode)); return i < 0 ? fail(E.na) : i + 1; },
    INDEX: (t, row, col) => { const m = matrix(t); let r = n(row), c = col === undefined ? 0 : n(col); if (m.length === 1 && col === undefined) { c = r; r = 1; } if (r < 0 || c < 0 || r > m.length || c > m[0].length) fail(E.ref); if (!r) return c ? { rows: m.map((x) => [x[c - 1]]) } : { rows: m }; if (!c) return m[0].length === 1 ? m[r - 1][0] : { rows: [m[r - 1]] }; return m[r - 1][c - 1]; },
    ROWS: (r) => matrix(r).length, COLUMNS: (r) => matrix(r)[0].length,

    TODAY: () => Math.floor(now()), NOW: () => now(), DATE: (y, m, d) => toSerial(n(y), n(m) - 1, n(d)), TIME: (h, m, s) => ((n(h) * 3600 + n(m) * 60 + n(s)) / 86400) % 1,
    YEAR: (v) => ymdParts(v)[0], MONTH: (v) => ymdParts(v)[1] + 1, DAY: (v) => ymdParts(v)[2], HOUR: (v) => Math.floor(clock(v) / 3600), MINUTE: (v) => Math.floor((clock(v) % 3600) / 60), SECOND: (v) => clock(v) % 60,
    WEEKDAY: (v, type = 1) => { const d = ymdParts(v)[3]; return n(type) === 2 ? ((d + 6) % 7) + 1 : n(type) === 3 ? (d + 6) % 7 : d + 1; },
    WEEKNUM: (v, type = 1) => { const [y] = ymdParts(v); const first = toSerial(y, 0, 1); const off = (fromSerial(first).getUTCDay() - (n(type) === 2 ? 1 : 0) + 7) % 7; return Math.floor((Math.floor(n(v)) - first + off) / 7) + 1; },
    DAYS: (a, b) => Math.floor(n(a)) - Math.floor(n(b)), EDATE: (v, m) => addMonths(v, n(m), false), EOMONTH: (v, m) => addMonths(v, n(m), true), DATEVALUE: (s) => n(s),
    DATEDIF: (a, b, unit) => { const [y1, m1, d1] = ymdParts(a), [y2, m2, d2] = ymdParts(b); if (n(a) > n(b)) fail(E.num); const months = (y2 - y1) * 12 + m2 - m1 - (d2 < d1 ? 1 : 0); const u = str(unit).toUpperCase(); return u === 'D' ? Math.floor(n(b)) - Math.floor(n(a)) : u === 'M' ? months : u === 'Y' ? Math.floor(months / 12) : u === 'YM' ? months % 12 : fail(E.num); },
    NETWORKDAYS: (a, b, h) => { let s = Math.floor(n(a)), e = Math.floor(n(b)); const sign = s > e ? -1 : 1; if (s > e) [s, e] = [e, s]; if (e - s > 100000) fail(E.num); const hol = h ? nums([h]) : []; let c = 0; for (let d = s; d <= e; d++) if (workday(d, hol)) c++; return c * sign; },
    WORKDAY: (a, k, h) => { let d = Math.floor(n(a)), left = Math.trunc(n(k)); if (Math.abs(left) > 100000) fail(E.num); const step = Math.sign(left), hol = h ? nums([h]) : []; while (left) { d += step; if (workday(d, hol)) left -= step; } return d; },

    PMT: (rate, count, pv, fv = 0, type = 0) => { const r = n(rate), k = n(count); if (!r) return -(n(pv) + n(fv)) / k; const q = (1 + r) ** k; return (-r * (n(pv) * q + n(fv))) / ((1 + r * n(type)) * (q - 1)); },
    FV: (rate, count, pmt, pv = 0, type = 0) => { const r = n(rate), k = n(count); if (!r) return -(n(pv) + n(pmt) * k); const q = (1 + r) ** k; return -(n(pv) * q + (n(pmt) * (1 + r * n(type)) * (q - 1)) / r); },
    PV: (rate, count, pmt, fv = 0, type = 0) => { const r = n(rate), k = n(count); if (!r) return -(n(fv) + n(pmt) * k); const q = (1 + r) ** k; return -(n(fv) + (n(pmt) * (1 + r * n(type)) * (q - 1)) / r) / q; },
    NPER: (rate, pmt, pv, fv = 0) => { const r = n(rate), p = n(pmt); if (!r) return -(n(pv) + n(fv)) / p; return finite(Math.log((p - n(fv) * r) / (p + n(pv) * r)) / Math.log(1 + r)); },
    NPV: (rate, ...a) => sum(nums(a).map((v, i) => v / (1 + n(rate)) ** (i + 1))),
    IRR: (r, guess = 0.1) => { const flows = nums([r]); let x = n(guess); for (let i = 0; i < 100; i++) { let f = 0, d = 0; flows.forEach((v, k) => { f += v / (1 + x) ** k; d -= (k * v) / (1 + x) ** (k + 1); }); const next = x - f / d; if (Math.abs(next - x) < 1e-10) return finite(next); x = next; } return fail(E.num); },
    SUBTOTAL: (code, ...a) => { const fn = [null, F.AVERAGE, F.COUNT, F.COUNTA, F.MAX, F.MIN, F.PRODUCT, F.STDEV, F.STDEVP, F.SUM, F.VAR, F.VARP][n(code) % 100]; return fn ? fn(...a) : fail(E.val); },
  };


  // ---------- Fonctions supplémentaires ----------
  const box = (rows) => (rows.length && rows[0].length ? { rows } : fail(E.calc));
  const column = (list) => box(list.map((v) => [v]));
  const transpose = (m) => m[0].map((_, c) => m.map((r) => r[c]));
  const rowKey = (r) => JSON.stringify(r.map((v) => (typeof v === 'string' ? v.toLowerCase() : v)));
  const sortRows = (rows, keys) => rows.map((r, i) => [r, i]).sort((a, b) => { for (const [get, order] of keys) { const d = compare(get(a[1]), get(b[1])) * order; if (d) return d; } return a[1] - b[1]; }).map((x) => x[0]);
  const stack = (list) => { const parts = list.map(matrix); const w = Math.max(...parts.map((m) => m[0].length)); return box(parts.flatMap((m) => m.map((r) => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : new Err(E.na)))))); };
  const slice = (list, k) => (k > 0 ? list.slice(0, k) : list.slice(k));
  const without = (list, k) => (k > 0 ? list.slice(k) : list.slice(0, list.length + k));
  const int = (v) => Math.trunc(n(v));
  const positive = (v) => { const x = n(v); return x > 0 ? x : fail(E.num); };
  const checkSize = (r, c) => { if (r < 1 || c < 1 || r * c > 100000) fail(E.num); };
  const erf = (x) => { const t = 1 / (1 + 0.5 * Math.abs(x)); const y = t * Math.exp(-x * x - 1.26551223 + t * (1.00002368 + t * (0.37409196 + t * (0.09678418 + t * (-0.18628806 + t * (0.27886807 + t * (-1.13520398 + t * (1.48851587 + t * (-0.82215223 + t * 0.17087277))))))))); return x >= 0 ? 1 - y : y - 1; };
  const normCdf = (z) => 0.5 * (1 + erf(z / Math.SQRT2));
  const normInv = (p) => { if (p <= 0 || p >= 1) fail(E.num); let lo = -40, hi = 40; for (let i = 0; i < 100; i++) { const m = (lo + hi) / 2; if (normCdf(m) < p) lo = m; else hi = m; } return (lo + hi) / 2; };
  const combin = (a, b) => { if (b < 0 || b > a) fail(E.num); let r = 1; for (let i = 1; i <= b; i++) r = (r * (a - b + i)) / i; return Math.round(r); };
  const moments = (a) => { const l = nums(a); const m = mean(l); const s = Math.sqrt(variance(l, true)); return { l, m, s, k: l.length }; };
  const pairsXY = (a, b) => { const x = flat(a), y = flat(b), out = []; x.forEach((v, i) => { if (typeof v === 'number' && typeof y[i] === 'number') out.push([v, y[i]]); }); return out.length ? out : fail(E.div); };
  const toBase = (v, base, places) => { let x = int(v); if (x < 0) x += base === 2 ? 1024 : base ** 10; if (x < 0) fail(E.num); const s = x.toString(base).toUpperCase(); return places === undefined ? s : n(places) >= s.length ? s.padStart(n(places), '0') : fail(E.num); };
  const fromBase = (v, base) => { const s = str(v).trim(); const x = parseInt(s, base); if (!s || s.length > 10 || [...s].some((ch) => Number.isNaN(parseInt(ch, base)))) fail(E.num); return s.length === 10 && x >= base ** 10 / 2 ? x - base ** 10 : x; };
  const ROMANS = [['M', 1000], ['CM', 900], ['D', 500], ['CD', 400], ['C', 100], ['XC', 90], ['L', 50], ['XL', 40], ['X', 10], ['IX', 9], ['V', 5], ['IV', 4], ['I', 1]];
  const UNITS = { m: ['L', 1], km: ['L', 1000], cm: ['L', 0.01], mm: ['L', 0.001], in: ['L', 0.0254], ft: ['L', 0.3048], yd: ['L', 0.9144], mi: ['L', 1609.344], g: ['M', 1], kg: ['M', 1000], mg: ['M', 0.001], lbm: ['M', 453.59237], ozm: ['M', 28.349523125], sec: ['T', 1], s: ['T', 1], mn: ['T', 60], min: ['T', 60], hr: ['T', 3600], day: ['T', 86400], yr: ['T', 31557600], l: ['V', 1], ml: ['V', 0.001], gal: ['V', 3.785411784] };
  const days360 = (a, b, european) => { let [y1, m1, d1] = ymdParts(a), [y2, m2, d2] = ymdParts(b); if (d1 === 31) d1 = 30; if (d2 === 31 && (european || d1 === 30)) d2 = 30; return (y2 - y1) * 360 + (m2 - m1) * 30 + d2 - d1; };
  const solve = (fn, guess) => { let x = guess; for (let i = 0; i < 200; i++) { const y = fn(x), d = (fn(x + 1e-7) - y) / 1e-7; if (!d) break; const next = x - y / d; if (Math.abs(next - x) < 1e-10) return finite(next); x = next; } return fail(E.num); };
  const interest = (rate, per, nper, pv, fv, type) => { const pmt = F.PMT(rate, nper, pv, fv, type); const balance = F.FV(rate, per - 1, pmt, pv, type); let i = balance * rate; if (type) i = per === 1 ? 0 : i / (1 + rate); return { i, pmt }; };
  const minor = (m, r, c) => m.filter((_, i) => i !== r).map((row) => row.filter((_, j) => j !== c));
  const square = (v) => { const m = matrix(v).map((r) => r.map(n)); return m.length === m[0].length && m.length <= 60 ? m : fail(E.val); };
  function invert(m) {
    const size = m.length, a = m.map((r, i) => [...r, ...Array.from({ length: size }, (_, j) => (i === j ? 1 : 0))]);
    let det = 1;
    for (let c = 0; c < size; c++) {
      let p = c; for (let r = c + 1; r < size; r++) if (Math.abs(a[r][c]) > Math.abs(a[p][c])) p = r;
      if (Math.abs(a[p][c]) < 1e-12) return { det: 0, inverse: null };
      if (p !== c) { [a[p], a[c]] = [a[c], a[p]]; det = -det; }
      const pivot = a[c][c]; det *= pivot; a[c] = a[c].map((v) => v / pivot);
      for (let r = 0; r < size; r++) if (r !== c) { const k = a[r][c]; a[r] = a[r].map((v, j) => v - k * a[c][j]); }
    }
    return { det, inverse: a.map((r) => r.slice(size)) };
  }
  // Fonctions de base de données : lignes de « base » qui respectent la zone de critères
  function database(base, field, crit) {
    const [head, ...rows] = matrix(base);
    const find = (name) => head.findIndex((h) => str(h).toLowerCase() === str(name).toLowerCase());
    const f = scalar(field);
    const col = typeof f === 'number' ? f - 1 : find(f);
    if (col < 0 || col >= head.length) fail(E.val);
    const [critHead, ...critRows] = matrix(crit);
    const tests = critRows.map((r) => r.map((v, i) => (v === null || v === '' ? null : [find(critHead[i]), criterion(v)])).filter(Boolean));
    return rows.filter((row) => tests.some((all2) => all2.every(([c, test]) => c >= 0 && test(row[c])))).map((row) => row[col]);
  }
  const textSplit = (s, d) => { const list = flat(d).map(str).filter(Boolean); if (!list.length) fail(E.val); return str(s).split(new RegExp(list.map((x) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), 'g')); };
  const around = (s, d, k, before) => { const t = str(s), sep = str(d), want = k === undefined ? 1 : int(k); if (!sep || !want) fail(E.val); const at = []; for (let i = t.indexOf(sep); i >= 0; i = t.indexOf(sep, i + sep.length)) at.push(i); const i = want > 0 ? at[want - 1] : at[at.length + want]; if (i === undefined) fail(E.na); return before ? t.slice(0, i) : t.slice(i + sep.length); };

  Object.assign(F, {
    SINH: (x) => finite(Math.sinh(n(x))), COSH: (x) => finite(Math.cosh(n(x))), TANH: (x) => Math.tanh(n(x)), ASINH: (x) => Math.asinh(n(x)), ACOSH: (x) => finite(Math.acosh(n(x))), ATANH: (x) => finite(Math.atanh(n(x))), SQRTPI: (x) => finite(Math.sqrt(n(x) * Math.PI)),
    SUMX2MY2: (a, b) => sum(pairsXY(a, b).map(([x, y]) => x * x - y * y)), SUMX2PY2: (a, b) => sum(pairsXY(a, b).map(([x, y]) => x * x + y * y)), SUMXMY2: (a, b) => sum(pairsXY(a, b).map(([x, y]) => (x - y) ** 2)),
    MULTINOMIAL: (...a) => { const l = nums(a); return Math.round(fact(sum(l)) / l.reduce((p, x) => p * fact(x), 1)); }, COMBINA: (a, b) => (int(b) === 0 ? 1 : combin(int(a) + int(b) - 1, int(b))), PERMUT: (a, b) => { const x = int(a), k = int(b); if (k < 0 || k > x) fail(E.num); let r = 1; for (let i = 0; i < k; i++) r *= x - i; return r; }, FACTDOUBLE: (x) => { let r = 1; for (let i = int(x); i > 1 && r < 1e308; i -= 2) r *= i; return r; },
    ROMAN: (v) => { let x = int(v); if (x < 0 || x > 3999) fail(E.val); return ROMANS.reduce((out, [s, k]) => { while (x >= k) { out += s; x -= k; } return out; }, ''); },
    ARABIC: (v) => { let s = str(v).toUpperCase(), total = 0; for (const [sym, k] of ROMANS) while (s.startsWith(sym)) { total += k; s = s.slice(sym.length); } return s ? fail(E.val) : total; },
    BASE: (v, b, len = 0) => { const k = int(b); if (k < 2 || k > 36 || int(v) < 0) fail(E.num); return int(v).toString(k).toUpperCase().padStart(Math.min(255, int(len)), '0'); }, DECIMAL: (v, b) => { const k = int(b), x = parseInt(str(v), k); return Number.isNaN(x) ? fail(E.num) : x; },
    'CEILING.MATH': (x, s = 1, mode = 0) => { const k = Math.abs(n(s)); if (!k) return 0; const v = n(x); return v < 0 && n(mode) ? Math.floor(v / k) * k : Math.ceil(v / k) * k; }, 'FLOOR.MATH': (x, s = 1, mode = 0) => { const k = Math.abs(n(s)); if (!k) return 0; const v = n(x); return v < 0 && n(mode) ? Math.ceil(v / k) * k : Math.floor(v / k) * k; },
    'CEILING.PRECISE': (x, s = 1) => F['CEILING.MATH'](x, s), 'FLOOR.PRECISE': (x, s = 1) => F['FLOOR.MATH'](x, s), 'ISO.CEILING': (x, s = 1) => F['CEILING.MATH'](x, s),

    AVERAGEA: (...a) => mean(a.flatMap(flat).filter((v) => v !== null).map((v) => (typeof v === 'string' ? 0 : n(v)))), MAXA: (...a) => F.MAX(...a.flatMap(flat).filter((v) => v !== null).map((v) => (typeof v === 'string' ? 0 : n(v)))), MINA: (...a) => F.MIN(...a.flatMap(flat).filter((v) => v !== null).map((v) => (typeof v === 'string' ? 0 : n(v)))),
    AVEDEV: (...a) => { const l = nums(a), m = mean(l); return mean(l.map((x) => Math.abs(x - m))); }, DEVSQ: (...a) => { const l = nums(a), m = mean(l); return sum(l.map((x) => (x - m) ** 2)); }, HARMEAN: (...a) => { const l = nums(a); if (!l.length || l.some((x) => x <= 0)) fail(E.num); return l.length / sum(l.map((x) => 1 / x)); },
    TRIMMEAN: (r, p) => { const l = nums([r]).sort((x, y) => x - y), k = Math.floor((l.length * n(p)) / 2); return mean(l.slice(k, l.length - k)); },
    SKEW: (...a) => { const { l, m, s, k } = moments(a); if (k < 3 || !s) fail(E.div); return (k / ((k - 1) * (k - 2))) * sum(l.map((x) => ((x - m) / s) ** 3)); }, KURT: (...a) => { const { l, m, s, k } = moments(a); if (k < 4 || !s) fail(E.div); return ((k * (k + 1)) / ((k - 1) * (k - 2) * (k - 3))) * sum(l.map((x) => ((x - m) / s) ** 4)) - (3 * (k - 1) ** 2) / ((k - 2) * (k - 3)); },
    PEARSON: (a, b) => F.CORREL(a, b), RSQ: (a, b) => F.CORREL(a, b) ** 2, 'COVARIANCE.P': (a, b) => { const p = pairsXY(a, b), mx = mean(p.map((q) => q[0])), my = mean(p.map((q) => q[1])); return sum(p.map(([x, y]) => (x - mx) * (y - my))) / p.length; }, COVAR: (a, b) => F['COVARIANCE.P'](a, b), 'COVARIANCE.S': (a, b) => { const k = pairsXY(a, b).length; return k > 1 ? (F['COVARIANCE.P'](a, b) * k) / (k - 1) : fail(E.div); },
    STEYX: (y, x) => { const s = xy(y, x), k = pairsXY(y, x).length; return k > 2 && s.sxx ? Math.sqrt((s.syy - s.sxy ** 2 / s.sxx) / (k - 2)) : fail(E.div); }, 'FORECAST.LINEAR': (v, y, x) => F.FORECAST(v, y, x),
    TREND: (y, x, nx) => { const a = F.SLOPE(y, x ?? y), b = F.INTERCEPT(y, x ?? y); return box(matrix(nx ?? x).map((r) => r.map((v) => b + a * n(v)))); },
    STANDARDIZE: (x, m, s) => (n(x) - n(m)) / positive(s), 'NORM.DIST': (x, m, s, c) => { const z = (n(x) - n(m)) / positive(s); return bool(c) ? normCdf(z) : Math.exp(-z * z / 2) / (n(s) * Math.sqrt(2 * Math.PI)); }, NORMDIST: (...a) => F['NORM.DIST'](...a), 'NORM.INV': (p, m, s) => n(m) + positive(s) * normInv(n(p)), NORMINV: (...a) => F['NORM.INV'](...a), 'NORM.S.DIST': (z, c = true) => F['NORM.DIST'](z, 0, 1, c), NORMSDIST: (z) => normCdf(n(z)), 'NORM.S.INV': (p) => normInv(n(p)), NORMSINV: (p) => normInv(n(p)),
    'BINOM.DIST': (k, total, p, c) => { const x = int(k), t = int(total), q = n(p); if (x < 0 || x > t || q < 0 || q > 1) fail(E.num); const one = (i) => combin(t, i) * q ** i * (1 - q) ** (t - i); if (!bool(c)) return one(x); let r = 0; for (let i = 0; i <= x; i++) r += one(i); return r; }, BINOMDIST: (...a) => F['BINOM.DIST'](...a),
    'POISSON.DIST': (k, m, c) => { const x = int(k), l = n(m); if (x < 0 || l < 0 || x > 1000) fail(E.num); let term = Math.exp(-l), total = term; for (let i = 1; i <= x; i++) { term *= l / i; total += term; } return bool(c) ? total : term; }, POISSON: (...a) => F['POISSON.DIST'](...a),
    'EXPON.DIST': (x, l, c) => { const v = n(x), k = positive(l); if (v < 0) fail(E.num); return bool(c) ? 1 - Math.exp(-k * v) : k * Math.exp(-k * v); }, EXPONDIST: (...a) => F['EXPON.DIST'](...a), 'CONFIDENCE.NORM': (alpha, s, size) => -normInv(n(alpha) / 2) * (positive(s) / Math.sqrt(positive(size))), CONFIDENCE: (...a) => F['CONFIDENCE.NORM'](...a),
    PERCENTRANK: (r, x, digits = 3) => { const l = nums([r]).sort((a, b) => a - b), v = n(x); if (v < l[0] || v > l[l.length - 1] || l.length < 2) fail(E.na); let i = l.findIndex((y) => y >= v); const pos = l[i] === v ? i : i - 1 + (v - l[i - 1]) / (l[i] - l[i - 1]); return round(pos / (l.length - 1), int(digits), Math.floor); }, 'PERCENTRANK.INC': (...a) => F.PERCENTRANK(...a),
    'RANK.EQ': (...a) => F.RANK(...a), 'RANK.AVG': (v, r, order = 0) => F.RANK(v, r, order) + (nums([r]).filter((x) => x === n(v)).length - 1) / 2, 'MODE.SNGL': (...a) => F.MODE(...a), 'PERCENTILE.INC': (...a) => F.PERCENTILE(...a), 'QUARTILE.INC': (...a) => F.QUARTILE(...a),
    FREQUENCY: (data, bins) => { const d = nums([data]), b = nums([bins]); const sorted = [...b].sort((x, y) => x - y); const count = (hi) => d.filter((v) => v <= hi).length; const per = new Map(sorted.map((hi, i) => [hi, count(hi) - (i ? count(sorted[i - 1]) : 0)])); return column([...b.map((hi) => per.get(hi)), d.length - (sorted.length ? count(sorted[sorted.length - 1]) : 0)]); },

    TEXTBEFORE: (s, d, k) => around(s, d, k, true), TEXTAFTER: (s, d, k) => around(s, d, k, false), TEXTSPLIT: (s, colSep, rowSep) => { const lines = rowSep === undefined ? [str(s)] : textSplit(s, rowSep); const rows = lines.map((l) => (colSep === undefined || scalar(colSep) === null ? [l] : textSplit(l, colSep))); const w = Math.max(...rows.map((r) => r.length)); return box(rows.map((r) => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : new Err(E.na))))); },
    NUMBERVALUE: (s, dec = ',', group = ' ') => { let t = str(s).replace(/\s/g, ''); const g = str(group).trim(); if (g) t = t.split(g).join(''); t = t.replace(str(dec), '.'); const x = Number(t.replace(/%+$/, '')); return Number.isNaN(x) ? fail(E.val) : x / 100 ** (t.length - t.replace(/%+$/, '').length); },
    FIXED: (x, d = 2, noGroup = false) => format(round(n(x), n(d)), (bool(noGroup) ? '0' : '#,##0') + (n(d) > 0 ? '.' + '0'.repeat(Math.min(20, int(d))) : '')).text, DOLLAR: (x, d = 2) => F.FIXED(x, d) + ' €', UNICHAR: (v) => { const k = int(v); if (k < 1 || k > 0x10ffff) fail(E.val); return String.fromCodePoint(k); }, UNICODE: (s) => (str(s) ? str(s).codePointAt(0) : fail(E.val)),
    VALUETOTEXT: (v) => str(v), ARRAYTOTEXT: (v) => flat(v).map(str).join('; '),

    BIN2DEC: (v) => fromBase(v, 2), OCT2DEC: (v) => fromBase(v, 8), HEX2DEC: (v) => fromBase(v, 16), DEC2BIN: (v, p) => toBase(v, 2, p), DEC2OCT: (v, p) => toBase(v, 8, p), DEC2HEX: (v, p) => toBase(v, 16, p), BIN2HEX: (v, p) => toBase(fromBase(v, 2), 16, p), BIN2OCT: (v, p) => toBase(fromBase(v, 2), 8, p), HEX2BIN: (v, p) => toBase(fromBase(v, 16), 2, p), HEX2OCT: (v, p) => toBase(fromBase(v, 16), 8, p), OCT2BIN: (v, p) => toBase(fromBase(v, 8), 2, p), OCT2HEX: (v, p) => toBase(fromBase(v, 8), 16, p),
    BITAND: (a, b) => Number(BigInt(int(a)) & BigInt(int(b))), BITOR: (a, b) => Number(BigInt(int(a)) | BigInt(int(b))), BITXOR: (a, b) => Number(BigInt(int(a)) ^ BigInt(int(b))), BITLSHIFT: (a, b) => finite(int(a) * 2 ** int(b)), BITRSHIFT: (a, b) => Math.floor(int(a) / 2 ** int(b)), DELTA: (a, b = 0) => +(n(a) === n(b)), GESTEP: (a, b = 0) => +(n(a) >= n(b)), ERF: (x) => erf(n(x)), ERFC: (x) => 1 - erf(n(x)),
    CONVERT: (v, from, to) => { const a = str(from), b = str(to); const temp = { C: [(x) => x, (x) => x], F: [(x) => (x - 32) / 1.8, (x) => x * 1.8 + 32], K: [(x) => x - 273.15, (x) => x + 273.15] }; if (temp[a] && temp[b]) return temp[b][1](temp[a][0](n(v))); const x = UNITS[a], y = UNITS[b]; return x && y && x[0] === y[0] ? (n(v) * x[1]) / y[1] : fail(E.na); },

    IPMT: (rate, per, nper, pv, fv = 0, type = 0) => { const k = n(per); if (k < 1 || k > n(nper)) fail(E.num); return interest(n(rate), k, n(nper), n(pv), n(fv), n(type)).i; }, PPMT: (rate, per, nper, pv, fv = 0, type = 0) => { const k = n(per); if (k < 1 || k > n(nper)) fail(E.num); const r = interest(n(rate), k, n(nper), n(pv), n(fv), n(type)); return r.pmt - r.i; },
    CUMIPMT: (rate, nper, pv, from, to, type) => { if (int(to) - int(from) > 10000) fail(E.num); let t = 0; for (let k = int(from); k <= int(to); k++) t += F.IPMT(rate, k, nper, pv, 0, type); return t; }, CUMPRINC: (rate, nper, pv, from, to, type) => { if (int(to) - int(from) > 10000) fail(E.num); let t = 0; for (let k = int(from); k <= int(to); k++) t += F.PPMT(rate, k, nper, pv, 0, type); return t; },
    RATE: (nper, pmt, pv, fv = 0, type = 0, guess = 0.1) => { const k = n(nper), p = n(pmt), a = n(pv), b = n(fv), t = n(type); return solve((r) => (Math.abs(r) < 1e-12 ? a + p * k + b : a * (1 + r) ** k + (p * (1 + r * t) * ((1 + r) ** k - 1)) / r + b), n(guess)); },
    SLN: (cost, salvage, life) => (n(cost) - n(salvage)) / positive(life), SYD: (cost, salvage, life, per) => ((n(cost) - n(salvage)) * (n(life) - n(per) + 1) * 2) / (positive(life) * (n(life) + 1)),
    DDB: (cost, salvage, life, per, factor = 2) => { let value = n(cost), dep = 0; const l = positive(life); if (int(per) > 10000) fail(E.num); for (let i = 1; i <= int(per); i++) { dep = Math.max(0, Math.min((value * n(factor)) / l, value - n(salvage))); value -= dep; } return dep; },
    DB: (cost, salvage, life, per, month = 12) => { const c = positive(cost), rate = round(1 - (n(salvage) / c) ** (1 / positive(life)), 3), m = n(month); let total = (c * rate * m) / 12; if (int(per) === 1) return total; if (int(per) > 10000) fail(E.num); let dep = 0; for (let i = 2; i <= int(per); i++) { dep = i === int(life) + 1 ? ((c - total) * rate * (12 - m)) / 12 : (c - total) * rate; total += dep; } return dep; },
    EFFECT: (rate, k) => (1 + positive(rate) / int(k)) ** int(k) - 1, NOMINAL: (rate, k) => ((1 + positive(rate)) ** (1 / int(k)) - 1) * int(k), PDURATION: (rate, pv, fv) => (Math.log(positive(fv)) - Math.log(positive(pv))) / Math.log(1 + positive(rate)), RRI: (k, pv, fv) => finite((n(fv) / positive(pv)) ** (1 / positive(k)) - 1),
    XNPV: (rate, values, dates) => { const v = nums([values]), d = nums([dates]); if (v.length !== d.length) fail(E.num); return sum(v.map((x, i) => x / (1 + n(rate)) ** ((d[i] - d[0]) / 365))); }, XIRR: (values, dates, guess = 0.1) => solve((r) => F.XNPV(r, values, dates), n(guess)),
    MIRR: (values, finance, reinvest) => { const v = nums([values]), k = v.length; const pos = sum(v.map((x, i) => (x > 0 ? x * (1 + n(reinvest)) ** (k - 1 - i) : 0))), neg = sum(v.map((x, i) => (x < 0 ? x / (1 + n(finance)) ** i : 0))); return pos && neg ? (pos / -neg) ** (1 / (k - 1)) - 1 : fail(E.div); },

    DAYS360: (a, b, method = false) => days360(a, b, bool(method)), ISOWEEKNUM: (v) => { const d = Math.floor(n(v)); const weekday = (fromSerial(d).getUTCDay() + 6) % 7; const thursday = d - weekday + 3; return Math.floor((thursday - toSerial(fromSerial(thursday).getUTCFullYear(), 0, 1)) / 7) + 1; }, TIMEVALUE: (s) => n(s) % 1,
    YEARFRAC: (a, b, basis = 0) => { let x = Math.floor(n(a)), y = Math.floor(n(b)); if (x > y) [x, y] = [y, x]; const k = int(basis); if (k === 2) return (y - x) / 360; if (k === 3) return (y - x) / 365; if (k === 4) return days360(x, y, true) / 360; if (k === 1) { const y1 = ymdParts(x)[0], y2 = ymdParts(y)[0]; return (y - x) / ((toSerial(y2 + 1, 0, 1) - toSerial(y1, 0, 1)) / (y2 - y1 + 1)); } return k === 0 ? days360(x, y, false) / 360 : fail(E.num); },

    TRANSPOSE: (r) => box(transpose(matrix(r))),
    SEQUENCE: (rows, cols = 1, start = 1, step = 1) => { const r = int(rows), c = cols === null ? 1 : int(cols); checkSize(r, c); return box(Array.from({ length: r }, (_, i) => Array.from({ length: c }, (_, j) => n(start) + (i * c + j) * n(step)))); },
    RANDARRAY: (rows = 1, cols = 1, min = 0, max = 1, whole = false) => { const r = int(rows), c = int(cols); checkSize(r, c); return box(Array.from({ length: r }, () => Array.from({ length: c }, () => (bool(whole) ? Math.floor(Math.random() * (n(max) - n(min) + 1)) + n(min) : Math.random() * (n(max) - n(min)) + n(min))))); },
    FILTER: (data, include, empty) => { const m = matrix(data), inc = matrix(include); const byRow = inc[0].length === 1 && inc.length === m.length; const byCol = inc.length === 1 && inc[0].length === m[0].length; if (!byRow && !byCol) fail(E.val); const rows = byRow ? m.filter((_, i) => bool(inc[i][0] ?? false)) : transpose(transpose(m).filter((_, i) => bool(inc[0][i] ?? false))); if (rows.length && rows[0].length) return { rows }; return empty === undefined ? fail(E.calc) : scalar(empty); },
    SORT: (data, index = 1, order = 1, byCol = false) => { let m = matrix(data); if (bool(byCol)) m = transpose(m); const k = (index === null ? 1 : int(index)) - 1; if (k < 0 || k >= m[0].length) fail(E.val); const out = sortRows(m, [[(i) => m[i][k], order === null ? 1 : n(order)]]); return box(bool(byCol) ? transpose(out) : out); },
    SORTBY: (data, ...a) => { const m = matrix(data); const keys = []; for (let i = 0; i < a.length; i += 2) { const by = flat(a[i]); if (by.length !== m.length) fail(E.val); keys.push([(j) => by[j], a[i + 1] === undefined ? 1 : n(a[i + 1])]); } return box(sortRows(m, keys)); },
    UNIQUE: (data, byCol = false, once = false) => { let m = matrix(data); if (bool(byCol)) m = transpose(m); const count = new Map(); for (const r of m) count.set(rowKey(r), (count.get(rowKey(r)) || 0) + 1); const seen = new Set(); const out = m.filter((r) => { const k = rowKey(r); if (seen.has(k) || (bool(once) && count.get(k) > 1)) return false; seen.add(k); return true; }); return out.length ? box(bool(byCol) ? transpose(out) : out) : fail(E.calc); },
    VSTACK: (...a) => stack(a), HSTACK: (...a) => box(transpose(stack(a.map((x) => ({ rows: transpose(matrix(x)) }))).rows)),
    TAKE: (data, r, c) => { let m = matrix(data); if (r !== undefined && r !== null) m = slice(m, int(r)); if (c !== undefined) m = m.map((x) => slice(x, int(c))); return box(m); }, DROP: (data, r, c) => { let m = matrix(data); if (r !== undefined && r !== null) m = without(m, int(r)); if (c !== undefined) m = m.map((x) => without(x, int(c))); return box(m); },
    CHOOSEROWS: (data, ...a) => { const m = matrix(data); return box(a.flatMap(flat).map((v) => { const i = int(v); return m[i > 0 ? i - 1 : m.length + i] || fail(E.val); })); }, CHOOSECOLS: (data, ...a) => { const m = matrix(data); const ids = a.flatMap(flat).map((v) => { const i = int(v); const k = i > 0 ? i - 1 : m[0].length + i; return k >= 0 && k < m[0].length ? k : fail(E.val); }); return box(m.map((r) => ids.map((i) => r[i]))); },
    TOCOL: (data) => column(flat(data)), TOROW: (data) => box([flat(data)]), WRAPROWS: (data, k) => { const l = flat(data), w = int(k); checkSize(Math.ceil(l.length / w), w); return box(Array.from({ length: Math.ceil(l.length / w) }, (_, i) => Array.from({ length: w }, (_, j) => (i * w + j < l.length ? l[i * w + j] : new Err(E.na))))); }, WRAPCOLS: (data, k) => box(transpose(F.WRAPROWS(data, k).rows)),
    EXPAND: (data, r, c, pad) => { const m = matrix(data); const h2 = r === null ? m.length : int(r), w = c === undefined ? m[0].length : int(c); if (h2 < m.length || w < m[0].length) fail(E.val); checkSize(h2, w); return box(Array.from({ length: h2 }, (_, i) => Array.from({ length: w }, (_, j) => (m[i] && j < m[i].length ? m[i][j] : pad === undefined ? new Err(E.na) : scalar(pad))))); },
    MMULT: (a, b) => { const x = matrix(a).map((r) => r.map(n)), y = matrix(b).map((r) => r.map(n)); if (x[0].length !== y.length) fail(E.val); checkSize(x.length, y[0].length); return box(x.map((r) => y[0].map((_, j) => sum(r.map((v, k) => v * y[k][j]))))); }, MDETERM: (a) => invert(square(a)).det, MINVERSE: (a) => box(invert(square(a)).inverse || fail(E.num)), MUNIT: (k) => { const s = int(k); checkSize(s, s); return box(Array.from({ length: s }, (_, i) => Array.from({ length: s }, (_, j) => +(i === j)))); },

    DSUM: (b, f, c) => sum(database(b, f, c).filter((v) => typeof v === 'number')), DAVERAGE: (b, f, c) => mean(database(b, f, c).filter((v) => typeof v === 'number')), DCOUNT: (b, f, c) => database(b, f, c).filter((v) => typeof v === 'number').length, DCOUNTA: (b, f, c) => database(b, f, c).filter((v) => v !== null && v !== '').length,
    DMAX: (b, f, c) => F.MAX(...database(b, f, c).filter((v) => typeof v === 'number')), DMIN: (b, f, c) => F.MIN(...database(b, f, c).filter((v) => typeof v === 'number')), DPRODUCT: (b, f, c) => database(b, f, c).filter((v) => typeof v === 'number').reduce((x, y) => x * y, 1), DGET: (b, f, c) => { const l = database(b, f, c); return l.length === 1 ? l[0] : fail(l.length ? E.num : E.val); },
    DSTDEV: (b, f, c) => F.STDEV(...database(b, f, c).filter((v) => typeof v === 'number')), DSTDEVP: (b, f, c) => F.STDEVP(...database(b, f, c).filter((v) => typeof v === 'number')), DVAR: (b, f, c) => F.VAR(...database(b, f, c).filter((v) => typeof v === 'number')), DVARP: (b, f, c) => F.VARP(...database(b, f, c).filter((v) => typeof v === 'number')),
    AGGREGATE: (code, option, ...a) => { const k = int(code), ignore = [2, 3, 6, 7].includes(int(option)); const values = a.map((x) => (ignore && isRange(x) ? { rows: x.rows.map((r) => r.map((v) => (v instanceof Err ? null : v))) } : x)); const fn = [null, F.AVERAGE, F.COUNT, F.COUNTA, F.MAX, F.MIN, F.PRODUCT, F.STDEV, F.STDEVP, F.SUM, F.VAR, F.VARP, F.MEDIAN, F.MODE, F.LARGE, F.SMALL, F.PERCENTILE, F.QUARTILE][k] || fail(E.val); return fn(...values); },

    ADDRESS: (r, c, mode = 1, a1 = true, sheet) => { const m = int(mode), row = int(r), col = int(c); if (row < 1 || col < 1) fail(E.val); const out = (m === 1 || m === 3 ? '$' : '') + colName(col - 1) + (m === 1 || m === 2 ? '$' : '') + row; return (sheet === undefined ? '' : quoteSheet(str(sheet)) + '!') + out; },
    HYPERLINK: (url, label) => scalar(label ?? url),
  });

  // Fonctions qui évaluent elles-mêmes leurs arguments (conditions, erreurs, références)
  const LAZY = {
    LET: (a, ev, ctx) => {
      if (a.length < 3 || a.length % 2 === 0) fail(E.val);
      const saved = ctx.vars;
      ctx.vars = { ...saved };
      try {
        for (let i = 0; i + 1 < a.length; i += 2) {
          if (a[i].k !== 'name') fail(E.name);
          ctx.vars[a[i].v] = ev(a[i + 1]);
        }
        return ev(a[a.length - 1]);
      } finally { ctx.vars = saved; }
    },
    TYPE: (a, ev) => { try { const v = ev(a[0]); if (isRange(v) && (v.rows.length > 1 || v.rows[0].length > 1)) return 64; const s = scalar(v); return typeof s === 'string' ? 2 : typeof s === 'boolean' ? 4 : 1; } catch (e) { if (e instanceof Err) return 16; throw e; } },
    'ERROR.TYPE': (a, ev) => { const c = errorOf(a[0], ev); const i = [E.nul, E.div, E.val, E.ref, E.name, E.num, E.na].indexOf(c); return i < 0 ? fail(E.na) : i + 1; },
    ISREF: (a) => a[0]?.k === 'ref',
    ISFORMULA: (a, ev, ctx) => { if (a[0]?.k !== 'ref') fail(E.val); return !!ctx.isFormula?.(a[0].v.sheet, a[0].v.r1, a[0].v.c1); },
    IF: (a, ev) => (bool(ev(a[0])) ? (a[1] ? ev(a[1]) : true) : a[2] ? ev(a[2]) : false),
    IFERROR: (a, ev) => { try { const v = ev(a[0]); scalar(isRange(v) ? v.rows[0][0] : v); return v; } catch (e) { if (e instanceof Err) return ev(a[1]); throw e; } },
    IFNA: (a, ev) => { try { const v = ev(a[0]); scalar(v); return v; } catch (e) { if (e instanceof Err && e.code === E.na) return ev(a[1]); throw e; } },
    IFS: (a, ev) => { for (let i = 0; i + 1 < a.length; i += 2) if (bool(ev(a[i]))) return ev(a[i + 1]); return fail(E.na); },
    SWITCH: (a, ev) => { const x = scalar(ev(a[0])); let i = 1; for (; i + 1 < a.length; i += 2) if (compare(x, scalar(ev(a[i]))) === 0) return ev(a[i + 1]); return i < a.length ? ev(a[i]) : fail(E.na); },
    CHOOSE: (a, ev) => { const k = Math.trunc(n(ev(a[0]))); return k >= 1 && k < a.length ? ev(a[k]) : fail(E.val); },
    ISERROR: (a, ev) => errorOf(a[0], ev) !== null, ISNA: (a, ev) => errorOf(a[0], ev) === E.na, ISERR: (a, ev) => { const c = errorOf(a[0], ev); return c !== null && c !== E.na; },
    ISBLANK: (a, ev) => scalar(ev(a[0])) === null, ISNUMBER: (a, ev) => safe(a[0], ev, (v) => typeof v === 'number'), ISTEXT: (a, ev) => safe(a[0], ev, (v) => typeof v === 'string'), ISNONTEXT: (a, ev) => safe(a[0], ev, (v) => typeof v !== 'string'), ISLOGICAL: (a, ev) => safe(a[0], ev, (v) => typeof v === 'boolean'),
    ISEVEN: (a, ev) => Math.trunc(n(ev(a[0]))) % 2 === 0, ISODD: (a, ev) => Math.trunc(n(ev(a[0]))) % 2 !== 0,
    ROW: (a, ev, ctx) => (a[0] ? (a[0].k === 'ref' ? a[0].v.r1 + 1 : fail(E.val)) : ctx.r + 1), COLUMN: (a, ev, ctx) => (a[0] ? (a[0].k === 'ref' ? a[0].v.c1 + 1 : fail(E.val)) : ctx.c + 1),
    OFFSET: (a, ev, ctx) => { if (a[0]?.k !== 'ref') fail(E.ref); const b = a[0].v, r = b.r1 + Math.trunc(n(ev(a[1]))), c = b.c1 + Math.trunc(n(ev(a[2]))); const ht = a[3] ? n(ev(a[3])) : b.r2 - b.r1 + 1, w = a[4] ? n(ev(a[4])) : b.c2 - b.c1 + 1; if (r < 0 || c < 0 || ht < 1 || w < 1) fail(E.ref); return ev({ k: 'ref', v: { sheet: b.sheet, r1: r, c1: c, r2: r + ht - 1, c2: c + w - 1, single: ht === 1 && w === 1 } }); },
    INDIRECT: (a, ev) => { const t = str(ev(a[0])); const tok = tokenize(t); if (tok.length !== 1 || tok[0].type !== 'ref') fail(E.ref); return ev({ k: 'ref', v: refBounds(t) }); },
  };
  const errorOf = (node, ev) => { try { scalar(ev(node)); return null; } catch (e) { if (e instanceof Err) return e.code; throw e; } };
  const safe = (node, ev, test) => { try { return test(scalar(ev(node))); } catch (e) { if (e instanceof Err) return false; throw e; } };

  const multi = (v) => isRange(v) && (v.rows.length > 1 || v.rows[0].length > 1);
  const attempt = (fn) => { try { return fn(); } catch (e) { if (e instanceof Err) return e; throw e; } };
  const each = (v, fn) => (multi(v) ? { rows: v.rows.map((r) => r.map((x) => attempt(() => fn(x)))) } : fn(v));
  function pairwise(a, b, fn) {
    if (!multi(a) && !multi(b)) return fn(a, b);
    const x = matrix(a), y = matrix(b);
    const rows = Math.max(x.length, y.length), cols = Math.max(x[0].length, y[0].length);
    // Une seule ligne ou colonne est répétée sur toute la hauteur ou la largeur
    const get = (m, i, j) => { const r = m[m.length === 1 ? 0 : i]; const v = r?.[r.length === 1 ? 0 : j]; return v === undefined ? new Err(E.na) : v; };
    return { rows: Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => attempt(() => fn(get(x, i, j), get(y, i, j))))) };
  }

  // Formules dont le résultat peut occuper plusieurs cellules
  const DYNAMIC = /(?:^|[^\w.])(?:_xlfn\.(?:_xlws\.)?)?(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|TRANSPOSE|TEXTSPLIT|VSTACK|HSTACK|TAKE|DROP|CHOOSEROWS|CHOOSECOLS|TOCOL|TOROW|WRAPROWS|WRAPCOLS|EXPAND|MMULT|MINVERSE|MUNIT|FREQUENCY|TREND)\(/i;
  // Une plage utilisée directement dans un calcul (=A1:A5*2) se propage aussi
  const spreads = (x) => (x.k === 'ref' && !x.v.single && (x.v.r1 !== x.v.r2 || x.v.c1 !== x.v.c2)) || (x.k === 'bin' && (spreads(x.a) || spreads(x.b))) || ((x.k === 'un' || x.k === 'pct') && spreads(x.a));
  const isDynamic = (f) => {
    if (DYNAMIC.test(f.replace(/"(?:[^"]|"")*"/g, '""'))) return true;
    if (!f.includes(':')) return false;
    try { return spreads(parse(f)); } catch (e) { return false; }
  };
  // Noms créés par LET : Excel les enregistre avec le préfixe _xlpm.
  function letNames(f) {
    const out = new Set();
    const walk = (x) => {
      if (!x || typeof x !== 'object') return;
      if (x.k === 'call' && x.name === 'LET') for (let i = 0; i + 1 < x.args.length; i += 2) if (x.args[i].k === 'name') out.add(x.args[i].v);
      for (const v of Object.values(x)) if (Array.isArray(v)) v.forEach((y) => (Array.isArray(y) ? y.forEach(walk) : walk(y))); else if (v && v.k) walk(v);
    };
    try { walk(parse(f)); } catch (e) { /* formule illisible : rien à préfixer */ }
    return out;
  }

  // ctx : { r, c, cell(sheet,r,c), size(sheet), name(NOM) }
  function evaluate(ast, ctx) {
    const ev = (node) => {
      switch (node.k) {
        case 'lit': return node.v;
        case 'err': return fail(node.v);
        case 'pct': return each(ev(node.a), (v) => n(v) / 100);
        case 'un': return node.op === '-' ? each(ev(node.a), (v) => -n(v)) : ev(node.a);
        case 'array': return { rows: node.rows.map((r) => r.map(ev)) };
        case 'name': {
          if (ctx.vars && Object.prototype.hasOwnProperty.call(ctx.vars, node.v)) return ctx.vars[node.v];
          const f = ctx.name(node.v);
          return f ? ev(parse(f)) : fail(E.name);
        }
        case 'ref': {
          const b = node.v;
          if (b.single) return ctx.cell(b.sheet, b.r1, b.c1);
          const max = ctx.size(b.sheet);
          const r2 = Math.min(b.r2, Math.max(max.r, b.r1)), c2 = Math.min(b.c2, Math.max(max.c, b.c1));
          if ((r2 - b.r1 + 1) * (c2 - b.c1 + 1) > 2e6) fail(E.num);
          const rows = [];
          for (let r = b.r1; r <= r2; r++) { const row = []; for (let c = b.c1; c <= c2; c++) row.push(ctx.cell(b.sheet, r, c)); rows.push(row); }
          return { rows };
        }
        case 'call': {
          if (LAZY[node.name]) return LAZY[node.name](node.args, ev, ctx);
          const fn = Object.prototype.hasOwnProperty.call(F, node.name) ? F[node.name] : null;
          if (!fn) return fail(E.name);
          const v = fn(...node.args.map(ev));
          if (typeof v === 'number') return finite(v);
          return v === undefined ? fail(E.val) : v;
        }
        case 'bin': return pairwise(ev(node.a), ev(node.b), (x, y) => {
          const a = scalar(x), b = scalar(y);
          switch (node.op) {
            case '+': return n(a) + n(b);
            case '-': return n(a) - n(b);
            case '*': return n(a) * n(b);
            case '/': { const d = n(b); return d ? n(a) / d : fail(E.div); }
            case '^': return finite(n(a) ** n(b));
            case '&': return str(a) + str(b);
            case '=': return compare(a, b) === 0;
            case '<>': return compare(a, b) !== 0;
            case '<': return compare(a, b) < 0;
            case '>': return compare(a, b) > 0;
            case '<=': return compare(a, b) <= 0;
            default: return compare(a, b) >= 0;
          }
        });
        default: return fail(E.name);
      }
    };
    let v = ev(ast);
    if (isRange(v)) {
      // ctx.array : le résultat complet est demandé (propagation sur les cellules voisines)
      if (ctx.array && (v.rows.length > 1 || v.rows[0].length > 1)) return v;
      v = v.rows[0][0];
    }
    if (v instanceof Err) throw v;
    return v === null ? 0 : v;
  }

  // ---------- Formats de nombres ----------
  const MONTHS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  const DAYS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
  const pad = (x, w = 2) => String(x).padStart(w, '0');
  const general = (x) => {
    if (!Number.isFinite(x)) return showError(E.num);
    if (x !== 0 && (Math.abs(x) >= 1e11 || Math.abs(x) < 1e-9)) return x.toExponential(5).replace(/\.?0+e/, 'E').replace('e', 'E').replace('.', ',');
    return String(+x.toPrecision(10)).replace('.', ',');
  };
  const isDateFormat = (f) => /[ymdhs]/i.test(f.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')) && !/[0#]/.test(f.replace(/"[^"]*"|\[[^\]]*\]|\\.|ss\.0+/g, ''));
  function formatDate(x, f) {
    const d = fromSerial(x);
    const ampm = /AM\/PM/i.test(f);
    let hourSeen = false;
    return f.replace(/\[[^\]]*\]/g, '').replace(/"([^"]*)"|\\(.)|AM\/PM|y+|m+|d+|h+|s+/gi, (t, quoted, escaped, off, whole) => {
      if (quoted !== undefined) return quoted;
      if (escaped !== undefined) return escaped;
      const k = t[0].toLowerCase(), len = t.length;
      if (/am\/pm/i.test(t)) return d.getUTCHours() < 12 ? 'AM' : 'PM';
      if (k === 'y') return len > 2 ? d.getUTCFullYear() : pad(d.getUTCFullYear() % 100);
      if (k === 'd') return len >= 4 ? DAYS[d.getUTCDay()] : len === 3 ? DAYS[d.getUTCDay()].slice(0, 3) + '.' : len === 2 ? pad(d.getUTCDate()) : d.getUTCDate();
      if (k === 'h') { hourSeen = true; const hr = ampm ? d.getUTCHours() % 12 || 12 : d.getUTCHours(); return len > 1 ? pad(hr) : hr; }
      if (k === 's') return len > 1 ? pad(d.getUTCSeconds()) : d.getUTCSeconds();
      // « m » veut dire minutes après une heure ou avant des secondes
      if (len <= 2 && (hourSeen || /^[^a-z]*s/i.test(whole.slice(off + len)))) return len > 1 ? pad(d.getUTCMinutes()) : d.getUTCMinutes();
      const m = d.getUTCMonth();
      return len >= 4 ? MONTHS[m] : len === 3 ? MONTHS[m].slice(0, 4) + (MONTHS[m].length > 4 ? '.' : '') : len === 2 ? pad(m + 1) : m + 1;
    });
  }
  // Renvoie { text, color }
  function format(v, code) {
    if (v === null || v === undefined) return { text: '' };
    if (v instanceof Err) return { text: showError(v.code) };
    if (typeof v === 'boolean') return { text: v ? 'VRAI' : 'FAUX' };
    if (typeof v === 'string') return { text: v };
    if (!code || /^general$|^standard$/i.test(code)) return { text: general(v) };
    if (code === '@') return { text: general(v) };
    const sections = code.match(/(?:"[^"]*"|\\.|\[[^\]]*\]|[^;])+/g) || [code];
    let section = sections[0], x = v;
    if (v < 0 && sections[1]) { section = sections[1]; x = -v; } else if (v === 0 && sections[2]) section = sections[2];
    const colorM = /\[(Red|Blue|Green|Black|Rouge|Bleu|Vert)\]/i.exec(section);
    const color = colorM ? { red: '#c00000', rouge: '#c00000', blue: '#0050c0', bleu: '#0050c0', green: '#007a33', vert: '#007a33', black: '#000000' }[colorM[1].toLowerCase()] : undefined;
    section = section.replace(/\[\$([^\]-]*)[^\]]*\]/g, '"$1"').replace(/\[[^\]]*\]/g, '').replace(/_./g, ' ').replace(/\*./g, '');
    if (isDateFormat(section)) return { text: x < 0 ? '########' : formatDate(x, section), color };
    const lit = (s) => s.replace(/"([^"]*)"|\\(.)/g, '$1$2');
    const m = /^((?:"[^"]*"|\\.|[^0#?"\\])*)([0#?][0#?,. ]*(?:E\+0+)?)?(.*)$/s.exec(section);
    if (!m || !m[2]) return { text: lit(section), color };
    let [, prefix, body, suffix] = m;
    body = body.replace(/ +$/, (sp) => { suffix = sp + suffix; return ''; });
    const percentCount = (section.replace(/"[^"]*"/g, '').match(/%/g) || []).length;
    x *= 100 ** percentCount;
    let out;
    if (/E\+/.test(body)) {
      const dec = (body.split('E')[0].split('.')[1] || '').length;
      out = x.toExponential(dec).replace('.', ',').replace(/e([+-])(\d)$/, 'E$10$2').replace('e', 'E');
    } else {
      const scale = /,+$/.exec(body);
      if (scale) { x /= 1000 ** scale[0].length; body = body.slice(0, -scale[0].length); }
      const [intPart, decPart = ''] = body.split('.');
      const decimals = decPart.replace(/[^0#?]/g, '').length;
      const minDec = (decPart.match(/0/g) || []).length;
      let [i, d = ''] = Math.abs(round(x, decimals)).toFixed(decimals).split('.');
      while (d.length > minDec && d.endsWith('0')) d = d.slice(0, -1);
      i = i.padStart((intPart.match(/0/g) || []).length, '0');
      if (intPart.includes(',') || intPart.trim().includes(' ')) i = i.replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
      out = (x < 0 && /[1-9]/.test(i + d) ? '-' : '') + i + (d ? ',' + d : '');
    }
    return { text: lit(prefix) + out + lit(suffix), color };
  }

  return { Err, E, isDynamic, letNames, colName, colIndex, addr, parseRef, parseRange, quoteSheet, refBounds, tokenize, fromLocal, toLocal, shift, adjust, mapRefs, parse, evaluate, parseNumber, format, isDateFormat, general, showError, compare, criterion, toSerial, fromSerial, functionNames: () => [...Object.keys(F), ...Object.keys(LAZY)].map((k) => EN_TO_FR[k] || k).sort() };
})();
