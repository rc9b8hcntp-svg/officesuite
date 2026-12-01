'use strict';
// Moteur de formules : analyse, calcul, déplacement des références et formats de nombres.
const FX = (() => {
  class Err { constructor(code) { this.code = code; } toString() { return this.code; } }
  const E = { div: '#DIV/0!', val: '#VALUE!', ref: '#REF!', name: '#NAME?', na: '#N/A', num: '#NUM!', cycle: '#CYCLE!', nul: '#NULL!' };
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
    VPM: 'PMT', VC: 'FV', VA: 'PV', NPM: 'NPER', VAN: 'NPV', TRI: 'IRR', 'SOUS.TOTAL': 'SUBTOTAL',
  };
  const MORE_FR = {
    SINH: 'SINH', COSH: 'COSH', TANH: 'TANH', ASINH: 'ASINH', ACOSH: 'ACOSH', ATANH: 'ATANH', COT: 'COTAN', BASE: 'BASE', DECIMAL: 'DECIMAL', DEC2BIN: 'DECBIN', BIN2DEC: 'BINDEC', DEC2HEX: 'DECHEX', HEX2DEC: 'HEXDEC', DEC2OCT: 'DECOCT', OCT2DEC: 'OCTDEC',
    ROMAN: 'ROMAIN', ARABIC: 'ARABE', FACTDOUBLE: 'FACTDOUBLE', PERMUT: 'PERMUTATION', 'CEILING.MATH': 'PLAFOND.MATH', 'FLOOR.MATH': 'PLANCHER.MATH', AGGREGATE: 'AGREGAT', SQRTPI: 'RACINE.PI', ERF: 'FONCTION.ERREUR',
    BITAND: 'BITET', BITOR: 'BITOU', BITXOR: 'BITOUEXCLUSIF', BITLSHIFT: 'BITDECALG', BITRSHIFT: 'BITDECALD', CONVERT: 'CONVERT',
    DEVSQ: 'SOMME.CARRES.ECARTS', AVEDEV: 'ECART.MOYEN', RSQ: 'COEFFICIENT.DETERMINATION', 'COVARIANCE.P': 'COVARIANCE.PEARSON', 'COVARIANCE.S': 'COVARIANCE.STANDARD',
    'NORM.DIST': 'LOI.NORMALE.N', 'NORM.S.DIST': 'LOI.NORMALE.STANDARD.N', 'NORM.INV': 'LOI.NORMALE.INVERSE.N', 'NORM.S.INV': 'LOI.NORMALE.STANDARD.INVERSE.N', STANDARDIZE: 'CENTREE.REDUITE',
    'BINOM.DIST': 'LOI.BINOMIALE.N', 'POISSON.DIST': 'LOI.POISSON.N', 'EXPON.DIST': 'LOI.EXPONENTIELLE.N', SKEW: 'COEFFICIENT.ASYMETRIE', KURT: 'KURTOSIS', PERCENTRANK: 'RANG.POURCENTAGE', TRIMMEAN: 'MOYENNE.REDUITE',
    'RANK.EQ': 'RANG.EGALITE', 'RANK.AVG': 'RANG.MOYEN', 'PERCENTILE.INC': 'CENTILE.INCLURE', 'QUARTILE.INC': 'QUARTILE.INCLURE', 'MODE.SNGL': 'MODE.SIMPLE', 'FORECAST.LINEAR': 'PREVISION.LINEAIRE', FREQUENCY: 'FREQUENCE',
    UNICHAR: 'UNICAR', UNICODE: 'UNICODE', TEXTBEFORE: 'TEXTEAVANT', TEXTAFTER: 'TEXTEAPRES', TEXTSPLIT: 'FRACTIONNER.TEXTE', NUMBERVALUE: 'VALEURNOMBRE', FIXED: 'CTXT', DOLLAR: 'EURO', 'ERROR.TYPE': 'TYPE.ERREUR', TYPE: 'TYPE',
    DAYS360: 'JOURS360', YEARFRAC: 'FRACTION.ANNEE', ISOWEEKNUM: 'NO.SEMAINE.ISO', TIMEVALUE: 'TEMPSVAL',
    IPMT: 'INTPER', PPMT: 'PRINCPER', RATE: 'TAUX', SLN: 'AMORLIN', EFFECT: 'TAUX.EFFECTIF', NOMINAL: 'TAUX.NOMINAL',
    SEQUENCE: 'SEQUENCE', SORT: 'TRIER', SORTBY: 'TRIERPAR', FILTER: 'FILTRE', UNIQUE: 'UNIQUE', TRANSPOSE: 'TRANSPOSE', MMULT: 'PRODUITMAT', MDETERM: 'DETERMAT', MINVERSE: 'INVERSEMAT', MUNIT: 'MATRICE.UNITAIRE', RANDARRAY: 'TABLEAU.ALEA',
    TAKE: 'PRENDRE', DROP: 'EXCLURE', VSTACK: 'ASSEMB.V', HSTACK: 'ASSEMB.H', CHOOSECOLS: 'CHOISIRCOLS', CHOOSEROWS: 'CHOISIRLIGNES', LET: 'LET',
  };
  for (const [en, fr] of Object.entries(MORE_FR)) FR[fr] = en;
  const EN_TO_FR = Object.fromEntries(Object.entries(FR).map(([f, e]) => [e, f]));
  const FR_ERR = { '#VALEUR!': E.val, '#NOM?': E.name, '#NOMBRE!': E.num, '#NUL!': E.nul };
  const ERR_FR = Object.fromEntries(Object.entries(FR_ERR).map(([f, e]) => [e, f]));
  const showError = (code) => ERR_FR[code] || code;

  // ---------- Découpage ----------
  const SHEET = "(?:'(?:[^']|'')+'|[A-Za-z_À-ÿ][\\wÀ-ÿ.]*)!";
  const CELL = '\\$?[A-Za-z]{1,3}\\$?\\d+';
  const PATTERNS = [
    ['ws', /^\s+/],
    ['str', /^"(?:[^"]|"")*"/],
    ['err', /^#(?:REF!|DIV\/0!|VALUE!|VALEUR!|NAME\?|NOM\?|N\/A|NUM!|NOMBRE!|NULL!|NUL!|CYCLE!)/],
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
      if (t.type === 'func') { const n = plain(t.v); t.v = FR[n] || n; }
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
        return { k: 'call', name: FR[n] || n, args };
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

  // ---------- Aides pour les fonctions avancées (matrices, lois, texte) ----------
  const arr = (rows) => ({ rows });
  const big = (v) => isRange(v) && (v.rows.length > 1 || v.rows[0].length > 1);
  const asErr = (e) => (e instanceof Err ? e : e instanceof RangeError ? new Err(E.num) : new Err(E.val));
  // Opération terme à terme entre deux valeurs ou matrices (diffusion d'une ligne ou d'une colonne)
  function lift(a, b, fn) {
    const A = matrix(a), B = matrix(b);
    const R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
    const at = (M, i, j) => M[M.length === 1 ? 0 : i]?.[M[0].length === 1 ? 0 : j];
    const rows = [];
    for (let i = 0; i < R; i++) {
      const row = [];
      for (let j = 0; j < C; j++) {
        const x = at(A, i, j), y = at(B, i, j);
        if (x === undefined || y === undefined) { row.push(new Err(E.na)); continue; }
        try { if (x instanceof Err) throw x; if (y instanceof Err) throw y; row.push(fn(x, y)); } catch (e) { row.push(asErr(e)); }
      }
      rows.push(row);
    }
    return arr(rows);
  }
  const table2 = (v) => matrix(v).map((r) => r.map((x) => (x instanceof Err ? (() => { throw x; })() : x)));
  const numMatrix = (v) => table2(v).map((r) => r.map((x) => n(x)));
  const erf = (x) => {
    const ax = Math.abs(x);
    if (ax < 3) { let t = ax, s = ax, k = 0; while (Math.abs(t) > 1e-17 * Math.abs(s) && k < 200) { k++; t *= (-ax * ax) / k; s += t / (2 * k + 1); } return Math.sign(x) * (2 / Math.sqrt(Math.PI)) * s; }
    // fraction continue pour erfc
    let f = 0;
    for (let k = 60; k >= 1; k--) f = (k / 2) / (ax + f);
    return Math.sign(x) * (1 - (Math.exp(-ax * ax) / Math.sqrt(Math.PI)) / (ax + f));
  };
  const normCdf = (z) => 0.5 * (1 + erf(z / Math.SQRT2));
  const normPdf = (z) => Math.exp(-z * z / 2) / Math.sqrt(2 * Math.PI);
  function normInv(p) {
    if (!(p > 0 && p < 1)) fail(E.num);
    const a = [-3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02, 1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00];
    const b = [-5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02, 6.680131188771972e+01, -1.328068155288572e+01];
    const c = [-7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00, -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00];
    const d = [7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00, 3.754408661907416e+00];
    let x;
    if (p < 0.02425) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
    else if (p > 1 - 0.02425) { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
    else { const q = p - 0.5, r = q * q; x = ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1); }
    for (let i = 0; i < 2; i++) { const e = normCdf(x) - p; x -= e / normPdf(x); }
    return x;
  }
  const choose = (k, m) => { let r = 1; for (let i = 1; i <= m; i++) r = (r * (k - m + i)) / i; return Math.round(r); };
  const RADIX = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  const toBase = (x, base, min = 0) => { x = Math.trunc(x); if (x < 0 || base < 2 || base > 36) fail(E.num); return (x.toString(base).toUpperCase()).padStart(min, '0'); };
  const fromBase = (s, base) => { const t = str(s).toUpperCase(); if (!t) return 0; let v = 0; for (const ch of t) { const d = RADIX.indexOf(ch); if (d < 0 || d >= base) fail(E.num); v = v * base + d; } return v; };
  // DEC.BIN, DEC.HEX… : complément à deux sur 10 chiffres pour les négatifs (bits par chiffre)
  const decTo = (base, bits) => (x, places) => { const v = Math.trunc(n(x)); if (v >= 0) return toBase(v, base, places === undefined ? 0 : n(places)); return (BigInt(v) + (1n << BigInt(bits))).toString(base).toUpperCase(); };
  const toDec = (base, bits) => (s) => { const t = str(s); const v = fromBase(t, base); return t.length === 10 && v >= 2 ** (bits - 1) ? v - 2 ** bits : v; };
  const ROMANS = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  const det = (m) => {
    const a = m.map((r) => [...r]), k = a.length;
    let d = 1;
    for (let i = 0; i < k; i++) {
      let p = i;
      for (let r = i + 1; r < k; r++) if (Math.abs(a[r][i]) > Math.abs(a[p][i])) p = r;
      if (!a[p][i]) return 0;
      if (p !== i) { [a[p], a[i]] = [a[i], a[p]]; d = -d; }
      d *= a[i][i];
      for (let r = i + 1; r < k; r++) { const f = a[r][i] / a[i][i]; for (let c = i; c < k; c++) a[r][c] -= f * a[i][c]; }
    }
    return d;
  };
  const inverse = (m) => {
    const k = m.length;
    const a = m.map((r, i) => [...r, ...Array.from({ length: k }, (_, j) => (i === j ? 1 : 0))]);
    for (let i = 0; i < k; i++) {
      let p = i;
      for (let r = i + 1; r < k; r++) if (Math.abs(a[r][i]) > Math.abs(a[p][i])) p = r;
      if (Math.abs(a[p][i]) < 1e-14) fail(E.num);
      [a[p], a[i]] = [a[i], a[p]];
      const d = a[i][i];
      for (let c = 0; c < 2 * k; c++) a[i][c] /= d;
      for (let r = 0; r < k; r++) if (r !== i) { const f = a[r][i]; if (f) for (let c = 0; c < 2 * k; c++) a[r][c] -= f * a[i][c]; }
    }
    return a.map((r) => r.slice(k));
  };
  const sortRows = (rows, col, asc) => [...rows].sort((x, y) => compare(x[col] ?? null, y[col] ?? null) * (asc ? 1 : -1));
  const rowKey = (r) => JSON.stringify(r.map((x) => (typeof x === 'string' ? x.toLowerCase() : x)));
  const transpose = (m) => m[0].map((_, j) => m.map((r) => r[j]));
  const UNITS = { m: ['L', 1], km: ['L', 1000], cm: ['L', 0.01], mm: ['L', 0.001], in: ['L', 0.0254], ft: ['L', 0.3048], yd: ['L', 0.9144], mi: ['L', 1609.344],
    g: ['M', 0.001], kg: ['M', 1], mg: ['M', 1e-6], lbm: ['M', 0.45359237], oz: ['M', 0.028349523125], s: ['T', 1], mn: ['T', 60], min: ['T', 60], hr: ['T', 3600], day: ['T', 86400], yr: ['T', 31557600],
    l: ['V', 1], ml: ['V', 0.001], gal: ['V', 3.785411784], qt: ['V', 0.946352946], m2: ['A', 1], ha: ['A', 10000], km2: ['A', 1e6], 'm/s': ['S', 1], 'km/h': ['S', 1 / 3.6], mph: ['S', 0.44704] };
  const TEMPS = { C: [(v) => v, (v) => v], F: [(v) => ((v - 32) * 5) / 9, (v) => (v * 9) / 5 + 32], K: [(v) => v - 273.15, (v) => v + 273.15] };
  const yearFrac = (a, b, basis) => {
    let s = Math.floor(a), e = Math.floor(b);
    if (s > e) [s, e] = [e, s];
    if (basis === 0 || basis === 4) { const [y1, m1, d1] = ymdParts(s), [y2, m2, d2] = ymdParts(e); let dd1 = Math.min(d1, 30), dd2 = d2; if (dd2 === 31 && dd1 >= 30) dd2 = 30; return ((y2 - y1) * 360 + (m2 - m1) * 30 + (dd2 - dd1)) / 360; }
    if (basis === 2) return (e - s) / 360;
    if (basis === 3) return (e - s) / 365;
    const [y1] = ymdParts(s), [y2] = ymdParts(e);
    const len = (y) => (y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0) ? 366 : 365);
    let tot = 0, cnt = 0;
    for (let y = y1; y <= y2; y++) { tot += len(y); cnt++; }
    return (e - s) / (tot / cnt);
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

    // ----- Maths et conversions -----
    SINH: (x) => finite(Math.sinh(n(x))), COSH: (x) => finite(Math.cosh(n(x))), TANH: (x) => Math.tanh(n(x)), ASINH: (x) => Math.asinh(n(x)), ACOSH: (x) => finite(Math.acosh(n(x))), ATANH: (x) => finite(Math.atanh(n(x))),
    COT: (x) => (n(x) ? 1 / Math.tan(n(x)) : fail(E.div)), SQRTPI: (x) => finite(Math.sqrt(n(x) * Math.PI)), ERF: (a, b) => (b === undefined ? erf(n(a)) : erf(n(b)) - erf(n(a))),
    BASE: (x, r, min = 0) => toBase(n(x), n(r), n(min)), DECIMAL: (s, r) => fromBase(s, n(r)),
    DEC2BIN: decTo(2, 40), DEC2HEX: decTo(16, 40), DEC2OCT: decTo(8, 30), BIN2DEC: toDec(2, 10), HEX2DEC: toDec(16, 40), OCT2DEC: toDec(8, 30),
    ROMAN: (x) => { let v = Math.trunc(n(x)); if (v < 0 || v > 3999) fail(E.val); let out = ''; for (const [k, s] of ROMANS) while (v >= k) { out += s; v -= k; } return out; },
    ARABIC: (s) => { const t = str(s).toUpperCase(); let v = 0; for (let i = 0; i < t.length; i++) { const a = (ROMANS.find((p) => p[1] === t[i]) || fail(E.val))[0], b = i + 1 < t.length ? (ROMANS.find((p) => p[1] === t[i + 1]) || [0, 0])[0] : 0; v += a < b ? -a : a; } return v; },
    FACTDOUBLE: (x) => { let v = Math.trunc(n(x)), r = 1; if (v < 0) fail(E.num); for (; v > 1; v -= 2) r *= v; return r; },
    PERMUT: (a, b) => { const k = n(a), m = n(b); if (m > k || m < 0) fail(E.num); return fact(k) / fact(k - m); },
    'CEILING.MATH': (x, s = 1) => (n(s) ? Math.ceil(n(x) / Math.abs(n(s))) * Math.abs(n(s)) : 0), 'FLOOR.MATH': (x, s = 1) => (n(s) ? Math.floor(n(x) / Math.abs(n(s))) * Math.abs(n(s)) : 0),
    BITAND: (a, b) => Number(BigInt(Math.trunc(n(a))) & BigInt(Math.trunc(n(b)))), BITOR: (a, b) => Number(BigInt(Math.trunc(n(a))) | BigInt(Math.trunc(n(b)))), BITXOR: (a, b) => Number(BigInt(Math.trunc(n(a))) ^ BigInt(Math.trunc(n(b)))),
    BITLSHIFT: (a, k) => Math.trunc(n(a)) * 2 ** Math.trunc(n(k)), BITRSHIFT: (a, k) => Math.floor(Math.trunc(n(a)) / 2 ** Math.trunc(n(k))),
    CONVERT: (x, from, to) => {
      const a = str(from), b = str(to), v = n(x);
      if (TEMPS[a] && TEMPS[b]) return TEMPS[b][1](TEMPS[a][0](v));
      const u = UNITS[a], w = UNITS[b];
      return u && w && u[0] === w[0] ? (v * u[1]) / w[1] : fail(E.na);
    },
    AGGREGATE: (code, opt, ...a) => {
      const fns = [null, F.AVERAGE, F.COUNT, F.COUNTA, F.MAX, F.MIN, F.PRODUCT, F.STDEV, F.STDEVP, F.SUM, F.VAR, F.VARP, F.MEDIAN, F.MODE, F.LARGE, F.SMALL, F.PERCENTILE, F.QUARTILE];
      const fn = fns[n(code)];
      if (!fn) fail(E.val);
      const skip = [2, 3, 6, 7].includes(n(opt));
      const clean = a.map((x) => (skip && isRange(x) ? arr(x.rows.map((r) => r.map((v) => (v instanceof Err ? null : v)))) : x));
      return fn(...clean);
    },

    // ----- Matrices et tableaux dynamiques -----
    TRANSPOSE: (a) => arr(transpose(matrix(a))),
    SEQUENCE: (r = 1, c = 1, start = 1, step = 1) => { const R = Math.trunc(n(r)), C = Math.trunc(n(c)); if (R < 1 || C < 1 || R * C > 1e6) fail(E.val); return arr(Array.from({ length: R }, (_, i) => Array.from({ length: C }, (__, j) => n(start) + (i * C + j) * n(step)))); },
    MUNIT: (k) => arr(Array.from({ length: Math.trunc(n(k)) }, (_, i) => Array.from({ length: Math.trunc(n(k)) }, (__, j) => (i === j ? 1 : 0)))),
    RANDARRAY: (r = 1, c = 1, lo = 0, hi = 1, whole = false) => arr(Array.from({ length: Math.trunc(n(r)) }, () => Array.from({ length: Math.trunc(n(c)) }, () => (bool(whole) ? Math.floor(Math.random() * (n(hi) - n(lo) + 1)) + n(lo) : n(lo) + Math.random() * (n(hi) - n(lo)))))),
    MMULT: (a, b) => { const A = numMatrix(a), B = numMatrix(b); if (A[0].length !== B.length) fail(E.val); return arr(A.map((r) => B[0].map((_, j) => sum(r.map((x, k) => x * B[k][j]))))); },
    MDETERM: (a) => { const m = numMatrix(a); if (m.length !== m[0].length) fail(E.val); return det(m); },
    MINVERSE: (a) => { const m = numMatrix(a); if (m.length !== m[0].length) fail(E.val); return arr(inverse(m)); },
    SORT: (a, idx = 1, order = 1, byCol = false) => {
      let m = matrix(a);
      if (bool(byCol)) m = transpose(m);
      const col = Math.trunc(n(idx)) - 1;
      if (col < 0 || col >= m[0].length) fail(E.val);
      m = sortRows(m, col, n(order) !== -1);
      return arr(bool(byCol) ? transpose(m) : m);
    },
    SORTBY: (a, ...keys) => {
      const m = matrix(a);
      const specs = [];
      for (let i = 0; i < keys.length; i += 2) { const k = flat(keys[i]); if (k.length !== m.length) fail(E.val); specs.push([k, keys[i + 1] === undefined ? 1 : n(keys[i + 1])]); }
      const idx = m.map((_, i) => i).sort((x, y) => { for (const [k, o] of specs) { const d = compare(k[x], k[y]) * (o === -1 ? -1 : 1); if (d) return d; } return x - y; });
      return arr(idx.map((i) => m[i]));
    },
    FILTER: (a, inc, empty) => {
      const m = matrix(a), keep = flat(inc);
      const byRow = keep.length === m.length;
      if (!byRow && keep.length !== m[0].length) fail(E.val);
      const res = byRow ? m.filter((_, i) => bool(keep[i])) : m.map((r) => r.filter((_, j) => bool(keep[j])));
      if (!res.length || !res[0].length) return empty === undefined ? fail(E.na) : empty;
      return arr(res);
    },
    UNIQUE: (a, byCol = false, once = false) => {
      let m = matrix(a);
      if (bool(byCol)) m = transpose(m);
      const count = new Map();
      for (const r of m) count.set(rowKey(r), (count.get(rowKey(r)) || 0) + 1);
      const seen = new Set(), out = [];
      for (const r of m) { const k = rowKey(r); if (bool(once) ? count.get(k) === 1 : !seen.has(k)) { out.push(r); } seen.add(k); }
      if (!out.length) fail(E.na);
      return arr(bool(byCol) ? transpose(out) : out);
    },
    TAKE: (a, r, c) => { let m = matrix(a); const R = Math.trunc(n(r)); m = R >= 0 ? m.slice(0, R) : m.slice(R); if (c !== undefined) { const C = Math.trunc(n(c)); m = m.map((x) => (C >= 0 ? x.slice(0, C) : x.slice(C))); } return m.length && m[0].length ? arr(m) : fail(E.val); },
    DROP: (a, r, c) => { let m = matrix(a); const R = Math.trunc(n(r)); m = R >= 0 ? m.slice(R) : m.slice(0, R); if (c !== undefined) { const C = Math.trunc(n(c)); m = m.map((x) => (C >= 0 ? x.slice(C) : x.slice(0, C))); } return m.length && m[0].length ? arr(m) : fail(E.val); },
    VSTACK: (...a) => { const ms = a.map(matrix), w = Math.max(...ms.map((m) => m[0].length)); return arr(ms.flatMap((m) => m.map((r) => Array.from({ length: w }, (_, j) => r[j] ?? new Err(E.na))))); },
    HSTACK: (...a) => { const ms = a.map(matrix), h = Math.max(...ms.map((m) => m.length)); return arr(Array.from({ length: h }, (_, i) => ms.flatMap((m) => (m[i] ? m[i] : Array.from({ length: m[0].length }, () => new Err(E.na)))))); },
    CHOOSECOLS: (a, ...k) => { const m = matrix(a); return arr(m.map((r) => k.map((x) => { const j = Math.trunc(n(x)); return r[j > 0 ? j - 1 : r.length + j] ?? fail(E.val); }))); },
    CHOOSEROWS: (a, ...k) => { const m = matrix(a); return arr(k.map((x) => { const i = Math.trunc(n(x)); return m[i > 0 ? i - 1 : m.length + i] ?? fail(E.val); })); },
    TEXTSPLIT: (s, colDelim, rowDelim) => { const rows = rowDelim === undefined || rowDelim === null ? [str(s)] : str(s).split(str(rowDelim)); const w = Math.max(...rows.map((r) => r.split(str(colDelim)).length)); return arr(rows.map((r) => { const p = r.split(str(colDelim)); return Array.from({ length: w }, (_, j) => p[j] ?? new Err(E.na)); })); },
    FREQUENCY: (data, bins) => { const d = nums([data]), b = [...nums([bins])].sort((x, y) => x - y); const out = Array(b.length + 1).fill(0); for (const v of d) { let i = b.findIndex((x) => v <= x); if (i < 0) i = b.length; out[i]++; } return arr(out.map((x) => [x])); },

    // ----- Statistiques -----
    DEVSQ: (...a) => { const l = nums(a), m = mean(l); return sum(l.map((x) => (x - m) ** 2)); }, AVEDEV: (...a) => { const l = nums(a), m = mean(l); return mean(l.map((x) => Math.abs(x - m))); },
    RSQ: (y, x) => { const s = xy(y, x); return s.sxx && s.syy ? s.sxy ** 2 / (s.sxx * s.syy) : fail(E.div); },
    'COVARIANCE.P': (a, b) => { const s = xy(a, b); const k = flat(a).filter((v) => typeof v === 'number').length; return s.sxy / k; }, 'COVARIANCE.S': (a, b) => { const s = xy(a, b); const k = flat(a).filter((v) => typeof v === 'number').length; return s.sxy / (k - 1); },
    'NORM.S.DIST': (z, cum = true) => (bool(cum) ? normCdf(n(z)) : normPdf(n(z))),
    'NORM.DIST': (x, m, sd, cum = true) => { const s = n(sd); if (s <= 0) fail(E.num); const z = (n(x) - n(m)) / s; return bool(cum) ? normCdf(z) : normPdf(z) / s; },
    'NORM.S.INV': (p) => normInv(n(p)), 'NORM.INV': (p, m, sd) => { if (n(sd) <= 0) fail(E.num); return n(m) + n(sd) * normInv(n(p)); },
    STANDARDIZE: (x, m, sd) => (n(sd) > 0 ? (n(x) - n(m)) / n(sd) : fail(E.num)),
    'BINOM.DIST': (k, trials, p, cum) => { const K = Math.trunc(n(k)), N = Math.trunc(n(trials)), P = n(p); if (K < 0 || K > N || P < 0 || P > 1) fail(E.num); const pm = (i) => choose(N, i) * P ** i * (1 - P) ** (N - i); if (!bool(cum)) return pm(K); let t = 0; for (let i = 0; i <= K; i++) t += pm(i); return t; },
    'POISSON.DIST': (k, mean_, cum) => { const K = Math.trunc(n(k)), L = n(mean_); if (K < 0 || L < 0) fail(E.num); const pm = (i) => Math.exp(-L + i * Math.log(L || 1e-300) - Math.log(fact(i))); if (!bool(cum)) return pm(K); let t = 0; for (let i = 0; i <= K; i++) t += pm(i); return t; },
    'EXPON.DIST': (x, lambda, cum) => (n(x) < 0 || n(lambda) <= 0 ? fail(E.num) : bool(cum) ? 1 - Math.exp(-n(lambda) * n(x)) : n(lambda) * Math.exp(-n(lambda) * n(x))),
    SKEW: (...a) => { const l = nums(a), k = l.length; if (k < 3) fail(E.div); const m = mean(l), s = Math.sqrt(variance(l, true)); return (k / ((k - 1) * (k - 2))) * sum(l.map((x) => ((x - m) / s) ** 3)); },
    KURT: (...a) => { const l = nums(a), k = l.length; if (k < 4) fail(E.div); const m = mean(l), s = Math.sqrt(variance(l, true)); return ((k * (k + 1)) / ((k - 1) * (k - 2) * (k - 3))) * sum(l.map((x) => ((x - m) / s) ** 4)) - (3 * (k - 1) ** 2) / ((k - 2) * (k - 3)); },
    PERCENTRANK: (r, x, sig = 3) => { const l = [...nums([r])].sort((p, q) => p - q), v = n(x); if (!l.length || v < l[0] || v > l[l.length - 1]) fail(E.na); let i = l.findIndex((y) => y >= v); const pos = l[i] === v ? i : i - 1 + (v - l[i - 1]) / (l[i] - l[i - 1]); return round(pos / (l.length - 1), n(sig), Math.floor); },
    TRIMMEAN: (r, pct) => { const l = [...nums([r])].sort((p, q) => p - q), cut = Math.floor((l.length * n(pct)) / 2); return mean(l.slice(cut, l.length - cut)); },
    'RANK.EQ': (...a) => F.RANK(...a), 'RANK.AVG': (v, r, order = 0) => { const x = n(v), l = nums([r]); if (!l.includes(x)) fail(E.na); const better = l.filter((y) => (n(order) ? y < x : y > x)).length, ties = l.filter((y) => y === x).length; return better + (ties + 1) / 2; },
    'PERCENTILE.INC': (...a) => F.PERCENTILE(...a), 'QUARTILE.INC': (...a) => F.QUARTILE(...a), 'MODE.SNGL': (...a) => F.MODE(...a), 'FORECAST.LINEAR': (...a) => F.FORECAST(...a),

    // ----- Texte -----
    UNICHAR: (k) => String.fromCodePoint(n(k)), UNICODE: (s) => str(s).codePointAt(0) ?? fail(E.val),
    TEXTBEFORE: (s, d, inst = 1) => { const t = str(s), k = Math.trunc(n(inst)), parts = t.split(str(d)); if (!str(d) || k < 1 || parts.length - 1 < k) return fail(E.na); return parts.slice(0, k).join(str(d)); },
    TEXTAFTER: (s, d, inst = 1) => { const t = str(s), k = Math.trunc(n(inst)), parts = t.split(str(d)); if (!str(d) || k < 1 || parts.length - 1 < k) return fail(E.na); return parts.slice(k).join(str(d)); },
    NUMBERVALUE: (s, dec = ',', grp = ' ') => { const t = str(s).split(str(grp)).join('').replace(str(dec), '.').trim(); return /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?%?$/i.test(t) ? (t.endsWith('%') ? parseFloat(t) / 100 : parseFloat(t)) : fail(E.val); },
    FIXED: (x, d = 2, noCommas = false) => { const v = round(n(x), n(d)); const [i, f = ''] = Math.abs(v).toFixed(Math.max(0, n(d))).split('.'); return (v < 0 ? '-' : '') + (bool(noCommas) ? i : i.replace(/\B(?=(\d{3})+(?!\d))/g, ' ')) + (f ? ',' + f : ''); },
    DOLLAR: (x, d = 2) => F.FIXED(x, d) + ' €',
    TYPE: (v) => { const x = isRange(v) ? v : (() => { try { return scalar(v); } catch (e) { return e; } })(); return x instanceof Err ? 16 : isRange(x) ? 64 : typeof x === 'number' ? 1 : typeof x === 'string' ? 2 : typeof x === 'boolean' ? 4 : 1; },
    'ERROR.TYPE': (v) => { const c = isRange(v) ? v.rows[0][0]?.code : v instanceof Err ? v.code : null; const i = [E.nul, E.div, E.val, E.ref, E.name, E.num, E.na].indexOf(c); return i < 0 ? fail(E.na) : i + 1; },

    // ----- Dates -----
    DAYS360: (a, b, eu = false) => { const [y1, m1, d1] = ymdParts(a), [y2, m2, d2] = ymdParts(b); let x = Math.min(d1, 30), y = d2; if (bool(eu)) y = Math.min(d2, 30); else if (d2 === 31 && x >= 30) y = 30; return (y2 - y1) * 360 + (m2 - m1) * 30 + (y - x); },
    YEARFRAC: (a, b, basis = 0) => yearFrac(n(a), n(b), Math.trunc(n(basis))),
    ISOWEEKNUM: (v) => { const d = fromSerial(Math.floor(n(v))); const t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); const day = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - day); const start = Date.UTC(t.getUTCFullYear(), 0, 1); return Math.ceil(((t - start) / 864e5 + 1) / 7); },
    TIMEVALUE: (s) => { const x = parseNumber(str(s)); return x === null ? fail(E.val) : x % 1; },

    // ----- Finance -----
    IPMT: (rate, per, count, pv, fv = 0, type = 0) => { const r = n(rate), k = n(per), nper = n(count); if (k < 1 || k > nper) fail(E.num); const pmt = F.PMT(rate, count, pv, fv, type); const bal = (m) => (r ? n(pv) * (1 + r) ** m + pmt * ((1 + r) ** m - 1) / r : n(pv) + pmt * m); let ip = type && n(type) ? (k === 1 ? 0 : -(bal(k - 2) + pmt) * r) : -bal(k - 1) * r; return ip; },
    PPMT: (rate, per, count, pv, fv = 0, type = 0) => F.PMT(rate, count, pv, fv, type) - F.IPMT(rate, per, count, pv, fv, type),
    RATE: (count, pmt, pv, fv = 0, type = 0, guess = 0.1) => { let r = n(guess); const k = n(count); for (let i = 0; i < 200; i++) { const q = (1 + r) ** k; const f = n(pv) * q + n(pmt) * (1 + r * n(type)) * ((q - 1) / (r || 1e-12)) + n(fv); const h = 1e-7; const q2 = (1 + r + h) ** k; const f2 = n(pv) * q2 + n(pmt) * (1 + (r + h) * n(type)) * ((q2 - 1) / (r + h || 1e-12)) + n(fv); const next = r - (f * h) / (f2 - f); if (!Number.isFinite(next)) fail(E.num); if (Math.abs(next - r) < 1e-10) return next; r = next; } return fail(E.num); },
    SLN: (cost, salvage, life) => (n(life) ? (n(cost) - n(salvage)) / n(life) : fail(E.div)),
    EFFECT: (nom, k) => (n(k) >= 1 ? (1 + n(nom) / Math.trunc(n(k))) ** Math.trunc(n(k)) - 1 : fail(E.num)), NOMINAL: (eff, k) => (n(k) >= 1 ? Math.trunc(n(k)) * ((1 + n(eff)) ** (1 / Math.trunc(n(k))) - 1) : fail(E.num)),
  };

  const LOCALS = []; // variables de LET
  // Fonctions qui évaluent elles-mêmes leurs arguments (conditions, erreurs, références)
  const LAZY = {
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
    LET: (a, ev) => {
      if (a.length < 3 || a.length % 2 === 0) fail(E.val);
      const scope = {};
      LOCALS.push(scope);
      try {
        for (let i = 0; i + 1 < a.length - 1; i += 2) { if (a[i].k !== 'name') fail(E.name); scope[a[i].v.toUpperCase()] = ev(a[i + 1]); }
        return ev(a[a.length - 1]);
      } finally { LOCALS.pop(); }
    },
    INDIRECT: (a, ev) => { const t = str(ev(a[0])); const tok = tokenize(t); if (tok.length !== 1 || tok[0].type !== 'ref') fail(E.ref); return ev({ k: 'ref', v: refBounds(t) }); },
  };
  const errorOf = (node, ev) => { try { scalar(ev(node)); return null; } catch (e) { if (e instanceof Err) return e.code; throw e; } };
  const safe = (node, ev, test) => { try { return test(scalar(ev(node))); } catch (e) { if (e instanceof Err) return false; throw e; } };

  function binary(op, a, b) {
    switch (op) {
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
  }

  // ctx : { r, c, cell(sheet,r,c), size(sheet), name(NOM) }
  function evaluate(ast, ctx, raw) {
    const ev = (node) => {
      switch (node.k) {
        case 'lit': return node.v;
        case 'err': return fail(node.v);
        case 'pct': return n(ev(node.a)) / 100;
        case 'un': { const v = ev(node.a); if (node.op === '-' && big(v)) return lift(v, 0, (x) => -n(x)); return node.op === '-' ? -n(v) : v; }
        case 'array': return { rows: node.rows.map((r) => r.map(ev)) };
        case 'name': {
          for (let i = LOCALS.length - 1; i >= 0; i--) if (Object.prototype.hasOwnProperty.call(LOCALS[i], node.v.toUpperCase())) return LOCALS[i][node.v.toUpperCase()];
          const f = ctx.name(node.v); return f ? ev(parse(f)) : fail(E.name);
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
        case 'bin': {
          const av = ev(node.a), bv = ev(node.b);
          if (big(av) || big(bv)) return lift(av, bv, (x, y) => binary(node.op, x, y));
          return binary(node.op, scalar(av), scalar(bv));
        }
        default: return fail(E.name);
      }
    };
    let v = ev(ast);
    if (raw) return v;
    if (isRange(v)) v = v.rows[0][0];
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

  return { Err, E, colName, colIndex, addr, parseRef, parseRange, quoteSheet, refBounds, tokenize, fromLocal, toLocal, shift, adjust, mapRefs, parse, evaluate, parseNumber, format, isDateFormat, general, showError, compare, criterion, toSerial, fromSerial, isRange, functionNames: () => [...Object.keys(F), ...Object.keys(LAZY)].map((k) => EN_TO_FR[k] || k).sort() };
})();
