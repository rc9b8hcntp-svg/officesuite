// Tests du moteur de formules : npm test
const path = require('path');
const FX = new Function(require('fs').readFileSync(path.join(__dirname, '../src/excel/formula.js'), 'utf8') + ';return FX')();
const grid = { '0,0': 10, '1,0': 20, '2,0': 30, '0,1': 'pomme', '1,1': 'poire', '2,1': 'kiwi' };
const ctx = { r: 4, c: 3, cell: (s, r, c) => grid[r + ',' + c] ?? null, size: () => ({ r: 2, c: 1 }), name: () => null };
const run = (f) => { try { return FX.evaluate(FX.parse(FX.fromLocal(f)), ctx); } catch (e) { return e.code || e.message; } };
const cases = [['SOMME(A1:A3)',60],['SUM(A:A)',60],['MOYENNE(A1;A3)',20],['SI(A1>5;"oui";"non")','oui'],['RECHERCHEV("poire";B1:B3;1;FAUX)','poire'],['INDEX(A1:A3;EQUIV("kiwi";B1:B3;0))',30],['NB.SI(B1:B3;"p*")',2],['SOMME.SI(A1:A3;">15")',50],['ARRONDI(2,345;2)',2.35],['1,5*2',3],['SIERREUR(1/0;"x")','x'],['1/0','#DIV/0!'],['-2^2',4],['"a"&A1','a10'],['MAJUSCULE(B1)','POMME'],['ANNEE(DATE(2026;12;1))',2026],['TEXTE(DATE(2026;12;1);"dd/mm/yyyy")','01/12/2026'],['TEXTE(1234,5;"#,##0.00 €")','1 234,50 €'],['LIGNE()',5],['SOMMEPROD(A1:A3;A1:A3)',1400],['ECARTYPE(A1:A3)',10],['INCONNUE(1)','#NAME?'],['SUM(1,2,3)',6],['TEXTE(0,256;"0.0%")','25,6%']];
cases.push(['SOMMEPROD((A1:A3>15)*A1:A3)',50],['LET(x;A1;y;x*2;x+y)',30],['ROMAIN(2026)','MMXXVI'],['ARABE("XIV")',14],['DEC2HEX(255)','FF'],['BIN2DEC("1010")',10],['CONVERSION(1;"km";"m")',1000],['ARRONDI(LOI.NORMALE.STANDARD.N(1,96;VRAI);3)',0.975],['ARRONDI(VPM(0,05/12;120;10000);2)',-106.07],['ARRONDI(TAUX(120;-106,0655;10000)*12;4)',0.05],['AMORLIN(1000;100;9)',100],['TEXTE.AVANT("a-b-c";"-")','a'],['TEXTE.APRES("a-b-c";"-";-1)','c'],['SOMME(SEQUENCE(4))',10],['SOMME(FILTRE(A1:A3;A1:A3>15))',50],['INDEX(TRIER(A1:A3;1;-1);1)',30],['NBVAL(UNIQUE(B1:B3))',3],['SOMME(PRODUITMAT(A1:A3;TRANSPOSE(A1:A3)))',3600],['TRIM("  a   b ")','a b'],['SUPPRESPACE(" a ")','a'],['NO.SEMAINE.ISO(DATE(2026;12;1))',49],['COMBIN(5;2)+PERMUT(5;2)',30]);
let bad=0; for (const [f,w] of cases) { const g=run(f); if (g!==w) {bad++; console.log('FAIL',f,JSON.stringify(g),'attendu',JSON.stringify(w));} }
console.log(cases.length-bad,'/',cases.length, '| fonctions:', FX.functionNames().length);
const refs = [[FX.toLocal('IF(A1>1.5,SUM(B1:B2),TRUE)'), 'SI(A1>1,5;SOMME(B1:B2);VRAI)'], [FX.shift('A1+$B$2+C$3+Feuil2!D4', 1, 1), 'B2+$B$2+D$3+Feuil2!E5'], [FX.adjust('SUM(A1:A5)+B10', 'F', 'F', 'r', 2, -1), 'SUM(A1:A4)+B9']];
for (const [got, want] of refs) if (got !== want) { bad++; console.log('FAIL', got, 'attendu', want); }

// Fonctions avancées, matrices et tableaux dynamiques
const near = (a, b) => typeof a === 'number' && Math.abs(a - b) < 1e-6 * Math.max(1, Math.abs(b));
const cases2 = [['SOMME(SEQUENCE(4))',10],['INDEX(TRIER(A1:A3;1;-1);1)',30],['SOMME(FILTRE(A1:A3;A1:A3>15))',50],['NBVAL(UNIQUE(A1:A3))',3],['DETERMAT(SEQUENCE(2;2))',-2],
  ['INDEX(PRODUITMAT(SEQUENCE(2;2);SEQUENCE(2;2));2;2)',22],['SOMME(TRANSPOSE(A1:A3))',60],['SOMMEPROD((A1:A3>15)*A1:A3)',50],['SOMME(A1:A3*2)',120],['LET(x;5;x*2)',10],['LET(a;2;b;a+3;a*b)',10],
  ['DECBIN(10)','1010'],['BINDEC("1010")',10],['DECHEX(255)','FF'],['HEXDEC("FF")',255],['ROMAIN(1994)','MCMXCIV'],['ARABE("MCMXCIV")',1994],['BASE(255;2)','11111111'],
  ['LOI.NORMALE.STANDARD.N(1,96;VRAI)',0.9750021],['LOI.NORMALE.STANDARD.INVERSE.N(975/1000)',1.959964],['LOI.NORMALE.N(110;100;15;VRAI)',0.7475075],['LOI.BINOMIALE.N(3;10;0,5;FAUX)',0.1171875],['LOI.POISSON.N(2;3;VRAI)',0.4231901],
  ['COEFFICIENT.DETERMINATION(A1:A3;A1:A3)',1],['SOMME.CARRES.ECARTS(A1:A3)',200],['PERMUT(5;2)',20],['CONVERT(1;"km";"m")',1000],['CONVERT(100;"C";"F")',212],['TEXTE.AVANT("a-b-c";"-")','a'],['TEXTE.APRES("a-b-c";"-")','b-c'],
  ['JOURS360(DATE(2026;1;1);DATE(2026;12;31))',360],['FRACTION.ANNEE(DATE(2026;1;1);DATE(2027;1;1);1)',1],['PRINCPER(0,01;1;12;-1000)',78.84879],['INTPER(0,01;1;12;-1000)',10],['TAUX(12;-88,8488;1000)',0.01],['AGREGAT(9;6;A1:A3)',60],
  ['NO.SEMAINE.ISO(DATE(2026;12;1))',49],['COEFFICIENT.ASYMETRIE(1;2;10)',1.652316740332991],['SOMME(ASSEMB.V(A1:A3;A1:A3))',120],['NBVAL(PRENDRE(A1:A3;2))',2],['ESTERREUR(TYPE.ERREUR(1))',true]];
for (const [f, w] of cases2) { const g = run(f); const okk = typeof w === 'number' ? near(g, w) : g === w; if (!okk) { bad++; console.log('FAIL', f, JSON.stringify(g), 'attendu', JSON.stringify(w)); } }
console.log(cases2.length, 'cas avancés testés');
process.exit(bad ? 1 : 0);
