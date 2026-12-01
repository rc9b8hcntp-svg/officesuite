// Tests du moteur de formules : npm test
const path = require('path');
const FX = new Function(require('fs').readFileSync(path.join(__dirname, '../src/excel/formula.js'), 'utf8') + ';return FX')();
const grid = { '0,0': 10, '1,0': 20, '2,0': 30, '0,1': 'pomme', '1,1': 'poire', '2,1': 'kiwi' };
const ctx = { r: 4, c: 3, cell: (s, r, c) => grid[r + ',' + c] ?? null, size: () => ({ r: 2, c: 1 }), name: () => null };
const run = (f) => { try { return FX.evaluate(FX.parse(FX.fromLocal(f)), ctx); } catch (e) { return e.code || e.message; } };
const cases = [['SOMME(A1:A3)',60],['SUM(A:A)',60],['MOYENNE(A1;A3)',20],['SI(A1>5;"oui";"non")','oui'],['RECHERCHEV("poire";B1:B3;1;FAUX)','poire'],['INDEX(A1:A3;EQUIV("kiwi";B1:B3;0))',30],['NB.SI(B1:B3;"p*")',2],['SOMME.SI(A1:A3;">15")',50],['ARRONDI(2,345;2)',2.35],['1,5*2',3],['SIERREUR(1/0;"x")','x'],['1/0','#DIV/0!'],['-2^2',4],['"a"&A1','a10'],['MAJUSCULE(B1)','POMME'],['ANNEE(DATE(2026;12;1))',2026],['TEXTE(DATE(2026;12;1);"dd/mm/yyyy")','01/12/2026'],['TEXTE(1234,5;"#,##0.00 €")','1 234,50 €'],['LIGNE()',5],['SOMMEPROD(A1:A3;A1:A3)',1400],['ECARTYPE(A1:A3)',10],['INCONNUE(1)','#NAME?'],['SUM(1,2,3)',6],['TEXTE(0,256;"0.0%")','25,6%']];
let bad=0; for (const [f,w] of cases) { const g=run(f); if (g!==w) {bad++; console.log('FAIL',f,JSON.stringify(g),'attendu',JSON.stringify(w));} }
console.log(cases.length-bad,'/',cases.length, '| fonctions:', FX.functionNames().length);
const refs = [[FX.toLocal('IF(A1>1.5,SUM(B1:B2),TRUE)'), 'SI(A1>1,5;SOMME(B1:B2);VRAI)'], [FX.shift('A1+$B$2+C$3+Feuil2!D4', 1, 1), 'B2+$B$2+D$3+Feuil2!E5'], [FX.adjust('SUM(A1:A5)+B10', 'F', 'F', 'r', 2, -1), 'SUM(A1:A4)+B9']];
for (const [got, want] of refs) if (got !== want) { bad++; console.log('FAIL', got, 'attendu', want); }
process.exit(bad ? 1 : 0);
