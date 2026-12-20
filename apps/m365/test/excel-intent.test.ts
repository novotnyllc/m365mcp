import assert from 'node:assert/strict';
import test from 'node:test';
import { numericFunctions } from '@m365mcp/graph/src/numeric-functions.ts';
import { scoreExcel } from '../src/excel-intent.ts';

const names = Object.keys(numericFunctions);
function check(task: string, expected?: string) {
  const scores = names.map(name => ({ name, score: scoreExcel(task, 'excel.functions.' + name) }));
  assert.deepEqual(scores.filter(s => s.score > 0).map(s => s.name), expected ? [expected] : [], task);
  assert(scores.every(s => s.score < 100 && (expected || s.score === 0)));
}

test('all scalar operations accept service IDs and Excel dotted names without matching a neighbor', () => {
  assert.equal(names.length, 116);
  for (const name of names) {
    check('excel.functions.' + name, name);
    check(name.toUpperCase().replaceAll('_', '.'), name);
  }
  assert.equal(scoreExcel('SIN', 'excel.functions.unknown'), 0);
  assert.equal(scoreExcel('SIN', 'excel.tables'), 0);
});

test('rounding, division, logarithms and unit direction remain distinct', () => {
  for (const [task, name] of [
    ['In Excel round 7.99 down to one decimal place', 'roundDown'],
    ['Round 38 to the nearest multiple of five', 'mround'],
    ['Quiero redondear hacia arriba al siguiente múltiplo de 3', 'ceiling_Math'],
    ['Excel で負の値を小数点以下2桁に四捨五入', 'round'],
    ['Divide 15 by 4 and return the remainder', 'mod'],
    ['Dame el cociente entero de la división', 'quotient'],
    ['5 と π の積の平方根を計算', 'sqrtPi'],
    ['Calcular el logaritmo natural de 15', 'ln'],
    ['Find the base-10 logarithm of 500', 'log10'],
    ['Convert 90 degrees to radians', 'radians'],
    ['ラジアンから度に変換', 'degrees'],
    ['REDONDEAR.MENOS en Microsoft Excel', 'roundDown'],
    ['Calculate the double factorial of 9', 'factDouble'],
    ['Calcula el arcocoseno hiperbólico', 'acosh'],
    ['絶対値を返す関数', 'abs'],
    ['Compute the two-argument arctangent', 'atan2'],
  ] as const) check(task, name);
});

test('distribution tails, repetition, bit operations and loan terms', () => {
  for (const [task, name] of [
    ['Find the inverse of the standard normal distribution', 'norm_S_Inv'],
    ['Calculate an inverse log-normal distribution in my workbook', 'logNorm_Inv'],
    ['Distribución t de Student de dos colas', 't_Dist_2T'],
    ['右側カイ二乗分布の逆関数', 'chiSq_Inv_RT'],
    ['Excel の NORM.S.INV 関数', 'norm_S_Inv'],
    ['Compute the complementary error function', 'erfC'],
    ['How many combinations with repetition?', 'combina'],
    ['Cuántas permutaciones sin repetición hay', 'permut'],
    ['ビットを左にシフト', 'bitlshift'],
    ['Calculate cumulative interest paid over the first year', 'cumIPmt'],
    ['Calcular el valor actual de una anualidad', 'pv'],
    ['定額法で減価償却費を計算', 'sln'],
  ] as const) check(task, name);
});

test('generic documents and ordinary words do not nominate a calculator', () => {
  for (const task of ['List worksheets in the Excel workbook', 'Sign the document', 'Show my activity log',
    'Lista los correos sin leer', 'Excel でワークシートを一覧表示', 'excel.functions.unknown',
    'Get the delivery rate of my messages', 'Let me know even if the event is canceled', 'SUM', '日程を計算']) check(task);
});
