import assert from 'node:assert/strict';
import test from 'node:test';
import { numericFunctions } from '@m365mcp/graph/src/numeric-functions.ts';
import { excelIntent, scoreExcel } from '../src/excel-intent.ts';

const names = Object.keys(numericFunctions);
function check(task: string, expected?: string) {
  assert.equal(excelIntent(task)?.name, expected, task);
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
    ['Round to the nearest integer', 'round'],
    ['Round -2.14 toward zero', 'roundDown'],
    ['Calculate the bitwise OR of 5 and 3', 'bitor'],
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
    'Lista los correos sin leer', 'SIN LEER', 'VER MIS MENSAJES SIN LEER', 'Excel sin leer', 'Excel でワークシートを一覧表示', 'excel.functions.unknown',
    'Get the delivery rate of my messages', 'List files in the third floor office', 'What are my effective permissions?',
    'SHOW ME THE ACTIVITY LOG', 'OneDrive のルートフォルダーを開く', 'サインインしているユーザー', 'GET FILES SIN ETIQUETA', 'Let me know even if the event is canceled', 'SUM', '日程を計算']) check(task);
});

test('each registered function has a distinct concept query independent of its identifier', () => {
  const tasks: Record<string, string> = {
    abs: '絶対値を求める', acos: 'inverse cosine', acosh: 'arcocoseno hiperbólico',
    acot: 'inverse cotangent', acoth: 'inverse hyperbolic cotangent', asin: 'arcsine',
    asinh: '逆双曲線正弦', atan: 'arctangent', atan2: 'angle from x and y coordinates',
    atanh: 'arctangente hiperbólica', besselI: 'modified Bessel function of the first kind',
    besselJ: 'first kind Bessel function', besselK: '変形ベッセル関数の第2種', besselY: 'Bessel function of the second kind',
    beta_Inv: 'inverse beta distribution', binom_Dist_Range: 'binomial probability between three and five successes',
    binom_Inv: 'cuantil de la distribución binomial', bitand: 'ビットごとの論理積', bitlshift: 'desplazar bits a la izquierda',
    bitor: 'bitwise OR of two integers', bitrshift: 'right shift a number by three bits', bitxor: 'bitwise exclusive OR',
    ceiling_Math: 'round up to the next multiple', ceiling_Precise: 'precise ceiling of a negative number',
    chiSq_Dist_RT: 'right-tailed chi-squared probability', chiSq_Inv: 'inverse chi-square distribution',
    chiSq_Inv_RT: 'inverse right tail of the chi square distribution', combin: 'number of combinations without repetition',
    combina: '重複組合せ', confidence_Norm: 'normal confidence interval', confidence_T: 'intervalo de confianza de Student',
    cos: 'coseno de un ángulo', cosh: 'hyperbolic cosine', cot: 'cotangente', coth: '双曲線余接', csc: 'cosecant',
    csch: 'hyperbolic cosecant', cumIPmt: 'interés acumulado', cumPrinc: 'cumulative principal paid',
    db: 'fixed declining balance depreciation', ddb: 'double declining balance depreciation',
    degrees: 'convert radians to degrees', delta: 'test whether two numbers are equal',
    dollarDe: 'convert fractional dollar to decimal', dollarFr: 'convert decimal dollars to fractional dollars',
    ecma_Ceiling: 'ECMA standard ceiling', effect: 'effective annual interest rate', erf: 'error function between two bounds',
    erf_Precise: 'precise error function', erfC: '相補誤差関数', erfC_Precise: 'precise complementary error function',
    even: 'round away from zero to an even number', exp: 'exponential of a number',
    f_Dist_RT: 'right tail probability of an F distribution', f_Inv: 'inverse F distribution',
    f_Inv_RT: 'inverse right-tailed F distribution', fact: '階乗', factDouble: 'factorial doble',
    fisher: 'Fisher transformation', fisherInv: 'inverse Fisher transform',
    floor_Math: 'round down to a multiple', floor_Precise: 'precise floor', fv: 'valor futuro',
    gamma: 'ガンマ関数', gamma_Inv: 'gamma distribution quantile', gammaLn: 'natural log of the gamma function',
    gammaLn_Precise: 'precise log gamma', gauss: 'standard normal probability between zero and z',
    geStep: 'greater than or equal to a threshold', int: 'round down to an integer',
    ipmt: 'interest portion of a loan payment', iso_Ceiling: 'ISO standard ceiling',
    ispmt: 'interest on an equal principal loan', ln: '自然対数', log: 'logarithm in base 2', log10: '常用対数',
    logNorm_Inv: 'inverse lognormal distribution', mod: '割り算の余り', mround: 'nearest multiple of 20',
    nominal: 'nominal annual interest rate', norm_Inv: 'inverse normal distribution', norm_S_Inv: '標準正規分布の逆関数',
    nper: 'number of payments', odd: 'round to an odd number', pduration: 'periods needed for an investment to grow',
    permut: 'permutations without repetition', permutationa: 'permutaciones con repetición',
    phi: 'standard normal probability density', pmt: 'monthly loan payment', power: 'two raised to the fifth',
    ppmt: 'principal portion of a payment', pv: 'present value of an annuity', quotient: 'integer division',
    radians: 'convert degrees to radians', rate: 'interest rate per period', round: 'redondear a dos decimales',
    roundDown: 'round down to two decimal places', roundUp: 'round up to three decimal places', rri: 'compound annual growth rate',
    sec: 'secant', sech: 'secante hiperbólica', sign: 'sign of a number', sin: 'sine of an angle', sinh: '双曲線正弦',
    sln: 'straight-line depreciation', sqrt: 'raíz cuadrada', sqrtPi: 'square root of a number times pi',
    standardize: 'standardize a value using a mean and standard deviation', syd: 'sum of years digits depreciation',
    t_Dist_2T: 'two-tailed Student t distribution', t_Dist_RT: 'Student t distribution right tail',
    t_Inv: 'inverse Student t distribution', t_Inv_2T: 'two-tailed inverse t distribution',
    tan: 'tangente de un ángulo', tanh: 'hyperbolic tangent', trunc: 'truncate a decimal',
  };
  assert.deepEqual(Object.keys(tasks).sort(), [...names].sort());
  for (const [name, task] of Object.entries(tasks)) check(task, name);
});
