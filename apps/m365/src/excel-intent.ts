import { calculations, booleanCalculations, dateCalculations, textCalculations } from '@m365mcp/graph/src/reads/excel.ts';
import { numericFunctions } from '@m365mcp/graph/src/numeric-functions.ts';
import { booleanFunctions } from '@m365mcp/graph/src/boolean-functions.ts';
import { dateFunctions } from '@m365mcp/graph/src/date-functions.ts';
import { textFunctions } from '@m365mcp/graph/src/text-functions.ts';

// Names are vocabulary only. Discovery intersects the result with the
// eligible operations, independent of which contracts have been registered.
const names = new Map<string, string>();
for (const name of Object.keys(numericFunctions)) {
  const key = name.toLowerCase();
  names.set(key, name);
  names.set(key.replaceAll('_', '.'), name);
}

const spanish: Record<string, string> = {
  seno: 'sin', senoh: 'sinh', aseno: 'asin', asenoh: 'asinh',
  grados: 'degrees', radianes: 'radians', potencia: 'power', raiz: 'sqrt', 'raiz.pi': 'sqrtPi',
  signo: 'sign', entero: 'int', cociente: 'quotient', residuo: 'mod', truncar: 'trunc',
  redondear: 'round', 'redondear.mas': 'roundUp', 'redondear.menos': 'roundDown',
  'redond.mult': 'mround', 'redondea.par': 'even', 'redondea.impar': 'odd',
  'multiplo.superior.mat': 'ceiling_Math', 'multiplo.inferior.mat': 'floor_Math',
  'multiplo.superior.exacto': 'ceiling_Precise', 'multiplo.inferior.exacto': 'floor_Precise',
  'iso.multiplo.superior': 'iso_Ceiling', 'bit.y': 'bitand', 'bit.o': 'bitor', 'bit.xo': 'bitxor',
  'bit.desplizq': 'bitlshift', 'bit.desplder': 'bitrshift', 'fact.doble': 'factDouble',
  combinat: 'combin', permutaciones: 'permut', 'permutaciones.a': 'permutationa',
  'inv.norm': 'norm_Inv', 'inv.norm.estand': 'norm_S_Inv', 'inv.lognorm': 'logNorm_Inv',
  'inv.beta': 'beta_Inv', 'inv.gamma': 'gamma_Inv', 'inv.binom': 'binom_Inv',
  'inv.chicuad': 'chiSq_Inv', 'inv.chicuad.cd': 'chiSq_Inv_RT', 'distr.chicuad.cd': 'chiSq_Dist_RT',
  'inv.f': 'f_Inv', 'inv.f.cd': 'f_Inv_RT', 'distr.f.cd': 'f_Dist_RT',
  'inv.t': 't_Inv', 'inv.t.2c': 't_Inv_2T', 'distr.t.2c': 't_Dist_2T', 'distr.t.cd': 't_Dist_RT',
  'intervalo.confianza.norm': 'confidence_Norm', 'intervalo.confianza.t': 'confidence_T',
  normalizacion: 'standardize', 'fisher.inv': 'fisherInv', 'funcion.error': 'erf', 'funcion.error.compl': 'erfC',
  pago: 'pmt', va: 'pv', vf: 'fv', tasa: 'rate', pagoint: 'ipmt', pagoprin: 'ppmt',
  'pago.int.entre': 'cumIPmt', 'pago.princ.entre': 'cumPrinc', 'int.pago.dir': 'ispmt',
  'int.efectivo': 'effect', 'tasa.nominal': 'nominal', 'moneda.dec': 'dollarDe', 'moneda.frac': 'dollarFr',
};
for (const [alias, name] of Object.entries(spanish)) names.set(alias, name);

const trig = [
  [/\b(?:cosecant|cosecante)\b|余割|コセカント/, 'csc'],
  [/\b(?:secant|secante)\b|正割|セカント/, 'sec'],
  [/\b(?:cotangent|cotangente|arccotangent|arcocotangente)\b|余接|コタンジェント/, 'cot'],
  [/\b(?:tangent|tangente|arctan(?:gente?)?|arcotangente)\b|正接|タンジェント/, 'tan'],
  [/\b(?:cosine|coseno|arccos(?:ine)?|arcocoseno)\b|余弦|コサイン/, 'cos'],
  [/\b(?:sine|seno|arcsin(?:e)?|arcoseno)\b|正弦|サイン(?!イン|アウト|アップ|する|して)/, 'sin'],
] as const;

function specialFunctions(text: string): string | undefined {
  const inverse = /\b(?:invers\w*|arc(?:o)?(?:sin|sen|cos|tan|cot)\w*|quantile|percentile|cuantil|percentil)\b|逆|分位|パーセンタイル|アーク/.test(text);
  const precise = /\b(?:precis\w*|exact\w*)\b|高精度|正確/.test(text);
  const right = /\b(?:right|upper|derech\w*|superior)\b|右側|右裾|上側/.test(text);
  const two = /\b(?:two|2|both|dos|ambas)[ -]?(?:sided|tailed|tails?|colas?)|bilateral|両側|両裾/.test(text);

  // Distribution names precede generic terms such as normal, power, rate and log.
  if (/\b(?:confidence interval|confidence level|intervalo de confianza|margen de error|margin of error)\b|信頼区間|信頼限界/.test(text)) {
    return /\b(?:student\w*|t)\b|スチューデント/.test(text) ? 'confidence_T' : 'confidence_Norm';
  }
  if (/\b(?:chi[ -]?(?:square|squared|cuadrado)|ji[ -]?cuadrado)\b|χ[²2]|カイ二乗|カイ2乗/.test(text)) {
    if (inverse) return right ? 'chiSq_Inv_RT' : 'chiSq_Inv';
    if (right) return 'chiSq_Dist_RT';
  }
  if (/\bf[ -](?:distribution|test|statistic|quantile)|\bdistribucion f\b|f分布|f 分布/.test(text)) {
    if (inverse) return right ? 'f_Inv_RT' : 'f_Inv';
    if (right) return 'f_Dist_RT';
  }
  if (/\b(?:student(?:'s)? t|t[ -](?:distribution|test|statistic|quantile)|distribucion t)\b|t分布|t 分布|スチューデント/.test(text)) {
    if (inverse) return two ? 't_Inv_2T' : 't_Inv';
    if (right || two) return two ? 't_Dist_2T' : 't_Dist_RT';
  }
  if (/\bbinomial\b|二項分布/.test(text)) {
    if (inverse || /threshold|umbral|しきい値/.test(text)) return 'binom_Inv';
    if (/range|between|interval|rango|entre|範囲|から/.test(text)) return 'binom_Dist_Range';
  }
  if (inverse) {
    if (/log[ -]?normal|対数正規/.test(text)) return 'logNorm_Inv';
    if (/\bnormal\b|正規分布/.test(text)) return /standard|estandar|標準/.test(text) ? 'norm_S_Inv' : 'norm_Inv';
    if (/\bbeta\b|ベータ分布/.test(text)) return 'beta_Inv';
  }
  if (/\bgamma\b|ガンマ/.test(text)) {
    if (inverse) return 'gamma_Inv';
    if (/distribution|distribucion|分布/.test(text)) return;
    return /log|対数/.test(text) ? precise ? 'gammaLn_Precise' : 'gammaLn' : 'gamma';
  }
  if (/\bfisher\b|フィッシャー/.test(text) && /transform|invers|変換|逆/.test(text)) return inverse ? 'fisherInv' : 'fisher';
  if (/\b(?:standardiz\w*|standardis\w*|z[ -]?score|estandariz\w*|normalizar|puntuacion z)\b|標準化|zスコア/.test(text)) return 'standardize';
  if (/standard normal|normal estandar|標準正規/.test(text)) {
    if (/density|densidad|密度/.test(text)) return 'phi';
    if (/between (?:zero|0)|entre (?:cero|0)|0から|平均から/.test(text)) return 'gauss';
  }
  if (/error function|funcion (?:de )?error|誤差関数/.test(text)) {
    if (/complement|相補/.test(text)) return precise ? 'erfC_Precise' : 'erfC';
    return precise ? 'erf_Precise' : 'erf';
  }
  const bessel = /(?:bessel|ベッセル関数)(?:[ -](?:function|of|modified|type|de|tipo|kind))*[ (]*([ijky])\b/.exec(text);
  if (bessel?.[1]) return 'bessel' + bessel[1].toUpperCase();
  if (/bessel|ベッセル/.test(text) && /first|second|primer|segund|第[12一二]種/.test(text)) {
    const second = /second|segunda|第[2二]種/.test(text);
    if (/modified|modificad|変形/.test(text)) return second ? 'besselK' : 'besselI';
    return second ? 'besselY' : 'besselJ';
  }
  if (/\b(?:bitwise|bits?|bit a bit)\b|ビット/.test(text)) {
    if (/\bxor\b|exclusive or|exclusiv|排他的/.test(text)) return 'bitxor';
    if (/left|izquierd|左/.test(text)) return 'bitlshift';
    if (/right|derech|右/.test(text)) return 'bitrshift';
    if (/\b(?:or|o)\b|論理和/.test(text)) return 'bitor';
    if (/\b(?:and|y)\b|論理積/.test(text)) return 'bitand';
  }
  if (/factorial|階乗/.test(text)) return /double|doble|二重/.test(text) ? 'factDouble' : 'fact';
  if (/\b(?:combination\w*|permutation\w*|combinacion\w*|permutacion\w*|n choose k)\b|組み合わせ|組合せ|順列/.test(text)) {
    const repeat = /with (?:repet|replace)|allow\w* repet|con repet|con reemplazo|重複/.test(text);
    if (/permut|順列/.test(text)) return repeat ? 'permutationa' : 'permut';
    return repeat ? 'combina' : 'combin';
  }
}

function finance(text: string) {
  if (/\b(?:future value|valor futuro|valor final)\b|将来価値|将来額/.test(text)) return 'fv';
  if (/\b(?:present value|valor presente|valor actual)\b|現在価値|現在額/.test(text)) return 'pv';
  if (/\b(?:depreciation|depreciacion|amortizacion)\b|減価償却/.test(text)) {
    if (/straight[ -]line|lineal|定額/.test(text)) return 'sln';
    if (/double|doble|倍額|二倍/.test(text)) return 'ddb';
    if (/sum|suma|級数|年数総和/.test(text)) return 'syd';
    if (/declining|decreciente|定率/.test(text)) return 'db';
  }
  if (/\b(?:fractional dollars?|decimal dollars?|dolar fraccionario|dolar decimal|fractional price|decimal price)\b|分数表記|小数表記/.test(text)) {
    return /to (?:a )?fraction|a fraccion|分数表記に/.test(text) ? 'dollarFr' : 'dollarDe';
  }
  if (/\b(?:interest|principal|interes|intereses|capital)\b|利息|元金/.test(text)) {
    const principal = /principal|capital|元金/.test(text);
    if (/cumulat|total paid|acumulad|累計|累積/.test(text)) return principal ? 'cumPrinc' : 'cumIPmt';
    if (/equal principal|fixed principal|capital constante|元金均等/.test(text)) return 'ispmt';
    if (/payment|portion|paid|pago|cuota|支払|返済/.test(text) && !/rate|tasa|利率/.test(text)) return principal ? 'ppmt' : 'ipmt';
  }
  if (/\b(?:number of (?:payment|period)|payment periods|numero de (?:pago|periodo))|支払回数|支払期間|返済回数/.test(text)) return 'nper';
  if (/\b(?:investment|inversion)\b|投資/.test(text) && /duration|periods|duracion|periodos|期間/.test(text)) return 'pduration';
  if (/\b(?:growth rate|equivalent rate|tasa de crecimiento|tasa equivalente|cagr)\b|成長率|等価利率/.test(text)) return 'rri';
  if (/実効金利|名目金利|実効年率|名目年率/.test(text) ||
      (/\b(?:nominal|effective|efectiv[ao])\b/.test(text) && /rate|tasa|interes/.test(text))) {
    return /to (?:a |the )?nominal|a (?:una |la )?(?:tasa )?nominal|nominal .*from|名目(?:金利|年率)に/.test(text) ? 'nominal' :
      /effective|efectiv|実効/.test(text) ? 'effect' : 'nominal';
  }
  if (/interest rate|rate per period|loan rate|tasa de interes|tasa por periodo|利率|借入金利/.test(text)) return 'rate';
  if (/loan payment|monthly payment|annuity payment|mortgage payment|cuota mensual|pago periodico|pago de un prestamo|毎月の返済|返済額|定期支払/.test(text)) return 'pmt';
}

function arithmetic(text: string) {
  const inverse = /\b(?:invers\w*|arc(?:o)?(?:sin|sen|cos|tan|cot)\w*)\b|逆|アーク/.test(text);
  const precise = /\b(?:precis\w*|exact\w*)\b|高精度|正確/.test(text);
  if (/\b(?:to|a) (?:degrees|grados)\b|ラジアン.*度に|度数法/.test(text)) return 'degrees';
  if (/\b(?:to|a) (?:radians|radianes)\b|度.*ラジアン|弧度法/.test(text)) return 'radians';
  if (/angle .*coordinates|angulo .*coordenadas|座標.*角度/.test(text)) return 'atan2';
  for (const [pattern, name] of trig) {
    if (!pattern.test(text)) continue;
    if (name === 'tan' && /two[ -]argument|two coordinates|[xy][, ]+[xy]|cuadrante|dos argumentos|座標|象限/.test(text)) return 'atan2';
    const hyperbolic = /hyperbolic|hiperbolic|双曲/.test(text);
    if (inverse && (name === 'csc' || name === 'sec')) return;
    return (inverse ? 'a' : '') + name + (hyperbolic ? 'h' : '');
  }
  if (/square root|raiz cuadrada|平方根|ルート *[0-9]|√/.test(text)) return /\bpi\b|π|円周率/.test(text) ? 'sqrtPi' : 'sqrt';
  if (/absolute value|valor absoluto|絶対値/.test(text)) return 'abs';
  if (/\b(?:logarithm|logaritmo|log)\b|対数/.test(text)) {
    if (/natural|neperian|自然対数/.test(text)) return 'ln';
    if (/base[ -]?10|common|decimal|decim[ao]|常用対数|10を底/.test(text)) return 'log10';
    if (/logarithm|logaritmo|base|対数/.test(text)) return 'log';
  }
  if (/exponential|exponencial|指数関数|e (?:raised )?to the power/.test(text)) return 'exp';
  if (/raised to|to the power|elevad[oa] a|potencia|べき乗|累乗/.test(text)) return 'power';
  if (/remainder|modulo|resto de|residuo|余り|剰余/.test(text)) return 'mod';
  if (/quotient|cociente|integer division|整数除算|整数の商|商の整数/.test(text)) return 'quotient';
  if (/greater than or equal|mayor o igual|step function|funcion escalon|ステップ関数|しきい値以上/.test(text)) return 'geStep';
  if (/numbers? (?:are )?equal|equal numbers|test equality|numeros (?:son )?iguales|2数.*等し|数値.*等し/.test(text)) return 'delta';
  if (/sign of|signo de|符号/.test(text)) return 'sign';
  if (/truncat|truncar|切り捨てて整数部|整数部分/.test(text)) return 'trunc';
  if (/nearest lower integer|round down to (?:an |the nearest )?integer|entero inferior|整数に切り下げ/.test(text)) return 'int';
  if (/\bround(?:ing|ed)?\b|redonde|ceiling|floor|multiplo|\b(?:nearest|closest) multiple|丸め|切り上げ|切り下げ|切り捨て|四捨五入/.test(text)) {
    if (/\beven\b|\bpar\b|偶数/.test(text)) return 'even';
    if (/\bodd\b|impar|奇数/.test(text)) return 'odd';
    if (/ceiling|floor/.test(text) && !/excel|precis|math|multip|iso|ecma|round|integer|function|formula/.test(text)) return;
    const up = /\bup\b|away from zero|alejandose de cero|ceiling|hacia arriba|por exceso|al alza|切り上げ/.test(text);
    const down = /\bdown\b|towards? zero|hacia cero|floor|hacia abajo|por defecto|a la baja|切り下げ|切り捨て/.test(text);
    if (/ceiling|floor|\bmultiple\b|multiplo|倍数/.test(text)) {
      if (/\biso\b/.test(text)) return 'iso_Ceiling';
      if (/\becma\b/.test(text)) return 'ecma_Ceiling';
      if (up) return precise ? 'ceiling_Precise' : 'ceiling_Math';
      if (down) return precise ? 'floor_Precise' : 'floor_Math';
      if (/nearest|closest|cercano|近い|四捨五入/.test(text)) return 'mround';
    }
    if (up) return 'roundUp';
    if (down) return 'roundDown';
    if (/\bround(?:ed|ing)?\b|redonde|四捨五入|丸め/.test(text)) return 'round';
  }
}

const calculators = new Map([...calculations, ...booleanCalculations, ...dateCalculations, ...textCalculations]
  .map(contract => [contract.operation.op, contract] as const));

const unbound = new Set<string>();
const typedNames = new Map<string, string>();
for (const family of [booleanFunctions, dateFunctions, textFunctions]) {
  for (const name of Object.keys(family)) {
    const key = name.toLowerCase();
    if (!calculators.has('excel.functions.' + name)) {
      unbound.add(key);
      unbound.add(key.replaceAll('_', '.'));
      continue;
    }
    typedNames.set(key, name);
    typedNames.set(key.replaceAll('_', '.'), name);
  }
}

// The binding supplies positional order. Reuse the compiled argument
// parser for types and limits, with the contract's example references.
// Discovery never issues a file reference or executes a calculation.
function literalCall(name: string, args: string, quoted: readonly string[]) {
  const contract = calculators.get('excel.functions.' + name);
  if (!contract?.references) return false;
  const keys = textFunctions[name]?.keys ?? dateFunctions[name] ?? booleanFunctions[name] ?? numericFunctions[name];
  const parts = args.split(/[,;]/);
  if (!keys || keys.length !== parts.length) return false;
  const values = { ...contract.operation.example };
  let cursor = 0;
  for (const [index, key] of keys.entries()) {
    const part = parts[index]!.trim();
    if (part === '▫') {
      const value = quoted[cursor++];
      if (!value || /^\s*[=+\-@＝＋－＠]/u.test(value)) return false;
      values[key] = value;
    } else if (part === 'true' || part === 'false') values[key] = part === 'true';
    else if (/^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/.test(part)) values[key] = Number(part);
    else return false;
  }
  if (cursor !== quoted.length) return false;
  try {
    contract.references.parse(values);
    return true;
  } catch {
    return false;
  }
}

// Ordinary words such as DATE, NOT, FIND, LEFT and REPLACE are common in
// requests for other tools. Require an operator position, never a substring,
// workbook mention, quoted value, or an argument to another function.
function typedIntent(text: string, quoted: readonly string[]) {
  const exact = typedNames.get(text.replace(/^excel\.functions\./, ''));
  if (exact && /[._]/.test(text)) return { name: exact, score: 99, standalone: true };
  const tokens = [...text.matchAll(/[a-z][a-z0-9_]*(?:\.[a-z0-9_]+)*/g)];
  const candidates = new Set<string>();
  let standalone = false;
  for (const token of tokens) {
    const key = token[0];
    const bare = key.replace(/^excel\.functions\./, '');
    // A missing binding overrides coincidental matches elsewhere in
    // the request. Quoted data has already been masked.
    if (unbound.has(bare)) return null;
    const right = text.slice(token.index + key.length).trim();
    const call = right.startsWith('(');
    const name = typedNames.get(bare) ?? (call && names.get(bare));
    if (!name) continue;
    const left = text.slice(0, token.index).trim();
    if (call && (!right.endsWith(')') || !literalCall(name, right.slice(1, -1), quoted))) return null;
    const label = /^(?:calculate|calcular)$/.test(left) && !right || !left && right === 'を計算';
    const named = /\b(?:function|funcion)(?: (?:de )?excel)?$|関数$/.test(left) ||
      /^(?:function\b|funcion\b|関数)/.test(right) || key.startsWith('excel.functions.');
    if (!call && !label && !named) continue;
    candidates.add(name);
    standalone ||= label || call && (!left || left === '=');
  }
  if (!candidates.size) return;
  // A single scalar function is supported. No cell references, nested
  // formulas, output destinations or selection between competing names.
  if (candidates.size !== 1 || /\b[a-z]{1,3}\$?[1-9]\d*\b(?!\s*\()|\b(?:or|either|instead|o|entre)\b|または|あるいは/.test(text) ||
      tokens.filter(t => text.slice(t.index + t[0].length).trimStart().startsWith('(')).length > 1) return null;
  return { name: [...candidates][0]!, score: 96, standalone };
}

// Natural-language conversions need two ordered bases. Never infer a
// direction from an isolated adjective or a list of alternatives.
function radixConversion(text: string) {
  if (!/\b(?:excel|formula|function|funcion)\b|エクセル|関数/.test(text) ||
      !/\b(?:converts?|conversion|convertir|convierte|pasar)\b|変換|換算/.test(text)) return;
  const bases = [...text.matchAll(/\b(?:binary|binari[oa]|octal|decimal|hexadecimal)\b|(?<![0-9])(?:2|8|10|16)進(?:数|法)/g)];
  if (bases.length < 2) return;
  const [from, to] = bases;
  if (!from || !to || bases.length !== 2 ||
      /\b(?:or|either|o|and|y|cell|celda|sheet|hoja|range|rango|[a-z]{1,3}[1-9]\d*)\b|または|あるいは|セル|シート|範囲|[=()$]/.test(text)) return null;
  const between = text.slice(from.index + from[0].length, to.index);
  if (!/\b(?:to|into|a)\s*$/.test(between) && !/(?:を|から)\s*$/.test(between)) return null;
  const code = (word: string) => /^(?:2|bin)/.test(word) ? 'Bin' : /^(?:8|oct)/.test(word) ? 'Oct' :
    /^(?:16|hex)/.test(word) ? 'Hex' : 'Dec';
  const name = code(from[0]).toLowerCase() + '2' + code(to[0]);
  return Object.hasOwn(textFunctions, name) ? { name, score: 80 } : null;
}

// Keep punctuation in identifiers. Never split an unknown formula name into
// shorter function names (for example, LOG in an unsupported LOG.* name).
export function calculatorDecision(raw: string): { name: string; score: number; standalone?: boolean } | null | undefined {
  // Keep a non-word marker so a quoted value cannot complete a phrase
  // such as "present value", nor can a quoted identifier become an operator.
  const quoted: string[] = [];
  const input = raw
    // Fold quote delimiters before masking, without normalizing the text
    // that the argument schema must measure and validate as entered.
    .replace(/[＂＇｀｢｣]/gu, mark => mark.normalize('NFKC'))
    .replace(/"[^"\n]*"|“[^”\n]*”|「[^」\n]*」|『[^』\n]*』|«[^»\n]*»|‘[^’\n]*’|\x60[^\x60\n]*\x60|(?<![\p{L}\p{N}])'[^'\n]*'(?![\p{L}\p{N}])/gu, (value, offset: number) => {
      quoted.push(raw.slice(offset + 1, offset + value.length - 1));
      return ' ▫ ';
    })
    .normalize('NFKC').replace(/\s+/gu, ' ').trim();
  const text = input.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').normalize('NFC');
  const typed = typedIntent(text, quoted);
  if (typed !== undefined) return typed;
  const conversion = radixConversion(text);
  if (conversion !== undefined) return conversion;
  const bare = text.replace(/^excel\.functions\./, '');
  const exact = names.get(bare);
  if (exact) return { name: exact, score: 99 };
  if (/^[\w]+(?:\.[\w]+)+$/.test(text)) return;
  const tokens = input.match(/[a-z0-9_]+(?:\.[a-z0-9_]+)*/gi) ?? [];
  const excel = /\b(?:excel|spreadsheet|workbook|worksheet|function|formula|funcion|calcular?|calculate|compute)\b|エクセル|関数|計算/.test(text);
  // In Spanish 'sin' is a preposition. Only promote it in clear function notation,
  // before a numeric argument or when explicitly requested as a function name.
  const sine = /\bsin *(?:[(0-9]|関数|$)|\bsin +(?:of|function)\b|\b(?:funcion|function) sin\b/.test(text);
  let named: string | undefined;
  for (const token of tokens) {
    const key = token.toLowerCase();
    if (key === 'sin' && !sine) continue;
    const name = names.get(key.replace(/^excel\.functions\./, ''));
    if (!name) continue;
    if (key.startsWith('excel.functions.') || /[._]/.test(key)) return { name, score: 96 };
    const common = /^(?:va|pago|tasa|even|odd|sign|log|effect|rate|fact|tan|sec|power|round)$/.test(key);
    if (text.includes(key + '(') || (token === token.toUpperCase() && !common)) return { name, score: 92 };
    if (excel && (!common || token === token.toUpperCase())) named = name;
  }
  const meaning = specialFunctions(text) ?? finance(text) ?? arithmetic(text);
  if (meaning && Object.hasOwn(numericFunctions, meaning)) return { name: meaning, score: 80 };
  if (named) return { name: named, score: 88 };
  if (excel) {
    const match = /(?:\b(?:function|funcion|formula|calculate|calcular|excel) +([a-z0-9]+)\b|([a-z0-9]+) *関数)/.exec(text);
    const key = match?.[1] ?? match?.[2] ?? '';
    const name = names.get(key);
    if (name && (key !== 'sin' || sine)) return { name, score: 88 };
  }
}

export function excelIntent(raw: string) {
  return calculatorDecision(raw) ?? undefined;
}

export function scoreExcel(task: string, op: string): number {
  const prefix = 'excel.functions.';
  const name = op.slice(prefix.length);
  if (!op.startsWith(prefix) || !(Object.hasOwn(numericFunctions, name) || typedNames.get(name.toLowerCase()) === name)) return 0;
  const result = excelIntent(task);
  if (!result) return 0;
  return op === prefix + result.name ? result.score : -1;
}
