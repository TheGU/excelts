// Excel stores functions added after 2007 with a prefix and shows #NAME? for the
// bare name. The names are those that XlsxWriter 3.2.9 expands and these later ones:
// DETECTLANGUAGE ENCODEURL GROUPBY IMPORTCSV IMPORTTEXT PERCENTOF PIVOTBY REGEXEXTRACT
// REGEXREPLACE REGEXTEST STOCKHISTORY TRANSLATE TRIMRANGE.
const prefixes = new Map(
  `ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE
BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING.MATH CEILING.PRECISE CHISQ.DIST
CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT
COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DETECTLANGUAGE ENCODEURL ERF.PRECISE
ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH
FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT
FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HYPGEOM.DIST IFNA
IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LET
LOGNORM.DIST LOGNORM.INV MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST
NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTOF PERCENTILE.EXC PERCENTILE.INC
PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC
QUERYSTRING RANK.AVG RANK.EQ REGEXREPLACE REGEXTEST RRI SEC SECH SHEET SHEETS SKEW.P STDEV.P
STDEV.S T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TEXTAFTER TEXTBEFORE TEXTJOIN TRANSLATE
UNICHAR UNICODE VALUETOTEXT VAR.P VAR.S WEBSERVICE WEIBULL.DIST XMATCH XOR Z.TEST ANCHORARRAY
BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND GROUPBY HSTACK IMPORTCSV IMPORTTEXT LAMBDA
MAKEARRAY MAP PIVOTBY RANDARRAY REDUCE REGEXEXTRACT SCAN SEQUENCE SINGLE SORTBY STOCKHISTORY
SWITCH TAKE TEXTSPLIT TOCOL TOROW TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS XLOOKUP`
    .split(/\s+/)
    .map((name) => [name, '_xlfn.']),
);
// Excel puts the worksheet functions of this pair in a second namespace.
prefixes.set('FILTER', '_xlfn._xlws.').set('SORT', '_xlfn._xlws.');

const call = /([A-Za-z][A-Za-z0-9.]*)\(/g;
// Text in quotes is never a call. A bracket starts a structured or external reference.
// The group finds what looks like a name and is none: an error value, a sheet or range
// of sheets, and whole columns. LET(a,SUM(A:A),a) has one parameter and one reference.
const token =
  /"(?:[^"]|"")*"?|'(?:[^']|'')*'?|[[(){},]|(#(?:N\/A|[\p{L}_]+(?:\/0)?[!?]?)|[\p{L}\p{N}\p{M}_.\\$]+(?::[\p{L}\p{N}\p{M}_.\\$]+)?!|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\p{L}\p{N}\p{M}_.\\$(]))|[\p{L}\p{N}\p{M}_.\\$]+/gu;

function bracketEnd(formula: string, index: number): number {
  for (let depth = 0; index < formula.length; index++) {
    const ch = formula[index];
    // An apostrophe escapes a bracket in a column name.
    if (ch === "'") index++;
    else if (ch === '[') depth++;
    else if (ch === ']' && !--depth) return index + 1;
  }
  return index;
}

// Most formulas call no newer function. Find that out without reading the whole syntax.
function mayNeedPrefix(formula: string): boolean {
  call.lastIndex = 0;
  for (let match; (match = call.exec(formula));)
    if (prefixes.has(match[1]!.toUpperCase())) return true;
  return false;
}

// An open parenthesis or array. LET and LAMBDA declare names in one, of which
// each is known from its declaration to the closing parenthesis.
interface Scope {
  names: Set<string> | undefined;
  /** LET alternates names and values. LAMBDA lists its names first. */
  pairs: boolean;
  argument: number;
  start: number;
}
const named = /^(?!_xlpm\.)[\p{L}_\\]/u;
const comma = /\s*,/y;

function declares(formula: string, scope: Scope, start: number, end: number): boolean {
  comma.lastIndex = end;
  return (
    !(scope.pairs && scope.argument % 2) &&
    !formula.slice(scope.start, start).trim() &&
    named.test(formula.slice(start, end)) &&
    // The last argument is the result.
    comma.test(formula)
  );
}

/** The text of a formula as the file stores it. Prefixed names stay as written. */
export function storedFormula(formula: string): string {
  if (!mayNeedPrefix(formula)) return formula;
  const scopes: Scope[] = [];
  let callee = '';
  let out = '';
  let start = 0;
  token.lastIndex = 0;
  for (let match; (match = token.exec(formula));) {
    const [word, fixed] = match;
    const { index } = match;
    const end = token.lastIndex;
    const scope = scopes.at(-1);
    if (word === '[') token.lastIndex = bracketEnd(formula, index);
    else if (word === '(' || word === '{') {
      const names = callee === 'LET' || callee === 'LAMBDA' ? new Set<string>() : undefined;
      scopes.push({ names, pairs: callee === 'LET', argument: 0, start: end });
      callee = '';
    } else if (word === ')' || word === '}') scopes.pop();
    else if (word === ',') {
      if (scope) {
        scope.argument++;
        scope.start = end;
      }
    } else if (!fixed && formula[index - 1] !== '!') {
      const name = word.toUpperCase();
      if (scope?.names && declares(formula, scope, index, end)) scope.names.add(name);
      let prefix: string | undefined;
      if (scopes.some(({ names }) => names?.has(name))) prefix = '_xlpm.';
      else if (formula[end] === '(') {
        callee = name;
        prefix = prefixes.get(name);
      }
      if (prefix === undefined) continue;
      out += formula.slice(start, index) + prefix;
      start = index;
    }
  }
  return out + formula.slice(start);
}
