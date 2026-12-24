// Static input rules for x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40).
// The function name and the argument list follow 18.17.2.4. The extra names
// and their stored spellings have separate entry and copy tests in
// extension-input.test.ts. They do not add calculation to the editor.
interface Signature {
  readonly min: number;
  readonly max: number;
  readonly emptyFrom: number;
}
const calls = new Map<string, Signature>();

// A shorter list and an empty slot are distinct. By default a supplied
// argument must have an expression. An empty slot counts toward the maximum.
function accept(names: string, min: number, max = min, emptyFrom = max) {
  for (const name of names.split(' ')) calls.set(name, { min, max, emptyFrom });
}

accept('ACOT ACOTH ARABIC COT COTH CSC CSCH ERF.PRECISE ERFC.PRECISE', 1);
accept('GAMMA GAMMALN.PRECISE GAUSS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN', 1);
accept('ISOWEEKNUM MUNIT NORM.S.INV PHI SEC SECH UNICHAR UNICODE', 1);
accept(
  'BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST',
  2
);
accept('COMBINA COVARIANCE.P COVARIANCE.S DAYS DECIMAL F.TEST IFNA NORM.S.DIST PERCENTOF', 2);
accept(
  'PERCENTILE.EXC PERCENTILE.INC PERMUTATIONA QUARTILE.EXC QUARTILE.INC T.DIST.2T T.DIST.RT T.INV T.INV.2T',
  2
);
accept('BINOM.INV CHISQ.DIST CONFIDENCE.NORM CONFIDENCE.T EXPON.DIST F.DIST.RT F.INV F.INV.RT', 3);
accept('FORECAST.LINEAR GAMMA.INV LOGNORM.INV NORM.INV PDURATION POISSON.DIST RRI T.DIST', 3);
accept('BINOM.DIST F.DIST GAMMA.DIST LOGNORM.DIST NEGBINOM.DIST NORM.DIST T.TEST WEIBULL.DIST', 4);
accept('HYPGEOM.DIST', 5);

accept('FORMULATEXT ISFORMULA', 1);
accept('SHEET SHEETS', 0, 1);
accept('ARRAYTOTEXT', 1, 2, 1);
accept('CEILING.PRECISE FLOOR.PRECISE', 1, 2);
accept('CEILING.MATH FLOOR.MATH NUMBERVALUE', 1, 3);
accept('BASE FILTER PERCENTRANK.EXC PERCENTRANK.INC', 2, 3);
accept('RANK.AVG RANK.EQ WRAPCOLS WRAPROWS Z.TEST', 2, 3, 2);
accept('BINOM.DIST.RANGE', 3, 4);
accept('BETA.INV', 3, 5, 3);
accept('BETA.DIST', 4, 6, 4);
accept('TEXTAFTER TEXTBEFORE TEXTSPLIT', 2, 6, 2);
accept('XLOOKUP', 3, 6, 3);
accept('XMATCH', 2, 4, 2);
accept('SORT', 1, 4, 1);
accept('SORTBY', 2, 255, 2);
accept('SEQUENCE', 1, 4, 0);
accept('RANDARRAY', 0, 5, 0);
accept('DROP TAKE', 2, 3, 1);
accept('EXPAND', 2, 4, 1);
accept('TOCOL TOROW TRIMRANGE UNIQUE', 1, 3, 1);
accept('CHOOSECOLS CHOOSEROWS', 2, 255);
accept('HSTACK VSTACK', 1, 254);
accept('CONCAT MODE.MULT MODE.SNGL SKEW.P STDEV.P STDEV.S VAR.P VAR.S XOR', 1, 255);
accept('IFS', 2, 254);
accept('AGGREGATE MAXIFS MINIFS SWITCH', 3, 255);

export function extensionName(spelling: string): string {
  const full = spelling.toUpperCase();
  if (full === '_XLFN._XLWS.FILTER' || full === '_XLFN._XLWS.SORT') return full.slice(12);
  if (full === '_XLFN.FILTER' || full === '_XLFN.SORT') return full;
  return full.replace(/^_XLFN\./, '');
}

export function storedExtension(key: string): string {
  return (key === 'SORT' || key === 'FILTER' ? '_xlfn._xlws.' : '_xlfn.') + key;
}

/** A checked extension can appear inside a binding, never as a callback by itself. */
export function extensionAccepts(
  key: string,
  slots: readonly { start: number; end: number }[]
): boolean {
  const rule = calls.get(key);
  const n = slots.length;
  if (!rule || n < rule.min || n > rule.max) return false;
  const empty = (i: number) => i >= n || slots[i]!.start === slots[i]!.end;
  for (let i = 0; i < n; i++) {
    if (empty(i) && (i < rule.emptyFrom || (key === 'SORTBY' && i % 2 === 1))) return false;
  }
  if (key === 'IFS') return n % 2 === 0;
  if (key === 'MAXIFS' || key === 'MINIFS') return n % 2 === 1;
  if (key === 'TAKE' || key === 'DROP' || key === 'EXPAND') return !empty(1) || !empty(2);
  if (key === 'SEQUENCE') return !empty(0) || !empty(1);
  return true;
}
