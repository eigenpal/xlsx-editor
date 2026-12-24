// Independent examples for x:f (CT_CellFormula, 18.3.1.40). Each one
// moves the first argument from A1 to B2. The other arguments stay fixed.
// These check stored spelling and references only (18.17.2.3, 18.17.2.4).
export const extensionExamples = new Map<string, string>();
function sample(names: string, args: string) {
  for (const name of names.split(' ')) extensionExamples.set(name, args);
}

sample('ACOT ACOTH ARABIC ARRAYTOTEXT CEILING.MATH CEILING.PRECISE COT COTH CSC CSCH', '(a1)');
sample('ERF.PRECISE ERFC.PRECISE FLOOR.MATH FLOOR.PRECISE GAMMA GAMMALN.PRECISE GAUSS', '(a1)');
sample('IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISOWEEKNUM MUNIT NORM.S.INV', '(a1)');
sample('NUMBERVALUE PHI SEC SECH SKEW.P STDEV.P STDEV.S TRIMRANGE UNICHAR UNICODE', '(a1)');
sample('MODE.MULT MODE.SNGL TOCOL TOROW UNIQUE VAR.P VAR.S XOR', '(a1)');
sample('FORMULATEXT ISFORMULA SHEET SHEETS', '(a1)');
sample('BASE DECIMAL', '(a1,10)');
sample('BITAND BITLSHIFT BITOR BITRSHIFT BITXOR', '(a1,3)');
sample(
  'CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST COMBINA COVARIANCE.P COVARIANCE.S',
  '(a1,1)'
);
sample('DAYS F.TEST IFNA NORM.S.DIST PERCENTILE.EXC PERCENTILE.INC PERCENTOF', '(a1,1)');
sample('PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA QUARTILE.EXC QUARTILE.INC', '(a1,1)');
sample('RANK.AVG RANK.EQ T.DIST.2T T.DIST.RT T.INV T.INV.2T Z.TEST', '(a1,1)');
sample('BETA.INV BINOM.INV CHISQ.DIST CONFIDENCE.NORM CONFIDENCE.T EXPON.DIST', '(a1,2,1)');
sample('F.DIST.RT F.INV F.INV.RT FORECAST.LINEAR GAMMA.INV LOGNORM.INV NORM.INV', '(a1,2,1)');
sample('PDURATION POISSON.DIST RRI T.DIST', '(a1,2,1)');
sample('BINOM.DIST.RANGE', '(a1,0.5,2)');
sample('BETA.DIST BINOM.DIST F.DIST GAMMA.DIST LOGNORM.DIST NEGBINOM.DIST', '(a1,1,2,TRUE)');
sample('NORM.DIST T.TEST WEIBULL.DIST', '(a1,1,2,1)');
sample('HYPGEOM.DIST', '(a1,2,3,5,FALSE)');
sample('AGGREGATE', '(9,6,a1)');
sample('MAXIFS MINIFS', '(a1,$B$1,1)');
sample('IFS', '(a1,1,TRUE,2)');
sample('SWITCH', '(a1,1,3,5)');
sample('CONCAT HSTACK VSTACK', '(a1,1)');
sample('CHOOSECOLS CHOOSEROWS WRAPCOLS WRAPROWS', '(a1,1)');
sample('DROP TAKE EXPAND', '(a1,,1)');
sample('FILTER', '(a1,TRUE,0)');
sample('SORT', '(a1,1,-1)');
sample('SORTBY', '(a1,$C$1,1)');
sample('RANDARRAY SEQUENCE', '(a1,2,1,3)');
sample('TEXTAFTER TEXTBEFORE TEXTSPLIT', '(a1,"-")');
sample('XLOOKUP', '(a1,$B$1,$C$1,,0)');
sample('XMATCH', '(a1,$B$1,0)');
