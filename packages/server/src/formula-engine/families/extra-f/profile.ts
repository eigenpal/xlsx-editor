/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The signatures and the profile of the extra F family (server task 4.4).
//
// F.DIST, F.DIST.RT, F.INV, F.INV.RT and F.TEST are not predefined functions of ECMA-376 Part 1,
// 18.17.7: the function register lists them as extensions, and the standard gives no
// syntax, no argument order and no error for them. Each one is read here as another spelling of
// a calculation that a subclause does state:
// - F.DIST.RT(x, df1, df2): FDIST (18.17.7.118), the upper tail P(F > x).
// - F.DIST(x, df1, df2, cumulative): the lower tail P(F <= x) = 1 - FDIST for a TRUE cumulative,
//   else the density of the same F distribution at x. The domain is that of FDIST.
// - F.INV.RT(probability, df1, df2): FINV (18.17.7.121), the x with FDIST(x) = probability.
// - F.INV(probability, df1, df2): FINV(1 - probability, df1, df2), the x with a lower tail of
//   probability.
// - F.TEST(array1, array2): FTEST (18.17.7.128).
//
// ECMA-376 does not state the names, the argument orders, the lower tail or the density. So no
// entry calculates unless a trusted caller states the exact signature text of `SIGNATURES` in
// its profile. A profile is configuration of the host,
// never data of a workbook. A changed signature text no longer matches an old profile.

/** The functions of the family. */
export type ExtraFFunction = 'F.DIST' | 'F.DIST.RT' | 'F.INV' | 'F.INV.RT' | 'F.TEST';

/** The signature that a caller accepts for each function, as an exact text. */
export const SIGNATURES: Readonly<Record<ExtraFFunction, string>> = Object.freeze({
  'F.DIST':
    'F.DIST(x, deg-freedom1, deg-freedom2, cumulative) = 1 - FDIST(x, deg-freedom1, deg-freedom2) when cumulative is TRUE, else the F density at x, on the domain of FDIST',
  'F.DIST.RT': 'F.DIST.RT(x, deg-freedom1, deg-freedom2) = FDIST(x, deg-freedom1, deg-freedom2)',
  'F.INV':
    'F.INV(probability, deg-freedom1, deg-freedom2) = FINV(1 - probability, deg-freedom1, deg-freedom2)',
  'F.INV.RT':
    'F.INV.RT(probability, deg-freedom1, deg-freedom2) = FINV(probability, deg-freedom1, deg-freedom2)',
  'F.TEST': 'F.TEST(array1, array2) = FTEST(array1, array2)',
});

/**
 * The signatures that a trusted caller accepts: each function name with the exact text of
 * `SIGNATURES`. A name that is absent, or that has another text, does not calculate.
 */
export interface ExtraFProfile {
  readonly accepted: ReadonlyMap<string, string>;
}

/** Whether `profile` accepts the stated signature of `name`. */
export const accepts = (profile: ExtraFProfile | undefined, name: ExtraFFunction): boolean =>
  profile?.accepted.get(name) === SIGNATURES[name];

/** A profile that accepts the stated signatures of `names`. For trusted configuration and tests. */
export function profileOf(names: readonly ExtraFFunction[]): ExtraFProfile {
  return Object.freeze({ accepted: new Map(names.map((n) => [n, SIGNATURES[n]] as const)) });
}

/**
 * Why a call that the profile accepts is still not calculated. The family gives
 * `function-not-calculated` with the function name for each one.
 * - `pole`: the density of F.DIST at x = 0 with one degree of freedom in the numerator, which
 *   has no finite value.
 * - `unspecified`: an F.TEST that FTEST (18.17.7.128) leaves unspecified: fewer than 2 values in
 *   an array, or a variance of 0. FTEST refuses the same calls.
 * - `count`: degrees of freedom such as 0.57*100, whose double and 15-digit decimal have
 *   different integer parts.
 * - `kernel`: an incomplete beta function whose continued fraction does not converge in its
 *   bound, or a result that is not finite.
 */
export type ExtraFGap = 'pole' | 'unspecified' | 'count' | 'kernel';
