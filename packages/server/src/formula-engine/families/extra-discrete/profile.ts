/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The signatures and the profile of the extra discrete family (server-workbook-calculation task
// 4.4).
//
// BINOM.DIST, BINOM.DIST.RANGE, BINOM.INV, HYPGEOM.DIST, NEGBINOM.DIST, POISSON.DIST and
// PERMUTATIONA are not predefined functions of ECMA-376 Part 1, 18.17.7: the function register
// lists them as extensions, and the standard gives no syntax, no argument order and no
// error for them. Each one is read here as another spelling of, or a sum of, a calculation that
// a subclause does state:
// - BINOM.DIST: BINOMDIST (18.17.7.32), with the same arguments.
// - BINOM.DIST.RANGE: a sum of the masses of BINOMDIST (18.17.7.32) over a range of counts.
// - BINOM.INV: CRITBINOM (18.17.7.64), with the same arguments.
// - HYPGEOM.DIST: HYPGEOMDIST (18.17.7.146), and the sum of its masses up to a count.
// - NEGBINOM.DIST: NEGBINOMDIST (18.17.7.225), and the sum of its masses up to a count.
// - POISSON.DIST: POISSON (18.17.7.254), with the same arguments.
// - PERMUTATIONA: the number of ordered selections with repetition, number ^ number-chosen,
//   with the arguments of PERMUT (18.17.7.250).
//
// ECMA-376 does not state the names, the argument orders, the added cumulative arguments, the
// range rule or the error codes outside the stated subclauses. So no entry calculates unless a
// trusted caller states the exact signature text of
// `SIGNATURES` in its profile. A profile is configuration of the host, never data of a workbook.
// A changed signature text no longer matches an old profile.

/** The functions of the family. */
export type ExtraDiscreteFunction =
  | 'BINOM.DIST'
  | 'BINOM.DIST.RANGE'
  | 'BINOM.INV'
  | 'HYPGEOM.DIST'
  | 'NEGBINOM.DIST'
  | 'POISSON.DIST'
  | 'PERMUTATIONA';

/** The signature that a caller accepts for each function, as an exact text. */
export const SIGNATURES: Readonly<Record<ExtraDiscreteFunction, string>> = Object.freeze({
  'BINOM.DIST':
    'BINOM.DIST(number-s, trials, probability-s, cumulative) = BINOMDIST(number-s, trials, probability-s, cumulative)',
  'BINOM.DIST.RANGE':
    'BINOM.DIST.RANGE(trials, probability-s, number-s[, number-s2]) = sum of BINOMDIST(k, trials, probability-s, FALSE) for k from number-s to number-s2, number-s2 = number-s when omitted, counts truncated toward zero; #NUM! unless 0 <= number-s <= number-s2 <= trials and 0 <= probability-s <= 1',
  'BINOM.INV': 'BINOM.INV(trials, probability-s, alpha) = CRITBINOM(trials, probability-s, alpha)',
  'HYPGEOM.DIST':
    'HYPGEOM.DIST(sample-s, number-sample, population-s, number-pop, cumulative) = HYPGEOMDIST(sample-s, number-sample, population-s, number-pop) when cumulative is FALSE; the sum of HYPGEOMDIST(k, number-sample, population-s, number-pop) for k from max(0, number-sample - number-pop + population-s) to sample-s when TRUE; #NUM! as HYPGEOMDIST',
  'NEGBINOM.DIST':
    'NEGBINOM.DIST(number-f, number-s, probability-s, cumulative) = NEGBINOMDIST(number-f, number-s, probability-s) when cumulative is FALSE; the sum of NEGBINOMDIST(k, number-s, probability-s) for k from 0 to number-f when TRUE; #NUM! as NEGBINOMDIST',
  'POISSON.DIST': 'POISSON.DIST(x, mean, cumulative) = POISSON(x, mean, cumulative)',
  PERMUTATIONA:
    'PERMUTATIONA(number, number-chosen) = number ^ number-chosen, 0 ^ 0 = 1, both truncated as PERMUT truncates them; #NUM! when number < 0 or number-chosen < 0',
});

/** The functions of the family, in register order. */
export const FUNCTIONS: readonly ExtraDiscreteFunction[] = Object.freeze(
  Object.keys(SIGNATURES) as ExtraDiscreteFunction[]
);

/**
 * The signatures that a trusted caller accepts: each function name with the exact text of
 * `SIGNATURES`. A name that is absent, or that has another text, does not calculate.
 */
export interface ExtraDiscreteProfile {
  readonly accepted: ReadonlyMap<string, string>;
}

/** Whether `profile` accepts the stated signature of `name`. */
export const accepts = (
  profile: ExtraDiscreteProfile | undefined,
  name: ExtraDiscreteFunction
): boolean => profile?.accepted.get(name) === SIGNATURES[name];

/** A profile that accepts the stated signatures of `names`. For trusted configuration and tests. */
export function profileOf(names: readonly ExtraDiscreteFunction[]): ExtraDiscreteProfile {
  return Object.freeze({ accepted: new Map(names.map((n) => [n, SIGNATURES[n]] as const)) });
}
