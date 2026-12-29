/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The discrete family of the formula engine (server task 4.4): the binomial, hypergeometric,
// negative binomial and Poisson distributions, and the exponential and Weibull distributions, of
// ECMA-376 Part 1, 18.17.7.
//
// `entries()` gives the entries by folded name, in the shape of the function table
// (`functions/table.ts`). A caller gives them to an evaluation as its `functions`, alone or
// merged with other entries. The family reads only its arguments and the run counter.
import type { FunctionEntry } from '../../functions';
import { continuousEntries } from './continuous';
import { countEntries } from './counts';

/** The entries of the discrete family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map([...countEntries(), ...continuousEntries()]);
}
