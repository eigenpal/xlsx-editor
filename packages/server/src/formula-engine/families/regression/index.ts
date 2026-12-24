/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The sample and regression functions of ECMA-376 Part 1, 18.17.7: the summaries, variances,
// correlations, regression lines and their arrays, with the compatibility names COVAR, STDEV,
// STDEVP, VAR and VARP.
//
// The entries use the function table of `functions/table.ts`. A caller adds them through the
// `functions` of an evaluation, such as `new Map([...DYNAMIC, ...entries()])` for the scope of
// a connected calculation (`workbook-calculation/execute.ts`), so the default table does not
// change. The extension spellings, such as STDEV.S and COVARIANCE.P, are the entries of
// `families/extra-moments`.
//
// The family takes no dependency: each entry reads only its arguments, the run counter and the
// value reader of its context, so `entries` takes no options.
import type { FunctionEntry } from '../../functions/table';
import { ARRAY_FUNCTIONS } from './arrays';
import { MOMENT_FUNCTIONS } from './moments';
import { PAIRED_FUNCTIONS } from './paired';
import { SCALAR_FUNCTIONS } from './scalars';

/** Each entry of the family, by its folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map([
    ...MOMENT_FUNCTIONS,
    ...PAIRED_FUNCTIONS,
    ...SCALAR_FUNCTIONS,
    ...ARRAY_FUNCTIONS,
  ]);
}
