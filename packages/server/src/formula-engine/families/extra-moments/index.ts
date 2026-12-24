/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra moments family of the server formula engine:
// the extension spellings COVARIANCE.P, COVARIANCE.S, FORECAST.LINEAR, SKEW.P, STDEV.P,
// STDEV.S, VAR.P and VAR.S. Internal to the server. The default function table omits them.
//
// The entries plug into the connected function table of an explicit profile:
// `EvalContext.functions` of the evaluator, or the function map that a connected calculation
// takes in its constructor. The map grants no status in the function register: each name needs
// its own evidence records. The parser removes a saved `_xlfn.` prefix before the lookup, so the
// keys are the folded names without it. The entries reuse the value readers, bounded lists and
// sums of the regression family (`regression/values.ts`), and take no other dependency, so
// `entries` takes no options.
import type { FunctionEntry } from '../../functions/table';
import { MOMENT_FUNCTIONS } from './moments';
import { PAIRED_FUNCTIONS } from './paired';

/** Each entry of the extra moments family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([...MOMENT_FUNCTIONS, ...PAIRED_FUNCTIONS]);
}
