/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra normal family of the server formula engine (server-workbook-calculation task 4.4):
// the extension names NORM.DIST, NORM.INV, NORM.S.DIST, NORM.S.INV, LOGNORM.DIST, LOGNORM.INV,
// PHI, GAUSS, Z.TEST, CONFIDENCE.NORM and CONFIDENCE.T (`calls.ts`, `ztest.ts`). Internal to the
// server. The connected writer supplies these entries for extension calls.
//
// The entries plug into the connected function table of an explicit profile:
// `EvalContext.functions` of the evaluator, or the function map that a connected calculation
// takes in its constructor. The map grants no status in the function register: each name needs
// its own evidence records. The parser removes a saved `_xlfn.` prefix before the lookup, so the
// keys are the folded names without it. The family reads no clock, locale or date system.
import type { FunctionEntry } from '../../functions/table';
import { SCALAR_ENTRIES } from './calls';
import { ZTEST_ENTRY } from './ztest';

/** Each entry of the extra normal family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([...SCALAR_ENTRIES, ZTEST_ENTRY]);
}
