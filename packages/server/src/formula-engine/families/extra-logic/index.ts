/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra logical family of the server formula engine (server-workbook-calculation task 4.2):
// IFNA, IFS, SWITCH and XOR (`logic.ts`). The connected writer registers these entries.
//
// The entries plug into the connected function table of an explicit profile:
// `EvalContext.functions` of the evaluator, or the function map that a connected calculation
// takes in its constructor. The map grants no status in the function register: each name needs its
// own evidence records. The parser removes a saved `_xlfn.` prefix before the lookup, so the keys
// are the folded names without it.
import type { FunctionEntry } from '../../functions/table';
import { IFNA, IFS, SWITCH, XOR } from './logic';

/** Each entry of the extra logical family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['IFNA', IFNA],
    ['IFS', IFS],
    ['SWITCH', SWITCH],
    ['XOR', XOR],
  ]);
}
