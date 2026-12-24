/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The order statistics family of the formula engine (server-workbook-calculation task 4.2): the
// statistical reductions and the compatibility names of ECMA-376 Part 1, 18.17.7 that read a set
// of values and give one number. The entries use the function table of `functions/table.ts`, and
// a caller adds them through the `functions` of an evaluation, so the default table does not
// change. The connected writer gets extension forms from the extra ranks family.
//
// The family takes no dependency: each entry reads only its arguments, the run counter and the
// value reader of its context, so `entries` takes no options.
import type { FunctionEntry } from '../../functions/table';
import { LIST_FUNCTIONS } from './list-functions';
import { POSITION_FUNCTIONS } from './positions';

/** Each entry of the family, by its folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map([...LIST_FUNCTIONS, ...POSITION_FUNCTIONS]);
}
