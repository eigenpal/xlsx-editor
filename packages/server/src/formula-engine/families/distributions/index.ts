/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The distributions family of the server formula engine (server-workbook-calculation task 4.4):
// the gamma, beta, chi-squared, F and Student t calls of ECMA-376 Part 1, 18.17.7, that have a
// subclause. Internal to the server.
//
// The entries plug into the connected function table: `EvalContext.functions` of the evaluator,
// or `RunScope.functions` of a connected calculation. The map grants no status in the function
// register: each name needs its own evidence records.
//
// The connected writer registers extension names separately. Their argument lists and tails
// can differ from the calls in this map.
//
// The family needs no option: it reads no clock and no sample.
import type { FunctionEntry } from '../../functions/table';
import { BETA } from './beta';
import { GAMMA } from './gamma';
import { SAMPLES } from './samples';

/** Each entry of the distributions family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([...GAMMA, ...BETA, ...SAMPLES]);
}
