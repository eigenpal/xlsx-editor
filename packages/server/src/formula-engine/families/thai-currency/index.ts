/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The Thai currency family of the server formula engine (server-workbook-calculation task 4.3):
// BAHTTEXT (ECMA-376 Part 1, 18.17.7.22), an amount of money as Thai text (`baht-text.ts`).
// Internal to the server.
//
// The entries plug into the connected function table: `EvalContext.functions` of the evaluator, or
// the function map that a connected calculation takes in its constructor. The map grants no status
// in the function register: the name needs its own evidence records. The family needs no option:
// the result depends on the number only, never on the locale of the host.
import type { FunctionEntry } from '../../functions/table';
import { BAHTTEXT } from './baht-text';

/** Each entry of the Thai currency family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([['BAHTTEXT', BAHTTEXT]]);
}
