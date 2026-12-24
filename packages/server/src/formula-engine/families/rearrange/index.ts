/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rearrange family of connected calculation: CHOOSECOLS, CHOOSEROWS, DROP, EXPAND, HSTACK,
// MUNIT, SEQUENCE, TAKE, TOCOL, TOROW, VSTACK, WRAPCOLS and WRAPROWS. These are extensions of the
// register: ECMA-376 defines none of them, so each entry calculates only the forms whose result
// follows from positions alone, and refuses every other form (`grid.ts`).
//
// The connected writer supplies these entries to arguments that take several values.
// They reserve work before allocating a result and never publish a partial array.
import type { FunctionEntry } from '../../functions/table';
import { TOCOL, TOROW, WRAPCOLS, WRAPROWS } from './flatten';
import { CHOOSECOLS, CHOOSEROWS, DROP, TAKE } from './select';
import { MUNIT, SEQUENCE } from './sequence';
import { EXPAND, HSTACK, VSTACK } from './stack';

/** The entries of the rearrange family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['CHOOSECOLS', CHOOSECOLS],
    ['CHOOSEROWS', CHOOSEROWS],
    ['DROP', DROP],
    ['EXPAND', EXPAND],
    ['HSTACK', HSTACK],
    ['MUNIT', MUNIT],
    ['SEQUENCE', SEQUENCE],
    ['TAKE', TAKE],
    ['TOCOL', TOCOL],
    ['TOROW', TOROW],
    ['VSTACK', VSTACK],
    ['WRAPCOLS', WRAPCOLS],
    ['WRAPROWS', WRAPROWS],
  ]);
}
