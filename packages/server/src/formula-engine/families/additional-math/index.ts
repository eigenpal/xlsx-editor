/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The additional math family, by folded name: ACOT, ACOTH, ARABIC, BASE, CEILING.MATH,
// CEILING.PRECISE, COMBINA, COT, COTH, CSC, CSCH, DECIMAL, FLOOR.MATH, FLOOR.PRECISE, PERCENTOF,
// SEC and SECH. Pure and server-only: each entry reads only its arguments through the function
// context, and counts its work on the run counter.
//
// These names extend the standard vocabulary. The writer tests cover the
// supported inputs. Refuse an unverified convention with the function
// name instead of choosing an arbitrary result or error code.
// The parser retains the stored spelling and folds the _xlfn. prefix for lookup.
import type { FunctionEntry } from '../../functions/table';
import { COMBINA } from './counting';
import { MULTIPLES } from './multiples';
import { NUMERALS } from './numerals';
import { PERCENTOF } from './percent';
import { RECIPROCAL } from './reciprocal';

/** The entries of the additional math family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ...RECIPROCAL,
    ...MULTIPLES,
    ...NUMERALS,
    ['COMBINA', COMBINA],
    ['PERCENTOF', PERCENTOF],
  ]);
}
