/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The array order family of connected calculation: SORT, SORTBY, UNIQUE, FILTER and TRIMRANGE.
// ECMA-376 Part 1 does not define these names: they are extension functions of the identifier
// register. The connected writer adds them to its calculation table.
//
// The entries use the function table interfaces of `functions/table.ts`. A caller that has an
// explicit profile for them passes the map as the connected functions of a run, which take
// precedence over the first set (`callEntry`). Each entry gives its array, or its reference, only
// to an argument that takes several values; where one value is expected it is
// `function-not-calculated` and reads nothing. The family places no spill and enables no array
// formula.
//
// The parser folds a name to ASCII upper case and removes a `_xlfn.` prefix. A stored `_xlws.`
// prefix stays in the formula. The evaluator resolves it for SORT and FILTER only.
import type { FunctionEntry } from '../../functions/table';
import { FILTER } from './filter';
import { SORT, SORTBY } from './sort';
import { TRIMRANGE } from './trimrange';
import { UNIQUE } from './unique';

/** The entries of the array order family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['SORT', SORT],
    ['SORTBY', SORTBY],
    ['UNIQUE', UNIQUE],
    ['FILTER', FILTER],
    ['TRIMRANGE', TRIMRANGE],
  ]);
}
