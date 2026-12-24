/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The transpose family of connected calculation: TRANSPOSE (ECMA-376 Part 1, 18.17.7.327), a
// bounded provider of an array result to an argument that takes several values.
//
// The entry uses the function table interfaces of `functions/table.ts`. A caller passes the map
// as the connected functions of a run, which take precedence over the first set (`callEntry`).
// The connected context supplies the references, the sparse reads (`values`), the step counter
// and the kind of the argument that the call is in. The entry needs no other dependency, so
// `entries` takes no options. The family places no spill and enables no array formula.
import type { FunctionEntry } from '../../functions/table';
import { TRANSPOSE } from './transpose';

/** The entries of the transpose family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([['TRANSPOSE', TRANSPOSE]]);
}
