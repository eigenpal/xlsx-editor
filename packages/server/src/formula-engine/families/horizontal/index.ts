/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The horizontal lookup family of connected calculation: HLOOKUP (ECMA-376 Part 1, 18.17.7.143).
//
// The entry uses the function table interfaces of `functions/table.ts`. A caller passes the map
// as the connected functions of a run, which take precedence over the first set (`callEntry`).
// The connected context supplies the position, the references, the sparse reads (`values`) and
// the step counter. The search is the MATCH entry of the first set (`functions/lookup.ts`), which
// the module reads directly, so `entries` takes no options.
import type { FunctionEntry } from '../../functions/table';
import { HLOOKUP } from './hlookup';

/** The entries of the horizontal lookup family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([['HLOOKUP', HLOOKUP]]);
}
