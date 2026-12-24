/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The connected writer uses these entries for exact, nearest and wildcard searches.
// The writer lookup tests cover the extension forms outside ECMA-376 Part 1, 18.17.2.4.
import type { FunctionEntry } from '../../functions/table';
import { XLOOKUP } from './xlookup';
import { XMATCH } from './xmatch';

/** The lookup entries by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['XLOOKUP', XLOOKUP],
    ['XMATCH', XMATCH],
  ]);
}
