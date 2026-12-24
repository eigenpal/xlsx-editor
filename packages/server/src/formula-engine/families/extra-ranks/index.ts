/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra ranks family of the server formula engine (server-workbook-calculation task 4.4): the
// extension names MODE.MULT, MODE.SNGL, PERCENTILE.EXC, PERCENTILE.INC, PERCENTRANK.EXC,
// PERCENTRANK.INC, QUARTILE.EXC, QUARTILE.INC, RANK.AVG and RANK.EQ. Internal to the server.
// The connected writer selects these entries. ECMA-376 omits these names. Each module
// states the function with a subclause that it follows, and each difference from it. A caller
// that opts in passes the map to a run as its connected functions. The parser removes a saved
// `_xlfn.` prefix before the lookup, so the keys are the folded names.
//
// The family takes no option and no dependency beyond the order statistics family, whose
// helpers and entries it reuses.
import type { FunctionEntry } from '../../functions/table';
import { ALIASES } from './aliases';
import { EXCLUSIVE } from './exclusive';
import { MODE_MULT } from './mode-mult';
import { PERCENT_RANKS } from './percent-rank';
import { RANK_AVG } from './rank-avg';

/** Each entry of the family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ...ALIASES,
    ...EXCLUSIVE,
    ...PERCENT_RANKS,
    ['RANK.AVG', RANK_AVG],
    ['MODE.MULT', MODE_MULT],
  ]);
}
