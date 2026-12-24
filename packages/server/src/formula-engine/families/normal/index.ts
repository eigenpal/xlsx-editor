/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The normal family of server-workbook-calculation task 4.4: the function entries that a
// connected calculation gives to `evaluateTree` (`EvalContext.functions`). It calculates the
// normal and lognormal functions of ECMA-376 Part 1, 18.17.7, the confidence function and the
// z-test: CONFIDENCE (18.17.7.47), LOGINV (18.17.7.200), LOGNORMDIST (18.17.7.201), NORMDIST
// (18.17.7.229), NORMINV (18.17.7.230), NORMSDIST (18.17.7.231), NORMSINV (18.17.7.232) and ZTEST
// (18.17.7.356). A name without a subclause is not in the map, so a call
// to it is `function-not-calculated`. The family needs no option from the caller: it reads no
// clock, locale or date system.
import type { FunctionEntry } from '../../functions/table';
import { SCALAR_ENTRIES } from './calls';
import { ZTEST_ENTRIES } from './ztest';

/** The entries of the normal family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([...SCALAR_ENTRIES, ...ZTEST_ENTRIES]);
}
