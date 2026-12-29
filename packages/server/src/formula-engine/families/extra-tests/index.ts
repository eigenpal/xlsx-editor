/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra-tests family of the server formula engine (server-workbook-calculation task 4.4,
// extension list): the dotted Student t and chi-squared names T.DIST, T.DIST.2T, T.DIST.RT,
// T.INV, T.INV.2T, T.TEST, CHISQ.DIST, CHISQ.DIST.RT, CHISQ.INV, CHISQ.INV.RT and CHISQ.TEST.
// Internal to the server.
//
// ECMA-376 Part 1, 18.17.7, has no subclause for these names. Each entry reads its name as a
// form of a legacy call that has one: TDIST (18.17.7.321), TINV (18.17.7.325), TTEST
// (18.17.7.333), CHIDIST (18.17.7.36), CHIINV (18.17.7.37) or CHITEST (18.17.7.38). Where the
// legacy calls disagree, as at a probability with no finite x, the entry refuses (design D7) and
// never gives a guessed value.
//
// A file stores each name with the `_xlfn.` prefix; the parser removes it. The entries plug into
// the connected function table: `EvalContext.functions` of the evaluator, or `RunScope.functions`
// of a connected calculation. The map grants no status in the function register: each name needs
// its own evidence records first.
//
// The family reuses the kernels, searches and argument reads of the distributions family, with
// their bounds and step counts. It needs no option: it reads no clock and no sample.
import type { FunctionEntry } from '../../functions/table';
import { CHI_SQUARED } from './chisq';
import { STUDENT } from './t';

/** Each entry of the extra-tests family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([...STUDENT, ...CHI_SQUARED]);
}
