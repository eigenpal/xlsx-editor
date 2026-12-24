/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra beta family of the server formula engine (server-workbook-calculation task 4.4): the
// dotted extension names BETA.DIST, BETA.INV, GAMMA.DIST, GAMMA.INV, GAMMALN.PRECISE,
// EXPON.DIST and WEIBULL.DIST, and GAMMA. ECMA-376 Part 1 has no subclause for any of them.
//
// The connected writer gives this map to
// an evaluation as its `functions`. The family reuses the argument reads, the special functions
// and the inverse search of the distributions family, and the exponential and Weibull entries of
// the discrete family. It reads no clock and no sample, so `entries` takes no options.
import type { FunctionEntry } from '../../functions/table';
import { aliasEntries } from './aliases';
import { betaEntries } from './beta';
import { gammaEntries } from './gamma';

/** Each entry of the extra beta family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([...betaEntries(), ...gammaEntries(), ...aliasEntries()]);
}
