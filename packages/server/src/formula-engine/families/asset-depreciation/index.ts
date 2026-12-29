/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The asset depreciation family of the server formula engine: AMORLINC (ECMA-376 Part 1,
// 18.17.7.8) and AMORDEGRC (18.17.7.7). A caller adds the entries to the functions of a connected
// evaluation; the shared function table does not hold them.
//
// The arguments convert as in the bond family (`bondEntry`): each one is a number, in the order of
// the formula, and the first error or unsupported value is the result. The basis is bracketed in
// the syntax ("[ , [ basis ] ]"), so it can be empty or omitted, and then it is 0. The dates are
// serial days of the workbook date system: `date1904` of `CT_WorkbookPr` (18.2.28), whose schema
// default is false, the 1900 system (18.17.4.1). An open call gives `function-not-calculated` with
// the function name, as the closed list of reasons holds none for a partial mode.
import type { FunctionEntry } from '../../functions/table';
import { bondEntry, notCalculated, type Env, type Numbers } from '../bonds/args';
import type { Calendar } from '../calendar/serial';
import { datesFor, type DateSystem } from '../bonds/calendar';
import { amordegrc, amorlinc, type Amortization, type AmortizationGap } from './amortization';

export { MAX_DEGRESSIVE_PERIODS, type AmortizationGap } from './amortization';

/** The options of the family. */
export interface AssetDepreciationOptions {
  /** The date system of the workbook: true for the 1904 system. False, the default, is 1900. */
  readonly date1904?: boolean;
  readonly calendar?: Calendar;
  /** Called with the gap of each open call, before the call refuses. For diagnostics only. */
  readonly onOpen?: (name: string, gap: AmortizationGap) => void;
}

type Compute = (n: Numbers, env: Env) => Amortization;

const FUNCTIONS: readonly (readonly [string, Compute])[] = [
  ['AMORDEGRC', amordegrc],
  ['AMORLINC', amorlinc],
];

const cache = new Map<DateSystem, ReadonlyMap<string, FunctionEntry>>();

/** The entries of the family for one date system, by folded name. */
export function entries(
  options: AssetDepreciationOptions = {}
): ReadonlyMap<string, FunctionEntry> {
  const dates = datesFor(options);
  const onOpen = options.onOpen;
  const known = onOpen ? undefined : cache.get(dates);
  if (known) return known;
  const map = new Map<string, FunctionEntry>(
    FUNCTIONS.map(([name, compute]) => [
      name,
      // Six required numbers and the optional basis (index 6).
      bondEntry(name, 6, 7, [6], dates, (n, env) => {
        const outcome = compute(n, env);
        if (typeof outcome === 'number' || outcome.kind !== 'open') return outcome;
        onOpen?.(name, outcome.gap);
        return notCalculated(name);
      }),
    ])
  );
  if (!onOpen) cache.set(dates, map);
  return map;
}
