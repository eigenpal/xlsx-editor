/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The function entries of the cash flow family (ECMA-376 Part 1, 18.17.7): cash flows,
// depreciation, investments and annuities. `annuity.ts`, `depreciation.ts`, `rates.ts` and
// `flows.ts` compute each call. A caller adds the entries to the functions of a connected
// evaluation; the shared function table does not hold them.
//
// A one-value parameter (18.17.2.4) takes the implicit intersection of a reference, as the
// committed cases hold for every scalar argument (Y1:Y3 at row 2 reads Y2). A list parameter
// takes several values. The guess of XIRR takes several values too, because the record gives
// #VALUE! for a guess of several cells where an intersection would give a value.
//
// An empty argument is allowed where the syntax of the subclause brackets the argument ("[ , [ pv
// ] ]"), and there it is omitted, except where the record differs (an empty month of DB and an
// empty factor of VDB are open). An open call gives `function-not-calculated` with the function
// name, as the closed list of reasons holds none for a partial mode.
import { unsupported } from '../../../formula/formula-values';
import {
  eager,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import type { Calendar } from '../calendar/serial';
import { cumipmt, cumprinc, fv, ipmt, ispmt, nper, pmt, ppmt, pv, rate } from './annuity';
import { numbers, outcomeOf, type Calc, type CashflowGap, type Outcome } from './calc';
import { db, ddb, sln, syd, vdb } from './depreciation';
import { fvschedule, irr, mirr, npvEntry, xirr, xnpv } from './flows';
import { dollarde, dollarfr, effect, nominal } from './rates';

export type { CashflowGap } from './calc';

/** The options of the entries. */
export interface CashflowOptions {
  readonly calendar?: Calendar;
  /** Called with the gap of each open call, before the call refuses. For diagnostics only. */
  readonly onOpen?: (name: string, gap: CashflowGap) => void;
}

type Scalar = (args: readonly (number | null)[], count: number, context: FunctionContext) => Calc;

/** Each function of one-value parameters: its argument counts, its first empty index, its value. */
const SCALARS: readonly (readonly [string, number, number, number | undefined, Scalar])[] = [
  ['CUMIPMT', 6, 6, undefined, (a) => cumipmt(a)],
  ['CUMPRINC', 6, 6, undefined, (a) => cumprinc(a)],
  ['DB', 4, 5, 4, (a, n) => db(a, n)],
  ['DDB', 4, 5, undefined, (a) => ddb(a)],
  ['DOLLARDE', 2, 2, undefined, (a) => dollarde(a)],
  ['DOLLARFR', 2, 2, undefined, (a) => dollarfr(a)],
  ['EFFECT', 2, 2, undefined, (a) => effect(a)],
  ['FV', 3, 5, 3, (a, _, ctx) => fv(a, ctx)],
  ['IPMT', 4, 6, 4, (a) => ipmt(a)],
  ['ISPMT', 4, 4, undefined, (a) => ispmt(a)],
  ['NOMINAL', 2, 2, undefined, (a) => nominal(a)],
  ['NPER', 3, 5, 3, (a) => nper(a)],
  ['PMT', 3, 5, 3, (a) => pmt(a)],
  ['PPMT', 4, 6, 4, (a) => ppmt(a)],
  ['PV', 3, 5, 3, (a, _, ctx) => pv(a, ctx)],
  ['RATE', 3, 6, 3, (a, _n, c) => rate(a, c)],
  ['SLN', 3, 3, undefined, (a) => sln(a)],
  ['SYD', 4, 4, undefined, (a) => syd(a)],
  ['VDB', 5, 7, 5, (a, n) => vdb(a, n)],
];

type List = (
  args: readonly FunctionArg[],
  context: FunctionContext,
  calendar?: Calendar
) => Outcome;

const one = (): ArgumentKind => 'one';
const many = (): ArgumentKind => 'many';

/** Each function of list parameters: its argument counts, first empty index, kinds, value. */
const LISTS: readonly (readonly [
  string,
  number,
  number,
  number | undefined,
  (i: number) => ArgumentKind,
  List,
])[] = [
  ['FVSCHEDULE', 2, 2, undefined, (i) => (i === 0 ? 'one' : 'many'), fvschedule],
  ['IRR', 1, 2, 1, (i) => (i === 0 ? 'many' : 'one'), irr],
  ['MIRR', 3, 3, undefined, (i) => (i === 0 ? 'many' : 'one'), mirr],
  ['XIRR', 2, 3, 2, many, xirr],
  ['XNPV', 3, 3, undefined, (i) => (i === 0 ? 'one' : 'many'), xnpv],
];

/** The function entries of the cash flow family, by folded name. */
export function entries(options: CashflowOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const out = new Map<string, FunctionEntry>();
  const settle = (name: string, outcome: Outcome) => {
    if (outcome.kind !== 'open') return outcome;
    options.onOpen?.(name, outcome.gap);
    return unsupported('function-not-calculated', name);
  };
  const add = (name: string, entry: FunctionEntry, empty: number | undefined) =>
    out.set(name, empty === undefined ? entry : { ...entry, empty });
  for (const [name, min, max, empty, compute] of SCALARS) {
    const entry = eager(min, max, one, (args, context) => {
      const values = numbers(args, context);
      if (!Array.isArray(values)) return values;
      return settle(name, outcomeOf(compute(values, args.length, context)));
    });
    add(name, entry, empty);
  }
  for (const [name, min, max, empty, kind, compute] of LISTS)
    add(
      name,
      eager(min, max, kind, (args, context) =>
        settle(name, compute(args, context, options.calendar))
      ),
      empty
    );
  out.set(
    'NPV',
    npvEntry((gap) => {
      options.onOpen?.('NPV', gap);
      return unsupported('function-not-calculated', 'NPV');
    })
  );
  return out;
}
