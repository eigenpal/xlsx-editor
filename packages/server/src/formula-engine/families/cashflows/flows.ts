/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cash flow functions over lists: FVSCHEDULE (ECMA-376 Part 1, 18.17.7.130), IRR
// (18.17.7.173), MIRR (18.17.7.216), NPV (18.17.7.236), XIRR (18.17.7.349) and XNPV (18.17.7.350).
//
// A reference reads its existing cells only, one step each (`FunctionContext.values`), so an
// empty cell is never visited, and a list holds only the values that exist.
//
// - NPV: sum of value_i/(1+rate)^i over the values that the list includes, in order. A number is
//   included. In an array or a reference a text and an empty cell are skipped (subclause and
//   record). The subclause skips a logical value and an error there too, but the record counts a
//   logical value of a reference and returns the error of a reference: open. The subclause also
//   skips a written error and a written text that is no number, against the usual reading of an
//   argument, with no record: open. A written logical value and a written number text are
//   included (subclause).
// - FVSCHEDULE: principal times the product of (1 + rate). An empty cell is no interest
//   (subclause). Any other value that is no number gives #VALUE! in the subclause, but the record
//   skips a text: open.
// - IRR and MIRR: a text, a logical value and an empty cell of the values are skipped
//   (subclauses). An error there has no evidence: open. Values with no change of sign give #NUM!
//   (IRR) or #DIV/0! (MIRR) in the subclauses, and #N/A or #VALUE! in the record: open.
// - IRR: the values have exactly one change of sign, so one rate above -1 solves them (rule of
//   signs), and `root.ts` finds it from any estimate. Values with several changes of sign can have
//   several rates: open. A guess above 1 that does not settle gives #NUM! in the subclause and
//   #N/A in the record (guess 2): open. A guess at or below -1 has no discount factor: open.
// - MIRR: the formula of the subclause, with n the count of included values.
// - XNPV: sum of P_i/(1+rate)^((d_i - d_1)/365). XIRR solves it for zero. A date drops its time
//   ("Time information in the date arguments is ignored"). The subclauses give #NUM! where the
//   record differs: rate at most 0 (XNPV, the record gives a value), values and dates of
//   different counts (the record gives #VALUE!), a date before the first date (the record of XIRR
//   gives a value), and no change of sign (XIRR, the record gives #VALUE!): open. A value or a date
//   that is no number, or an empty cell between them, has no evidence: open.
// - Dates use the workbook calendar (ECMA-376 Part 1, 18.2.28, x:workbookPr,
//   CT_WorkbookPr, 18.17.4.1 and Part 4, 15.3.4). Without a known system,
//   only dates with an unambiguous difference are usable.
// - XIRR: the values, merged by date, have exactly one change of sign, so one rate above -1 solves
//   them. `root.ts` finds it, whatever the guess, well within the 0.000001 percent of the
//   subclause. The record gives the same rate for guess 0.1, 1 and 2. A guess of several cells gives
//   #VALUE! (the record); a guess array of several values has no evidence: open. Several changes of
//   sign: open.
// - IRR and XIRR read their whole list in each step of the solution. A run holds a fixed count of
//   those steps for all of them. A call that needs more is open, and the other formulas go on. A
//   second calculation of an unchanged workbook does not calculate that call.
import {
  errorValue,
  numberResult,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import { coefficient, deviation, ratio } from '../reductions/binary';
import { DiscountedSum, reinvestedReturn } from './discount';
import { dayOfSerial, type Calendar } from '../calendar/serial';
import { Product } from '../reductions/lists';
import {
  balancingRate,
  listPass,
  mergeAmount,
  recallRate,
  rememberRate,
  signOrder,
  type Amounts,
  type Columns,
} from './root';
import type { StackValue } from '../../evaluate';
import { isMultiValue } from '../../range-reads';
import {
  inOrder,
  numberArg,
  scanArg,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import {
  eitherError,
  growth,
  newton,
  numbers,
  open,
  type CashflowGap,
  type Open,
  type Outcome,
} from './calc';

/** The count of values of a value: the cells of a reference, the items of an array, else 1. */
function sizeOf(value: StackValue): number {
  if (value.kind === 'array') return value.items.length;
  if (value.kind !== 'reference') return 1;
  let n = 0;
  for (const a of value.areas) n += (a.bottom - a.top + 1) * (a.right - a.left + 1);
  return n;
}

/**
 * The numbers of a list of values (IRR and MIRR): a text, a logical value and an empty value are
 * skipped. A written error stops; an error inside a reference or an array is open.
 */
function loose(arg: FunctionArg, context: FunctionContext): number[] | Stop | Open {
  if (arg === null) return [];
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'error') return arg;
  const out: number[] = [];
  let gap: Open | undefined;
  const stop = context.values(arg, (v) => {
    if (v.kind === 'number') out.push(v.value);
    else if (v.kind === 'error') {
      gap = open('list-value');
      return false;
    }
    return true;
  });
  return stop ?? gap ?? out;
}

/**
 * The numbers of a list of values or dates (XNPV and XIRR): every value is a number and no cell is
 * empty, else the list is open. A written error stops.
 */
function strict(arg: FunctionArg, context: FunctionContext): number[] | Stop | Open {
  if (arg === null) return open('list-value');
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  const out: number[] = [];
  let gap: Open | undefined;
  const stop = context.values(arg, (v) => {
    if (v.kind !== 'number') {
      gap = open('list-value');
      return false;
    }
    out.push(v.value);
    return true;
  });
  if (stop) return stop;
  if (gap) return gap;
  return out.length === sizeOf(arg) ? out : open('list-value');
}

/** Whether a read gave a list. */
const isList = (x: number[] | Stop | Open): x is number[] => Array.isArray(x);

/** The gap of amounts that do not have exactly one change of sign in order of time. */
function signGap(amounts: Amounts): CashflowGap | undefined {
  const changes = signOrder(amounts);
  if (changes === 0) return 'sign-change';
  return changes > 1 ? 'multiple-roots' : undefined;
}

/** The outcome of the search for the rate of a list, which the run remembers. */
function searched(amounts: Amounts, columns: Columns, context: FunctionContext): Outcome {
  const rate = balancingRate(amounts, context.counter);
  if (rate === 'work') return open('list-steps');
  if (rate === undefined) return open('no-convergence');
  rememberRate(context.counter, columns, rate);
  return numberResult(rate);
}

/** NPV(rate, argument-list). `refuse` gives the stop of an open call. */
export function npvEntry(refuse: (gap: CashflowGap) => Unsupported): FunctionEntry {
  return inOrder(
    2,
    Number.POSITIVE_INFINITY,
    (i) => (i === 0 ? 'one' : 'many'),
    (context) => {
      let rate = 0;
      let k = 0;
      const sum = new DiscountedSum();
      let first = true;
      const visit = (v: number) => {
        k += 1;
        if (rate > -1) sum.add(coefficient(v), -k * Math.log1p(rate));
        else sum.addFactor(coefficient(v), Math.pow(1 + rate, -k));
      };
      const rule = {
        direct(v: OperandValue, c: FunctionContext): number | 'skip' | Stop {
          // A written error, or a text that is no number (#VALUE!), is open.
          const n = numberArg(v, c.counter);
          if (typeof n === 'number') return n;
          return n.kind === 'error' ? refuse('list-value') : n;
        },
        inside(v: OperandValue): number | 'skip' | Stop {
          if (v.kind === 'number') return v.value;
          if (v.kind === 'string' || v.kind === 'empty') return 'skip';
          return refuse('list-value');
        },
      };
      return {
        take(value) {
          if (first) {
            first = false;
            const r = numberArg(value as OperandValue | Unsupported, context.counter);
            if (typeof r !== 'number') return r;
            rate = r;
            return undefined;
          }
          return scanArg(value, context, rule, visit);
        },
        value: () => numberResult(sum.value()),
      };
    }
  );
}

/** FVSCHEDULE(principal, schedule). */
export function fvschedule(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const p = numbers([args[0]!], context);
  if (!Array.isArray(p)) return p;
  const schedule = args[1]!;
  if (schedule === null) return open('list-value');
  if (schedule.kind === 'unsupported' || schedule.kind === 'error') return schedule;
  const product = new Product();
  product.multiply(p[0]!);
  let gap: Open | undefined;
  const stop = context.values(schedule, (v) => {
    if (v.kind === 'number') product.multiply(1 + v.value);
    else if (v.kind !== 'empty') {
      gap = open('list-value');
      return false;
    }
    return true;
  });
  return stop ?? gap ?? numberResult(product.value());
}

/** IRR(values, [guess]). */
export function irr(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const values = loose(args[0]!, context);
  if (!isList(values)) return values;
  const g = numbers(args.length > 1 ? [args[1]!] : [], context);
  if (!Array.isArray(g)) return g;
  const n = values.length;
  const guess = g[0] ?? 0.1;
  if (n > 0 && guess > -1 && guess <= MAX_ESTIMATE) {
    const known = recallRate(context.counter, [values]);
    if (known !== undefined) return numberResult(known);
  }
  if (!listPass(context.counter, n)) return open('list-steps');
  const amounts: Amounts = Array.from(values, (v, i) => [i, v] as const);
  const gap = signGap(amounts);
  if (gap) return open(gap);
  if (guess <= -1) return open('no-convergence');
  const first = values.findIndex((v) => v !== 0);
  // The values have one rate, so an estimate up to 100 percent cannot change the result. For a
  // larger one, the committed cases return an error although the rate exists. There the
  // iteration starts from the estimate and has to settle. A leading block of zero values is a
  // common discount factor. It can hide a rate from the iteration, and it is no reason to refuse.
  if (guess > MAX_ESTIMATE && first === 0) {
    let room = true;
    const charge = () => (room = listPass(context.counter, n));
    if (newton(guess, (rate) => netValue(values, rate), charge) === undefined)
      return open(room ? 'no-convergence' : 'list-steps');
  }
  // Two consecutive payments determine a linear equation for the growth factor.
  if (n - first === 2) {
    const a = coefficient(values[first]!);
    const rate = ratio(-a - coefficient(values[first + 1]!), a);
    return rate > -1 && Number.isFinite(rate) ? numberResult(rate) : open('no-convergence');
  }
  if (n - first === 3 && values[first + 2] !== 0) {
    const rate = twoPeriodRate(values[first]!, values[first + 1]!, values[first + 2]!);
    if (rate !== undefined) return numberResult(rate);
  }
  return searched(amounts, [values], context);
}

// With one change of sign, the first and last payments have opposite signs.
// Multiply the discounted sum by the square of growth g (18.17.7.173).
// The equation a*g² + b*g - c = 0 has one positive root, with a,c > 0.
// The first list pass already counts the three amounts. No search is needed.
function twoPeriodRate(first: number, middle: number, last: number): number | undefined {
  const a = coefficient(Math.abs(first));
  const b = coefficient(first < 0 ? -middle : middle);
  const c = coefficient(Math.abs(last));
  const balance = c - a - b;
  if (balance === 0n) return 0;
  const root = deviation(b * b + 4n * a * c, 1n);
  // Leave a root outside the normal range to the scaled logarithmic search.
  if (!Number.isFinite(root) || root < 2 ** -1022) return undefined;
  const d = coefficient(root);
  let rate: number;
  if (a + 2n * b >= 4n * c) {
    // For g <= 1/2 form the positive growth factor before subtracting one.
    const growth = b >= 0n ? ratio(2n * c, d + b) : ratio(d - b, 2n * a);
    rate = growth - 1;
  } else {
    // Solve for g - 1 directly. Retain even a one-unit difference between
    // the payments, and never subtract nearly equal rounded terms.
    const slope = 2n * a + b;
    rate = slope >= 0n ? ratio(2n * balance, d + slope) : ratio(d - slope, 2n * a);
  }
  return rate > -1 && Number.isFinite(rate) ? rate : undefined;
}

/** The largest estimate of IRR that needs no iteration of its own: 100 percent for a period. */
const MAX_ESTIMATE = 1;

/** The sum of v_i x^i with x = 1/(1+rate), by Horner's rule, and its derivative by the rate. */
function netValue(values: readonly number[], rate: number) {
  const x = 1 / (1 + rate);
  let f = 0;
  let df = 0;
  for (let i = values.length - 1; i >= 0; i -= 1) {
    df = df * x + f;
    f = f * x + values[i]!;
  }
  return { f, slope: -x * x * df };
}

/** MIRR(values, finance-rate, reinvest-rate). */
export function mirr(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const values = loose(args[0]!, context);
  if (!isList(values)) return values;
  const rates = numbers(args.slice(1), context);
  if (!Array.isArray(rates)) return rates;
  const [finance, reinvest] = rates as [number, number];
  if (!values.some((v) => v > 0) || !values.some((v) => v < 0)) return open('sign-change');
  const n = values.length;
  context.counter.step(n);
  // -NPV(rrate, positives)*(1+rrate)^n and NPV(frate, negatives)*(1+frate), term by term.
  let positive = 0;
  let negative = 0;
  for (let i = 0; i < n; i += 1) {
    const v = values[i]!;
    if (v > 0) positive += v * growth(reinvest, n - 1 - i).g;
    else if (v < 0) negative += v * growth(finance, -i).g;
  }
  const ratio = -positive / negative;
  if (
    finance > -1 &&
    reinvest > -1 &&
    (!Number.isFinite(ratio) || ratio < 1e-290 || !Number.isFinite(negative))
  ) {
    context.counter.step(n);
    return numberResult(reinvestedReturn(values, finance, reinvest));
  }
  return numberResult(Math.expm1(Math.log(ratio) / (n - 1)));
}

/** The serial dates of 18.17.4.1 in both date systems, and outside both. */
const BOTH_LOW = 0;
const BOTH_HIGH = 2957004;
const ANY_LOW = -695055;
const ANY_HIGH = 2958466;

/**
 * The values and the days of XNPV and XIRR, or the outcome that stops. `outside` marks a date
 * outside both date systems: the caller gives #NUM! after its own open modes.
 */
function schedule(
  valuesArg: FunctionArg,
  datesArg: FunctionArg,
  context: FunctionContext,
  calendar?: Calendar
): { values: number[]; days: number[]; outside: boolean } | Stop | Open {
  const values = strict(valuesArg, context);
  if (!isList(values) && values.kind !== 'open') return values;
  const dates = strict(datesArg, context);
  if (!isList(dates) && dates.kind !== 'open') return dates;
  if (!isList(values)) return values;
  if (!isList(dates)) return dates;
  if (values.length !== dates.length) return open('count-mismatch');
  const days = dates.map(Math.floor);
  if (calendar) {
    let gap = false;
    for (let i = 0; i < days.length; i++) {
      const day = dayOfSerial(calendar, days[i]!);
      if (day === 'range') return errorValue('#NUM!');
      if (day === 'gap') gap = true;
      else days[i] = day;
    }
    if (gap) return open('date-range');
  }
  if (days.some((d) => d < days[0]!)) return open('date-order');
  const outside = !calendar && dates.some((d) => d < ANY_LOW || d >= ANY_HIGH);
  if (!calendar && !outside && dates.some((d) => d < BOTH_LOW || d >= BOTH_HIGH))
    return open('date-range');
  return { values, days, outside };
}

/** XNPV(rate, values, dates). */
export function xnpv(
  args: readonly FunctionArg[],
  context: FunctionContext,
  calendar?: Calendar
): Outcome {
  const r = numbers([args[0]!], context);
  if (!Array.isArray(r)) return r;
  const rate = r[0]!;
  const s = schedule(args[1]!, args[2]!, context, calendar);
  if ('kind' in s) return s;
  if (rate <= 0) return open('domain');
  if (s.outside) return errorValue('#NUM!');
  context.counter.step(s.values.length);
  const l = Math.log1p(rate);
  const sum = new DiscountedSum();
  for (let i = 0; i < s.values.length; i += 1)
    sum.add(coefficient(s.values[i]!), (-(s.days[i]! - s.days[0]!) / 365) * l);
  return numberResult(sum.value());
}

/**
 * The guess of XIRR, which is checked only: its value, a stop, `shape` for a reference of several
 * cells (#VALUE!, the record), or open for an array of several values.
 */
function guessOf(
  arg: FunctionArg | undefined,
  context: FunctionContext
): Stop | Open | 'shape' | undefined {
  if (arg === undefined || arg === null) return undefined;
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  if (isMultiValue(arg)) return arg.kind === 'reference' ? 'shape' : open('guess-shape');
  let one: OperandValue = { kind: 'empty' };
  const stop = context.values(arg, (v) => void (one = v));
  if (stop) return stop;
  const n = numberArg(one, context.counter);
  return typeof n === 'number' ? undefined : n;
}

/** XIRR(values, dates, [guess]). */
export function xirr(
  args: readonly FunctionArg[],
  context: FunctionContext,
  calendar?: Calendar
): Outcome {
  const s = schedule(args[0]!, args[1]!, context, calendar);
  if ('kind' in s && s.kind === 'unsupported') return s;
  const guess = guessOf(args[2], context);
  if (guess !== undefined && guess !== 'shape') return guess;
  if ('kind' in s) return s;
  const columns: Columns = [s.values, s.days];
  if (guess === undefined && s.values.length > 0) {
    const known = recallRate(context.counter, columns);
    if (known !== undefined) return numberResult(known);
  }
  // Add all values for a day exactly. The solver needs no order: it reads the first and
  // the last day of each sign.
  if (!listPass(context.counter, s.values.length)) return open('list-steps');
  const grouped = new Map<number, number | bigint>();
  for (let i = 0; i < s.values.length; i += 1)
    mergeAmount(grouped, (s.days[i]! - s.days[0]!) / 365, s.values[i]!);
  const amounts: Amounts = Array.from(grouped);
  const gap = signGap(amounts);
  if (gap) return open(gap);
  const error = eitherError(s.outside ? '#NUM!' : undefined, guess ? '#VALUE!' : undefined);
  if (error !== undefined) return typeof error === 'string' ? errorValue(error) : error;
  return searched(amounts, columns, context);
}
