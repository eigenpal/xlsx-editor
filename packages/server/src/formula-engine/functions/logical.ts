/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The logical group of the formula engine (design D5, task 6.2): IF (ECMA-376 Part 1,
// 18.17.7.147), AND (18.17.7.9), OR (18.17.7.246), NOT (18.17.7.233), and IFERROR (18.17.7.148).
//
// - IF evaluates its test, then only the branch that it returns, with the kind of the argument
//   that the call is in (`own`, design D5): `=IF(TRUE,1,INDIRECT("A1"))` is 1, and
//   `=SUM(IF(TRUE,A1:A3))` sums the range. An empty branch is 0, and a missing third argument is
//   FALSE, as 18.17.7.147 states. The graph still records the references of both branches.
// - IFERROR evaluates its value, then its fallback only when the value is an error of 18.17.3.
//   18.17.7.148 reads an empty value or fallback as "", and design D3 as 0: the measured record
//   decides. A scalar result is 0 (`IferrorEmptyValue`, `IferrorEmptyFallback`). A list preserves
//   an empty cell (`CountIferrorValue` and `AverageIferrorValue`). The value takes one
//   value by the implicit intersection, also inside an argument that takes several values: the
//   record decides `=SUM(IFERROR(A1:A3,0))` in row 2 with an error in A2, and holds 0
//   (`SumIferrorRange`). The fallback takes the kind of the argument that the call is in.
// - A test in a logical context follows design D3: a number is true when it is not 0, an empty
//   value is false, and text gives `text-conversion`. An error or an unsupported value stops.
// - AND and OR take their arguments in order (`inOrder`). In an array or a reference, text and
//   empty cells are skipped (18.17.7.9, 18.17.7.246); a number counts as a logical value, as
//   the examples of both subclauses do. A value written in the list reads as in a logical
//   context. The first error or unsupported value stops the call, also after the result is
//   known, because both subclauses evaluate every argument. With no logical value, AND is
//   #VALUE! (18.17.7.9); 18.17.7.246 does not specify OR, and the record holds #VALUE!
//   (`OrText`, design D5).
import {
  booleanValue,
  errorValue,
  numberResult,
  toLogical,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../formula/formula-values';
import type { StackValue } from '../evaluate';
import {
  eager,
  inOrder,
  MANY,
  ONE,
  scanArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionEntry,
  type ValueRule,
} from './table';

/** A one-value argument as a function receives it. */
const one = (arg: FunctionArg) => arg as OperandValue | Unsupported;

/** A test in a logical context (design D3), or the value that stops the call. */
function test(value: OperandValue | Unsupported): boolean | Stop {
  return value.kind === 'unsupported' ? value : toLogical(value);
}

/**
 * IF: the test first, then the one branch that the test picks, or none. An empty branch is 0;
 * with no third argument, a false test is FALSE (18.17.7.147).
 */
const IF: FunctionEntry = {
  min: 2,
  max: 3,
  // `IF(A1,,1)` and `IF(A1,1,)` are calls of 18.17.7.147; an empty test is not.
  empty: 1,
  kind: (index): ArgumentKind => (index === 0 ? 'one' : 'own'),
  start(count) {
    let branch = 0; // 0: the test is next; 1 or 2: that branch is next; -1: done
    let result: StackValue = booleanValue(false);
    return {
      next: () => (branch === -1 ? undefined : branch),
      take(index, value) {
        if (index === 0) {
          const t = test(one(value));
          if (typeof t !== 'boolean') {
            result = t;
            branch = -1;
          } else if (t) branch = 1;
          else branch = count > 2 ? 2 : -1;
          return;
        }
        result = value === null ? numberResult(0) : value;
        branch = -1;
      },
      value: () => result,
    };
  },
};

/** IFERROR: the value first, then the fallback only when the value is an error. */
const IFERROR: FunctionEntry = {
  min: 2,
  max: 2,
  kind: (index): ArgumentKind => (index === 0 ? 'cell' : 'own'),
  start(_count, context) {
    let next: number | undefined = 0;
    let result: StackValue = numberResult(0);
    return {
      next: () => next,
      take(index, value) {
        const v = value as StackValue;
        next = index === 0 && v.kind === 'error' ? 1 : undefined;
        if (next === undefined) {
          result = v.kind === 'empty' && context.kind === 'one' ? numberResult(0) : v;
        }
      },
      value: () => result,
    };
  },
};

/** A logical value of AND and OR: as in a logical context in the list, numbers inside. */
const LOGICALS: ValueRule<boolean> = {
  direct(value) {
    return toLogical(value);
  },
  inside(value) {
    switch (value.kind) {
      case 'boolean':
        return value.value;
      case 'number':
        return value.value !== 0;
      case 'error':
        return value;
      default:
        return 'skip';
    }
  },
};

/** AND or OR over every argument, in order: `all` for AND, else any. */
function logical(all: boolean): FunctionEntry {
  return inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
    let found = false;
    let result = all;
    const visit = (b: boolean) => {
      found = true;
      if (b !== all) result = !all;
    };
    return {
      take: (value) => scanArg(value, context, LOGICALS, visit),
      value: () => (found ? booleanValue(result) : errorValue('#VALUE!')),
    };
  });
}

/** The entries of the logical group, by folded name. */
export const LOGICAL: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['IF', IF],
  ['AND', logical(true)],
  ['OR', logical(false)],
  [
    'NOT',
    eager(1, 1, ONE, (args) => {
      const t = test(one(args[0]!));
      return typeof t === 'boolean' ? booleanValue(!t) : t;
    }),
  ],
  ['IFERROR', IFERROR],
]);
