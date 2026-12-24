/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Four extension spellings of the logical family (server-workbook-calculation task 4.2): IFNA,
 * IFS, SWITCH and XOR. None is a predefined function name of ECMA-376 Part 1, 18.17.2.4, so the
 * standard leaves the semantics of each call unspecified. Each entry follows the rules that the
 * standard gives for the nearest predefined function and the value rules of design D3: IF
 * (18.17.7.147) for the test and for evaluating only the chosen branch, IFERROR (18.17.7.148) for
 * a trapped value, AND and OR (18.17.7.9, 18.17.7.246) for logical lists, the `=` operator of
 * 18.17.2.2 for a SWITCH match, and the error values of 18.17.3. Every case that those rules do not
 * settle is a refusal, `function-not-calculated` with the function name, never a guessed value.
 *
 * - Only the arguments that decide the result are evaluated, in order (design D6, "Inputs"): IFNA
 *   evaluates its fallback only after #N/A; IFS evaluates no value after a false test and nothing
 *   after the chosen value; SWITCH evaluates no result of an unmatched case and nothing after the
 *   chosen result. XOR, like AND and OR, takes every argument until the first that stops it.
 * - An unsupported value stops a call before any later argument: its value is unknown, so it can be
 *   #N/A, a true test or a match. An error stops IFS at its test, and SWITCH at its expression or
 *   at a case value, as an operand error stops the `=` operator (18.17.2.2, the left one first).
 * - A chosen value takes the kind of the argument that the call is in (`own`, as IF and IFERROR do
 *   by design D5). So a reference or an array passes only where several values are expected; where
 *   one value is expected, it gives one value by design D4. A call never spills its own result.
 * - A selected blank cell gives zero in a scalar context. An exhausted list of tests or cases
 *   without a default gives #N/A. XOR skips text in ranges and arrays, as AND and OR do.
 *   The connected writer checks these results through a save and a fresh calculation.
 * - Empty argument slots and an odd IFS argument count remain unsupported.
 * - No function loops or allocates by a value from the file. The work is one step per argument
 *   that the evaluator opens, one step per code unit of each text that SWITCH compares, before it
 *   compares, and one step per cell that XOR reads (`range-reads.ts`).
 */
import {
  booleanValue,
  errorValue,
  numberResult,
  compareValues,
  toLogical,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  inOrder,
  MANY,
  scanArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
  type ValueRule,
} from '../../functions/table';

/** The most arguments of one call: the call size that 18.17.2.4 asks an implementation to support. */
export const MAX_ARGUMENTS = 255;

/** The refusal of a case that no rule settles. */
export const refuse = (name: string): Unsupported => unsupported('function-not-calculated', name);

/** A one-value argument as a function receives it. */
const one = (arg: FunctionArg) => arg as OperandValue | Unsupported;

function chosen(value: FunctionArg, context: FunctionContext): StackValue {
  const result = value ?? numberResult(0);
  return result.kind === 'empty' && context.kind === 'one' ? numberResult(0) : result;
}

/**
 * A call that takes the arguments that `step` asks for, one at a time. `step` gets the index and
 * value of the last argument and gives the next index, or the result.
 */
function lazyCall(
  first: number | StackValue,
  step: (index: number, value: FunctionArg) => number | StackValue
) {
  let next: number | undefined = typeof first === 'number' ? first : undefined;
  let result: StackValue | undefined = typeof first === 'number' ? undefined : first;
  return {
    next: () => next,
    take(index: number, value: FunctionArg) {
      const out = step(index, value);
      if (typeof out === 'number') next = out;
      else {
        next = undefined;
        result = out;
      }
    },
    value: () => result!,
  };
}

/** IFNA (value, value-if-na): the value, or the fallback only when the value is #N/A. */
export const IFNA: FunctionEntry = {
  min: 2,
  max: 2,
  kind: (index): ArgumentKind => (index === 0 ? 'one' : 'own'),
  start: (_count, context) =>
    lazyCall(0, (index, value) => {
      if (index === 1) return chosen(value, context);
      const v = one(value);
      // An unsupported value can be #N/A: it stops the call. Another error is the result.
      if (v.kind === 'error' && v.code === '#N/A') return 1;
      return chosen(v, context);
    }),
};

/** A test of IFS in a logical context (design D3), or the value that stops the call. */
function test(value: OperandValue | Unsupported): boolean | Stop {
  return value.kind === 'unsupported' ? value : toLogical(value);
}

/** IFS (test1, value1, [test2, value2] ...): the value of the first true test. */
export const IFS: FunctionEntry = {
  min: 2,
  max: MAX_ARGUMENTS - 1,
  kind: (index): ArgumentKind => (index % 2 === 0 ? 'one' : 'own'),
  start: (count, context) =>
    lazyCall(count % 2 === 0 ? 0 : refuse('IFS'), (index, value) => {
      if (index % 2 === 1) return chosen(value, context);
      const t = test(one(value));
      if (typeof t !== 'boolean') return t;
      if (t) return index + 1;
      return index + 2 < count ? index + 2 : errorValue('#N/A');
    }),
};

/** The code units that an `=` comparison of two values reads, as the evaluator counts them. */
const textUnits = (a: OperandValue, b: OperandValue) =>
  (a.kind === 'string' ? a.text.length : 0) + (b.kind === 'string' ? b.text.length : 0);

/**
 * SWITCH (expression, value1, result1, [value2, result2] ..., [default]): the result of the first
 * case value equal to the expression by the `=` operator, else the default. A default sits at an
 * odd index, the index of a case value, so it takes one value (`one`), never several.
 */
export const SWITCH: FunctionEntry = {
  min: 3,
  max: MAX_ARGUMENTS,
  kind: (index): ArgumentKind => (index === 0 || index % 2 === 1 ? 'one' : 'own'),
  start(count, context: FunctionContext) {
    const hasDefault = count % 2 === 0;
    const pairsEnd = hasDefault ? count - 1 : count;
    let expression: OperandValue | undefined;
    return lazyCall(0, (index, value) => {
      if (index === 0) {
        const v = one(value);
        if (v.kind === 'unsupported' || v.kind === 'error') return v;
        if (v.kind === 'empty') return refuse('SWITCH');
        expression = v;
        return 1;
      }
      // The default, or the result of a matched case.
      if (index % 2 === 0 || index === pairsEnd) return chosen(value, context);
      const v = one(value);
      if (v.kind === 'unsupported' || v.kind === 'error') return v;
      if (v.kind === 'empty') return refuse('SWITCH');
      context.counter.step(textUnits(expression!, v));
      const equal = compareValues('=', expression!, v);
      if (equal.kind !== 'boolean') return equal as Stop;
      if (equal.value) return index + 1;
      if (index + 2 < pairsEnd) return index + 2;
      return hasDefault ? pairsEnd : errorValue('#N/A');
    });
  },
};

/** A logical value of XOR: as AND and OR read one (18.17.7.9, 18.17.7.246). */
const XOR_VALUES: ValueRule<boolean> = {
  direct: (value) => toLogical(value),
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

/** XOR (logical1, ...): TRUE when an odd number of the logical values are TRUE. */
export const XOR: FunctionEntry = inOrder(1, MAX_ARGUMENTS, MANY, (context) => {
  let found = false;
  let odd = false;
  const visit = (b: boolean) => {
    found = true;
    if (b) odd = !odd;
  };
  return {
    take: (value) => scanArg(value, context, XOR_VALUES, visit),
    value: () => (found ? booleanValue(odd) : errorValue('#VALUE!')),
  };
});
