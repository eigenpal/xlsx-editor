/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shared pieces of the extra ranks family (server-workbook-calculation task 4.4): the data set
// reading of the position functions, the k argument, and a call that takes its arguments in order
// with their index. Each piece reuses the helpers of the order statistics family
// (`../order-statistics/values.ts`), so a data set reads, keeps and sorts its numbers with the same
// work as PERCENTILE, QUARTILE, PERCENTRANK and RANK.
import type { OperandValue, Stop, Unsupported } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  inOrder,
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { notCalculated, numberOnly, type Rules } from '../order-statistics/values';

export { notCalculated };

/** One call of a function of fixed arguments: each argument by its index, then the value. */
export interface Steps {
  take(index: number, value: FunctionArg): Stop | undefined;
  value(): StackValue;
}

/** An entry whose arguments go in order (`inOrder`), with their index. */
export function fixed(
  min: number,
  max: number,
  kind: (index: number) => ArgumentKind,
  begin: (context: FunctionContext) => Steps
): FunctionEntry {
  return inOrder(min, max, kind, (context) => {
    const steps = begin(context);
    let index = 0;
    return { take: (value) => steps.take(index++, value), value: () => steps.value() };
  });
}

/** The first argument takes many values, every later one takes one. */
export const DATA_THEN_ONE = (index: number): ArgumentKind => (index === 0 ? 'many' : 'one');

/**
 * The data set of a position function, as for PERCENTILE (Part 1, 18.17.7.248): numbers inside an
 * array or a reference, an error there stops the call, and a number written in its place is a set
 * of one value. Any other value written there is not calculated.
 */
export function dataRules(name: string): Rules {
  return {
    direct: (value) => {
      if (value.kind === 'number') return value.value;
      return value.kind === 'error' ? value : notCalculated(name);
    },
    reference: numberOnly,
    array: numberOnly,
  };
}

/** A one-value argument as a number (design D3). An empty argument is not calculated. */
export function oneNumber(
  value: FunctionArg,
  context: FunctionContext,
  name: string
): number | Stop {
  if (value === null) return notCalculated(name);
  return numberArg(value as OperandValue | Unsupported, context.counter);
}
