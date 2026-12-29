/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The argument rule that the normal family shares (server-workbook-calculation task 4.4): the
// arguments stop a call as an operator's operands do (design D3 of `workbook-formulas`), an
// unsupported argument first, then the leftmost error.
import type { OperandValue, Stop, Unsupported } from '../../../formula/formula-values';

/** A one-value argument as the evaluator gives it to a parameter of one value. */
export type Arg = OperandValue | Unsupported;

/** The first unsupported argument, then the leftmost error, or undefined (design D3). */
export function firstStop(args: readonly (Arg | Stop | undefined)[]): Stop | undefined {
  for (const arg of args) if (arg?.kind === 'unsupported') return arg;
  for (const arg of args) if (arg?.kind === 'error') return arg;
  return undefined;
}
