/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Shared reads of the lookup and reference family: argument stops, integer arguments, and the
// area facts that ROW, COLUMN, ROWS, COLUMNS and AREAS inspect without reading a cell.
import {
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { Reference, StackValue } from '../../evaluate';
import { numberArg, type FunctionArg } from '../../functions/table';
import { integerPart } from '../integer-part';

/** A one-value argument as a function receives it. */
export const one = (arg: FunctionArg | undefined) => arg as OperandValue | Unsupported;

/** The value of a form that the engine does not calculate, with the function name (design D7). */
export const notCalculated = (name: string) => unsupported('function-not-calculated', name);

/** The first unsupported value, then the leftmost error, or undefined (design D3). */
export function stopOf(values: readonly (StackValue | null | undefined)[]): Stop | undefined {
  for (const v of values) if (v && v.kind === 'unsupported') return v;
  for (const v of values) if (v && v.kind === 'error') return v;
  return undefined;
}

/**
 * The integer part of a number argument (design D3 converts it), or the value that stops. The
 * first set reads a position, a count, or a type with a fraction by its integer part (design D5),
 * and this family applies the same rule. A number whose two readings have different integer parts
 * is not calculated (`integer-part.ts`).
 */
export function integerArg(
  name: string,
  value: OperandValue | Unsupported,
  counter: RunCounter
): number | Stop {
  const n = numberArg(value, counter);
  return typeof n === 'number' ? (integerPart(n) ?? notCalculated(name)) : n;
}

/** The shape of a reference: one area, several areas that are not contiguous, or unknown. */
export type AreaShape =
  | { readonly kind: 'one'; readonly area: Reference['areas'][number] }
  | { readonly kind: 'gaps' }
  | { readonly kind: 'unknown' };

/**
 * The shape of a reference, one step for each area before the check. Several areas whose
 * bounding box holds more cells than the sum of their cells leave a cell of the box out, so
 * the cells are not contiguous (18.17.7.42, 18.17.7.43, 18.17.7.281, 18.17.7.282). Other areas
 * can overlap or touch: no rule decides their shape, so it is unknown. Each count is below
 * 2^53: an area holds at most 2^34 cells, and each area of a reference cost the run at least
 * one step, so there are fewer areas than the step cap of design D6 (below 2^18).
 */
export function areaShape(reference: Reference, counter: RunCounter): AreaShape {
  const areas = reference.areas;
  counter.step(areas.length);
  if (areas.length === 1) return { kind: 'one', area: areas[0]! };
  let { top, left, bottom, right } = areas[0]!;
  let cells = 0;
  for (const a of areas) {
    top = Math.min(top, a.top);
    left = Math.min(left, a.left);
    bottom = Math.max(bottom, a.bottom);
    right = Math.max(right, a.right);
    cells += (a.bottom - a.top + 1) * (a.right - a.left + 1);
  }
  const box = (bottom - top + 1) * (right - left + 1);
  return box > cells ? { kind: 'gaps' } : { kind: 'unknown' };
}
