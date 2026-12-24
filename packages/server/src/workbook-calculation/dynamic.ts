/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Bind the reference that this call returns. Reading it is still the job of
// the scalar or aggregate consumer. This keeps empty positions observable
// without allocating the range (ECMA-376 Part 1, 18.17.7.167, 18.17.7.245).
import {
  MAX_COLS,
  MAX_ROWS,
  columnLetters,
  formatCellRef,
  tokenizeFormula,
} from '@xlsx-editor.dev/core/store';
import {
  errorValue,
  toText,
  toLogical,
  unsupported,
  type OperandValue,
  type Unsupported,
} from '../formula/formula-values';
import { parseFormula } from '../formula/parser';
import {
  eager,
  numberArg,
  type FunctionContext,
  type FunctionArg,
  type FunctionEntry,
} from '../formula-engine/functions/table';
import type { CellRef } from '../formula-engine/source';

const single = (value: FunctionArg) => value as OperandValue | Unsupported;
const refError = () => errorValue('#REF!');

// A1 and R1C1 are text here, never a second expression to execute
// (ECMA-376 Part 1, 18.17.2.3.1 and 18.17.2.3.2).
function r1c1(text: string, origin: CellRef): string | undefined {
  const offset = text.lastIndexOf('!') + 1;
  const ref = text.slice(offset);
  if (ref.length > 78) return;
  const parts = ref.split(':');
  if (parts.length > 2) return;
  const axis = (absolute: string | undefined, relative: string | undefined, current: number) =>
    absolute !== undefined ? Number(absolute) - 1 : current + Number(relative ?? 0);
  const cells: string[] = [];
  let kind: 'R' | 'C' | 'cell' | undefined;
  for (const part of parts) {
    const whole = /^([RC])(?:(\d{1,7})|\[([+-]?\d{1,7})\])?$/i.exec(part);
    if (whole) {
      const letter = whole[1]!.toUpperCase() === 'R' ? 'R' : 'C';
      if (kind && kind !== letter) return;
      kind = letter;
      const pos = axis(whole[2], whole[3], kind === 'R' ? origin.row : origin.col);
      if (pos < 0 || pos >= (kind === 'R' ? MAX_ROWS : MAX_COLS)) return;
      cells.push(kind === 'R' ? String(pos + 1) : columnLetters(pos + 1));
      continue;
    }
    if (kind && kind !== 'cell') return;
    kind = 'cell';
    const m = /^R(?:(\d{1,7})|\[([+-]?\d{1,7})\])?C(?:(\d{1,7})|\[([+-]?\d{1,7})\])?$/i.exec(part);
    if (!m) return;
    const row = axis(m[1], m[2], origin.row),
      col = axis(m[3], m[4], origin.col);
    if (row < 0 || row >= MAX_ROWS || col < 0 || col >= MAX_COLS) return;
    cells.push(formatCellRef({ row, col }));
  }
  if (kind !== 'cell' && cells.length === 1) cells.push(cells[0]!);
  return text.slice(0, offset) + cells.join(':');
}
function indirect(args: readonly FunctionArg[], context: FunctionContext) {
  for (const arg of args) if (arg?.kind === 'unsupported') return arg;
  const first = single(args[0]!);
  if (first.kind === 'unsupported' || first.kind === 'error') return first;
  const flag = args[1] ? single(args[1]) : ({ kind: 'boolean', value: true } as const);
  if (flag.kind === 'unsupported' || flag.kind === 'error') return flag;
  const a1 = toLogical(flag);
  if (typeof a1 !== 'boolean') return a1;
  const text = toText(first, context.counter);
  if (typeof text !== 'string') return text;
  if (!context.references || !context.position)
    return unsupported('outside-subset', 'dynamic-range');
  context.counter.step(text.length + 1);
  const spelling = a1 ? text : r1c1(text, context.position);
  if (!spelling) return refError();
  const tokens = tokenizeFormula(spelling);
  if (!tokens.ok) return refError();
  context.counter.step(tokens.tokens.length);
  const parsed = parseFormula(tokens.tokens);
  if (!parsed.ok) return refError();
  const node = parsed.tree.nodes[parsed.tree.root]!;
  // 18.17.7.167 lists no structured reference as ref-text, and no record shows its result.
  if (node.kind === 'structured') return unsupported('outside-subset', 'structured-reference');
  if (node.kind !== 'reference' && node.kind !== 'name') return refError();
  const value = context.references.node(node, []);
  if (value.kind === 'reference' || value.kind === 'unsupported') return value;
  return refError();
}
function offset(args: readonly FunctionArg[], context: FunctionContext) {
  for (const arg of args) if (arg?.kind === 'unsupported') return arg;
  const base = args[0];
  if (base?.kind === 'error' || base?.kind === 'unsupported') return base;
  if (base?.kind !== 'reference' || base.areas.length !== 1) return errorValue('#VALUE!');
  const a = base.areas[0]!;
  const sizes = [0, 0, a.bottom - a.top + 1, a.right - a.left + 1];
  for (let i = 1; i < args.length; i++) {
    const arg = args[i];
    if (!arg) continue;
    const value = numberArg(single(arg), context.counter);
    if (typeof value !== 'number') return value;
    sizes[i - 1] = Math.trunc(value);
  }
  if (sizes[2]! <= 0 || sizes[3]! <= 0) return refError();
  const top = a.top + sizes[0]!,
    left = a.left + sizes[1]!;
  const bottom = top + sizes[2]! - 1,
    right = left + sizes[3]! - 1;
  if (top < 0 || left < 0 || bottom >= MAX_ROWS || right >= MAX_COLS) return refError();
  return {
    kind: 'reference' as const,
    sheet: base.sheet,
    areas: [{ ...a, top, left, bottom, right }],
  };
}

export const DYNAMIC: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['INDIRECT', { ...eager(1, 2, () => 'one', indirect), empty: 1 }],
  ['OFFSET', { ...eager(3, 5, (i) => (i === 0 ? 'many' : 'one'), offset), empty: 3 }],
]);
