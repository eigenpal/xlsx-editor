/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the function groups of design D5: evaluate formula text at one cell over a
// memory source, and give the result as text with the steps and the reads that it took.
import { unsupported, type FormulaResult } from '../../formula/formula-values';
import { parseFormulaText } from '../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../engine-limits';
import { evaluateTree } from '../evaluate';
import { nameResolver } from '../names';
import { rangeReader } from '../range-reads';
import { memorySource, type MemoryCell } from './memory-source';

/** A result as text: a value, or the reason and its subject. */
export function show(result: FormulaResult | { status: 'limit' }): string {
  if ('status' in result) return 'limit';
  switch (result.kind) {
    case 'number':
      return String(result.value);
    case 'string':
      return JSON.stringify(result.text);
    case 'boolean':
      return result.value ? 'TRUE' : 'FALSE';
    case 'error':
      return result.code;
    case 'unsupported':
      return result.subject ? `${result.reason} ${result.subject}` : result.reason;
  }
}

/**
 * Evaluate formula text at `at` (S!H2 by default) over the cells of sheet S. Each formula cell
 * input that the evaluation reads is recorded in `events` and is unsupported, as a run gives a
 * reached cell that is not calculated (design D6, "Inputs").
 */
export function evalAt(
  text: string,
  cells: Record<string, MemoryCell> = {},
  limits?: Partial<EngineLimits>,
  at = { row: 1, col: 7 },
  now?: number
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells }]);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const events: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    peek: () => undefined,
    input: (_ref, _cell, subject) => {
      events.push(subject);
      return unsupported('input-not-calculated', subject);
    },
  });
  const context = { sheet: 'S', ...at, counter, references: reader };
  const result = evaluateTree(read.tree, now === undefined ? context : { ...context, now });
  return { value: show(result), steps: counter.steps, text: counter.textUnits, events };
}

/** The value of formula text at S!H2 as text. */
export const value = (text: string, cells?: Record<string, MemoryCell>) =>
  evalAt(text, cells).value;
