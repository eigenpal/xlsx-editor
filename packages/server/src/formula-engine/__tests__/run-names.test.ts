/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Incremental and full runs over names and structured references that the run refuses (design
// D6 "Equal results" of the change `workbook-formulas`, task 5.2). A name (ECMA-376 Part 1,
// 18.17.2.5, `CT_DefinedName` 18.2.5) that can read a cell, a table name (18.5.1.2), and a
// structured reference make their formula a reader of every cell, so a change never leaves a
// reader with a stale stored input. A simple name stays exact. An undefined name (18.17.3) and a
// name whose `ST_Formula` text (18.18.35) holds constants only read no cell. Synthetic only.
import { describe, expect, test } from 'bun:test';
import { parseCellRef } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue, FormulaResult } from '../../formula/formula-values';
import { runFormulas } from '../run';
import type { CellRef } from '../source';
import { memorySource, type MemoryCell, type MemoryName, type MemorySource } from './memory-source';

function ref(text: string): CellRef {
  const bang = text.lastIndexOf('!');
  const cell = parseCellRef(text.slice(bang + 1))!;
  return { sheet: text.slice(0, bang), row: cell.row, col: cell.col };
}

/**
 * The formulas, by row: each `D` cell, with its reader `E` = `D` + 1, and the changed cells that
 * reach it. A name that the run refuses and that can read a cell is reached by any change.
 */
const FORMULAS: readonly { text: string; reads: 'any' | readonly string[] }[] = [
  { text: 'Complex+0', reads: 'any' },
  { text: 'Dup+0', reads: 'any' },
  { text: 'SUM(Sales)', reads: 'any' },
  { text: 'Sales[Qty]+0', reads: 'any' },
  { text: 'S!Missing+0', reads: 'any' },
  { text: 'Nowhere!Rate+0', reads: 'any' },
  { text: 'Konst+Text', reads: [] },
  { text: 'NoName+1', reads: [] },
  { text: 'Rate*2', reads: ['S!B1'] },
  { text: '[1]S!Ext+1', reads: [] },
];
const DEFINED: readonly MemoryName[] = [
  { name: 'Complex', text: 'S!$A$1*2' },
  { name: 'Dup', text: 'S!$A$1', scope: 'S' },
  { name: 'Dup', text: 'S!$B$1', scope: 'S' },
  { name: 'Konst', text: '0.2' },
  { name: 'Text', text: '"a"&"b"' },
  { name: 'Rate', text: 'S!$B$1' },
];
const CHANGES: readonly [string, number][] = [
  ['S!A1', 5],
  ['S!B1', 7],
  ['S!Z9', 3],
  ['T!A1', 4],
];

/** The sheets, with a stored value for each formula, as a file holds it. */
function sheets(stored: (cell: string) => CalculatedValue | null) {
  const cells: Record<string, MemoryCell> = { A1: 1, B1: 2 };
  FORMULAS.forEach(({ text }, i) => {
    cells[`D${i + 1}`] = { f: text, stored: stored(`S!D${i + 1}`) };
    cells[`E${i + 1}`] = { f: `D${i + 1}+1`, stored: stored(`S!E${i + 1}`) };
  });
  return { S: cells, T: { A1: 1 } as Record<string, MemoryCell> };
}

const sourceOf = (data: ReturnType<typeof sheets>) =>
  memorySource(
    [
      { name: 'S', cells: data.S },
      { name: 'T', cells: data.T },
    ],
    DEFINED,
    ['Sales']
  );

/** A copy of a source with one value cell changed. */
function changed(source: MemorySource, data: ReturnType<typeof sheets>, at: string, value: number) {
  const { sheet } = ref(at);
  const name = at.slice(at.lastIndexOf('!') + 1);
  return source.with(sheet, { ...data[sheet as 'S' | 'T'], [name]: value });
}

function results(source: MemorySource, dirty?: readonly string[]) {
  const run = runFormulas(source, dirty ? dirty.map(ref) : source.formulas());
  if (run.status !== 'done') throw new Error(run.cap);
  const out = new Map<string, FormulaResult>();
  for (const [sheet, cells] of run.results)
    for (const [cell, value] of cells) out.set(`${sheet}!${cell}`, value);
  return out;
}

/** Two results are equal: the same value, or both unsupported (design D6, "Equal results"). */
function same(a: FormulaResult | undefined, b: FormulaResult | undefined): boolean {
  if (!a || !b) return false;
  if (a.kind === 'unsupported' || b.kind === 'unsupported')
    return a.kind === 'unsupported' && b.kind === 'unsupported';
  return JSON.stringify(a) === JSON.stringify(b);
}

describe('names and structured references that the run refuses (design D6)', () => {
  test('stored values of a file: each formula that a change can change is reached, as in a full run', () => {
    // The file stored numbers for each formula, which the run refuses or calculates.
    const data = sheets(() => ({ kind: 'number', value: 6 }));
    const source = sourceOf(data);
    let checked = 0;
    for (const [at, value] of CHANGES) {
      const after = changed(source, data, at, value);
      const partial = results(after, [at]);
      const full = results(after);
      FORMULAS.forEach(({ reads }, i) => {
        const d = `S!D${i + 1}`;
        const e = `S!E${i + 1}`;
        const can = reads === 'any' || reads.includes(at);
        // A formula that the change can change, and its reader, are reached with the result
        // of a full run. A constant, an undefined name, and an external name are not reached.
        expect([d, partial.has(d), partial.has(e)]).toEqual([d, can, can]);
        if (can) {
          expect([d, same(partial.get(d), full.get(d))]).toEqual([d, true]);
          expect([e, same(partial.get(e), full.get(e))]).toEqual([e, true]);
        }
        checked += 1;
      });
    }
    expect(checked).toBe(CHANGES.length * FORMULAS.length);
  });

  test('stored values of a full run: reached cells equal a full run, others keep their value', () => {
    // The protocol of the property test of D6: start from the results of a full run.
    const first = results(sourceOf(sheets(() => null)));
    const stored = (cell: string): CalculatedValue | null => {
      const result = first.get(cell);
      return result === undefined || result.kind === 'unsupported' ? null : result;
    };
    const data = sheets(stored);
    const source = sourceOf(data);
    for (const [at, value] of CHANGES) {
      const after = changed(source, data, at, value);
      const partial = results(after, [at]);
      const full = results(after);
      for (const [cell, result] of full) {
        if (partial.has(cell)) {
          expect([at, cell, same(partial.get(cell), result)]).toEqual([at, cell, true]);
          continue;
        }
        // A cell that is not reached keeps its stored value: a full run gives it, or both are
        // unsupported.
        const kept = stored(cell);
        const ok =
          kept === null ? result.kind === 'unsupported' : same(kept as FormulaResult, result);
        expect([at, cell, ok]).toEqual([at, cell, true]);
      }
    }
  });
});
