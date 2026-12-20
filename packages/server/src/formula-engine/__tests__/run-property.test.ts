/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The property test of design D6 (workbook-formulas task 5.2): an isolated run equals a full
// run. The source starts with the results of a full run as the stored values. After a change,
// including a change to the target of a simple name, a run from the changed cells gives each
// reached cell the calculated value of a full run on the changed source, or both runs give an
// unsupported result. Each formula cell that the run does not reach has a full-run result equal
// to its stored value, or both are unsupported. The comparison excludes each reached cell that is
// `blocked` in the full run and neither `circular` nor `blocked` in the isolated run. The test
// uses 200 fixed seeds and an inline `mulberry32`, with no new dependency.
import { describe, expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue, FormulaResult } from '../../formula/formula-values';
import { buildFormulaGraph, reachFormulas } from '../graph';
import { runFormulas } from '../run';
import type { CellRef } from '../source';
import { memorySource, type MemoryCell, type MemoryName, type MemorySheet } from './memory-source';

/** A small seeded generator (mulberry32): the same numbers for the same seed. */
function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const S_CELLS = ['A1', 'B1', 'C1', 'D1', 'A2', 'B2', 'C2', 'D2', 'A3', 'B3', 'C3', 'D3'];
const T_CELLS = ['A1', 'B1', 'A2', 'B2'];
/** `Rate` targets S!A1 in the workbook scope; `Here` targets T!A2 in the scope of S. */
const NAMES: readonly MemoryName[] = [
  { name: 'Rate', text: 'S!$A$1' },
  { name: 'Here', text: 'T!$A$2', scope: 'S' },
];

/** One random formula: operators over numbers, references, names, a range, and a call. */
function formula(next: () => number, depth = 0): string {
  const pick = <T>(list: readonly T[]): T => list[Math.floor(next() * list.length)]!;
  if (depth >= 2 || next() < 0.35) {
    const r = next();
    if (r < 0.2) return String(Math.floor(next() * 10));
    if (r < 0.6) return pick(S_CELLS);
    if (r < 0.72) return `T!${pick(T_CELLS)}`;
    if (r < 0.84) return 'Rate';
    if (r < 0.9) return 'Here';
    if (r < 0.95) return 'S!A1:A3';
    return 'X(1)';
  }
  const r = next();
  if (r < 0.1) return `-${formula(next, depth + 1)}`;
  if (r < 0.15) return `(${formula(next, depth + 1)})%`;
  const op = pick(['+', '-', '*', '/', '=', '<']);
  return `(${formula(next, depth + 1)})${op}(${formula(next, depth + 1)})`;
}

/** A random value or formula of one position. */
function cell(next: () => number): MemoryCell | undefined {
  const r = next();
  if (r < 0.4) return Math.floor(next() * 10);
  if (r < 0.9) return { f: formula(next) };
  return undefined;
}

function sheetsOf(s: Record<string, MemoryCell>, t: Record<string, MemoryCell>): MemorySheet[] {
  return [
    { name: 'S', cells: s },
    { name: 'T', cells: t },
  ];
}

const key = (ref: CellRef) => `${ref.sheet}!${formatCellRef(ref)}`;

/** The results of a run, by `S!B1` text. */
function results(sheets: readonly MemorySheet[], dirty?: readonly CellRef[]) {
  const source = memorySource(sheets, NAMES);
  const run = runFormulas(source, dirty ?? source.formulas());
  if (run.status !== 'done') throw new Error(run.cap);
  const out = new Map<string, FormulaResult>();
  for (const [sheet, cells] of run.results)
    for (const [ref, value] of cells) out.set(`${sheet}!${ref}`, value);
  return out;
}

/** The reached, circular, and blocked cells of a reach. */
function reachOf(sheets: readonly MemorySheet[], dirty?: readonly CellRef[]) {
  const source = memorySource(sheets, NAMES);
  const built = buildFormulaGraph(source);
  if (built.status !== 'done') throw new Error(built.cap);
  const reach = reachFormulas(built.graph, dirty ?? built.graph.formulas.map((x) => x.ref));
  if (reach.status !== 'done') throw new Error(reach.cap);
  return {
    reached: new Set([...reach.order, ...reach.circular, ...reach.blocked].map(key)),
    circular: new Set(reach.circular.map(key)),
    blocked: new Set(reach.blocked.map(key)),
  };
}

/** Both unsupported, or the same calculated value. */
const agree = (
  a: FormulaResult | CalculatedValue | null | undefined,
  b: FormulaResult | undefined
) =>
  a === null || a === undefined || a.kind === 'unsupported'
    ? b?.kind === 'unsupported'
    : JSON.stringify(a) === JSON.stringify(b);

/** The formula text of a cell, or "". */
function textAt(sheets: readonly MemorySheet[], at: string): string {
  const bang = at.indexOf('!');
  const c = sheets.find((x) => x.name === at.slice(0, bang))?.cells[at.slice(bang + 1)];
  return typeof c === 'object' && 'f' in c ? c.f : '';
}

const ref = (sheet: string, text: string): CellRef => {
  const col = text.charCodeAt(0) - 65;
  return { sheet, row: Number(text.slice(1)) - 1, col };
};

describe('an isolated run equals a full run (design D6, property test)', () => {
  test('200 seeds: values, names, cycles, and changes', () => {
    const seen = {
      nameChanges: 0,
      nameReaders: 0,
      cycles: 0,
      excluded: 0,
      reached: 0,
      unreached: 0,
    };
    for (let seed = 1; seed <= 200; seed += 1) {
      const next = mulberry32(seed);
      const s: Record<string, MemoryCell> = { A1: Math.floor(next() * 10) };
      const t: Record<string, MemoryCell> = {};
      for (const at of S_CELLS.slice(1)) {
        const c = cell(next);
        if (c !== undefined) s[at] = c;
      }
      for (const at of T_CELLS) {
        const c = cell(next);
        if (c !== undefined) t[at] = c;
      }
      // The stored values are the results of a full run.
      const first = results(sheetsOf(s, t));
      const stored = (cells: Record<string, MemoryCell>, sheet: string) => {
        const out: Record<string, MemoryCell> = {};
        for (const [at, c] of Object.entries(cells)) {
          if (typeof c !== 'object' || !('f' in c)) {
            out[at] = c;
            continue;
          }
          const r = first.get(`${sheet}!${at}`)!;
          out[at] = { f: c.f, stored: r.kind === 'unsupported' ? null : r };
        }
        return out;
      };
      const s1 = stored(s, 'S');
      const t1 = stored(t, 'T');
      // A change: the target of Rate in one seed of three, and one or two other cells.
      const dirty: CellRef[] = [];
      if (seed % 3 === 0) {
        s1.A1 = Math.floor(next() * 10) + 10;
        dirty.push(ref('S', 'A1'));
        seen.nameChanges += 1;
      }
      for (let k = 1 + Math.floor(next() * 2); k > 0; k -= 1) {
        const onS = next() < 0.75;
        const at = onS
          ? S_CELLS[1 + Math.floor(next() * (S_CELLS.length - 1))]!
          : T_CELLS[Math.floor(next() * 4)]!;
        const target = onS ? s1 : t1;
        const old = target[at];
        const r = next();
        // A new value, a new formula with no stored value, or new text with the old stored value.
        if (r < 0.5) target[at] = Math.floor(next() * 10) + 20;
        else if (r < 0.75 || typeof old !== 'object' || !('f' in old))
          target[at] = { f: formula(next) };
        else target[at] = { ...old, f: formula(next) };
        dirty.push(ref(onS ? 'S' : 'T', at));
      }
      const changed = sheetsOf(s1, t1);
      const part = results(changed, dirty);
      const full = results(changed);
      const partReach = reachOf(changed, dirty);
      const fullReach = reachOf(changed);
      if (partReach.circular.size > 0) seen.cycles += 1;
      expect([seed, [...part.keys()].sort()]).toEqual([seed, [...partReach.reached].sort()]);
      for (const [at, value] of part) {
        seen.reached += 1;
        if (
          fullReach.blocked.has(at) &&
          !partReach.circular.has(at) &&
          !partReach.blocked.has(at)
        ) {
          seen.excluded += 1;
          continue;
        }
        if (seed % 3 === 0 && textAt(changed, at).includes('Rate')) seen.nameReaders += 1;
        expect([seed, at, agree(value, full.get(at))]).toEqual([seed, at, true]);
      }
      // Each formula cell that the run does not reach keeps its stored value.
      for (const sheet of changed)
        for (const [at, c] of Object.entries(sheet.cells)) {
          const name = `${sheet.name}!${at}`;
          if (typeof c !== 'object' || !('f' in c) || part.has(name)) continue;
          seen.unreached += 1;
          expect([seed, name, agree(c.stored, full.get(name))]).toEqual([seed, name, true]);
        }
    }
    // The seeds cover each rule of the comparison.
    expect(seen.nameChanges).toBe(66);
    for (const [what, count] of Object.entries(seen))
      expect([what, count > 0]).toEqual([what, true]);
  });
});
