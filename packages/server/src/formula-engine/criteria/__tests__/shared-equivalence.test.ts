/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Each conditional call (ECMA-376 Part 1, 18.17.7.20, 18.17.7.21, 18.17.7.55, 18.17.7.56,
// 18.17.7.307 and 18.17.7.308) over the shared scans of a pass, against a direct comparison of
// every position. The direct reading keeps no index, no list of matches, and no earlier result.
import { expect, test } from 'bun:test';
import type { OperandValue } from '../../../formula/formula-values';
import type { MemoryCell } from '../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits } from '../../engine-limits';
import { CRITERIA_SPECS } from '../conditional';
import { cellMatches, parseCriterion, type Outcome } from '../criteria';
import { pass } from './pass-eval';

/** A fixed sequence of numbers from 0 to 1, so each run checks the same formulas. */
function sequence(seed: number) {
  let state = seed;
  const next = () => {
    state = (Math.imul(state, 1103515245) + 12345) >>> 0;
    return ((state >>> 8) & 0xffffff) / 0x1000000;
  };
  return {
    next,
    below: (n: number) => Math.floor(next() * n),
    pick: <T>(list: readonly T[]): T => list[Math.floor(next() * list.length)]!,
  };
}

type Values = Readonly<Record<string, MemoryCell>>;
interface Criterion {
  readonly text: string;
  readonly value: OperandValue;
}
const text = (value: string): Criterion => ({
  text: JSON.stringify(value),
  value: { kind: 'string', text: value },
});
const number = (value: number): Criterion => ({
  text: String(value),
  value: { kind: 'number', value },
});
const logical = (value: boolean): Criterion => ({
  text: value ? 'TRUE' : 'FALSE',
  value: { kind: 'boolean', value },
});

/** A range of one or two columns. */
interface Block {
  readonly cols: string;
  readonly top: number;
  readonly bottom: number;
}
const refOf = (b: Block) => `${b.cols[0]}${b.top}:${b.cols.at(-1)}${b.bottom}`;
const sizeOf = (b: Block) => (b.bottom - b.top + 1) * b.cols.length;
/** The value at a position of a range, row by row. */
const valueAt = (cells: Values, b: Block, offset: number) =>
  valueOf(cells, b.cols[offset % b.cols.length]!, b.top + Math.floor(offset / b.cols.length));

function valueOf(cells: Values, col: string, row: number): OperandValue {
  const cell = cells[col + row];
  if (cell === undefined) return { kind: 'empty' };
  if (typeof cell === 'number') return { kind: 'number', value: cell };
  if (typeof cell === 'string') return { kind: 'string', text: cell };
  if (typeof cell === 'boolean') return { kind: 'boolean', value: cell };
  if (typeof cell === 'object' && 'error' in cell) return { kind: 'error', code: cell.error };
  throw new Error('the grid has values only');
}

/** The result of a call by one comparison for each position and criterion. */
function direct(
  cells: Values,
  name: string,
  target: Block | null,
  pairs: readonly { readonly range: Block; readonly criterion: Criterion }[]
): string {
  const spec = CRITERIA_SPECS.get(name)!;
  const counter = new RunCounter(resolveEngineLimits());
  const parsed = pairs.map(({ criterion }) => {
    const value = parseCriterion(criterion.value, spec.rules, counter);
    if (!('readings' in value)) throw new Error('each criterion of the test parses');
    return value;
  });
  const verdicts = (offset: number) =>
    parsed.map((criterion, i) =>
      cellMatches(criterion, valueAt(cells, pairs[i]!.range, offset), spec.rules, counter)
    );
  const together = (list: readonly Outcome[]): Outcome =>
    list.includes(false) ? false : (list.find((v) => v !== true) ?? true);
  const refusal = (v: Outcome) =>
    typeof v === 'object' && v.kind === 'unsupported'
      ? v.reason
      : `function-not-calculated ${name}`;
  const size = sizeOf(pairs[0]!.range);
  if (!target) {
    let count = 0;
    let stop: { rank: number; verdict: Outcome } | undefined;
    for (let offset = 0; offset < size; offset += 1) {
      const v = together(verdicts(offset));
      if (v === true) count += 1;
      if (typeof v !== 'object') continue;
      // The first range with a value names the refusal. A position with no value comes last.
      const first = pairs.findIndex(({ range }) => valueAt(cells, range, offset).kind !== 'empty');
      const rank = first < 0 ? pairs.length : first;
      if (!stop || rank < stop.rank) stop = { rank, verdict: v };
    }
    return stop ? refusal(stop.verdict) : String(count);
  }
  const selected: number[] = [];
  for (let offset = 0; offset < size; offset += 1) {
    const value = valueAt(cells, target, offset);
    if (value.kind === 'empty') continue;
    const v = together(verdicts(offset));
    if (v === false) continue;
    if (v !== true) return refusal(v);
    if (value.kind === 'number') selected.push(value.value);
    else if (value.kind === 'boolean' && spec.logicalTarget) selected.push(Number(value.value));
    else return `function-not-calculated ${name}`;
  }
  const sum = selected.reduce((a, b) => a + b, 0);
  if (spec.reduce === 'sum') return String(sum);
  if (selected.length === 0)
    return spec.reduce === 'average' ? '#DIV/0!' : `function-not-calculated ${name}`;
  if (spec.reduce === 'average') return String(sum / selected.length);
  return String(spec.reduce === 'max' ? Math.max(...selected) : Math.min(...selected));
}

const MIXED: readonly MemoryCell[] = [
  ...[0, 1, 2, 3, 5, -4, 0.3, 0.1 + 0.2, 435, 4.35 * 100, 12],
  ...['a', 'A', 'b', 'North', 'north', 'x1', '3', '+3', '435', '\u00e9', '', 'TRUE', '1.5'],
  true,
  false,
  { error: '#N/A' },
];
const LABELS: readonly MemoryCell[] = ['North', 'NORTH', 'South', 'East', 'a', 'b'];
const CRITERIA: readonly Criterion[] = [
  ...[0, 1, 3, 0.3, 0.1 + 0.2, 435, 4.35 * 100, 12].map(number),
  ...['a', 'north', '\u00e9', '', '>3', '>=3', '<3', '<=435', '>=435', '<>3', '<>a', '>b'].map(
    text
  ),
  ...['n*', '*', '?', '~*', '1*', '=3', '=a', '>0', '<100'].map(text),
  logical(true),
  logical(false),
];
const NAMES = [...CRITERIA_SPECS.keys()];

test('an extended scan keeps the text matches and notices the first number or logical value', () => {
  const cells = { A1: 'AP-101', A2: 'ap-101', A3: '1 to 30', A5: 46390, A6: true };
  const book = pass(cells);
  for (const label of ['AP-101', '1 to 30', 'May-24']) {
    for (const [top, bottom] of [
      [1, 4],
      [1, 5],
      [1, 4],
      [2, 6],
      [6, 6],
      [1, 6],
    ] as const) {
      const range = { cols: 'A', top, bottom };
      const formula = `COUNTIF(${refOf(range)},"${label}")`;
      const expected = direct(cells, 'COUNTIF', null, [{ range, criterion: text(label) }]);
      expect(book.run(formula).value).toEqual(expected);
      expect(book.alone(formula).value).toEqual(expected);
    }
  }
});

/** The formulas of one pass, and their results in the pass, alone, and by direct comparison. */
function compare(seed: number, kind: 'mixed' | 'labels' | 'numbers', formulas: number) {
  const s = sequence(seed);
  const cells: Record<string, MemoryCell> = {};
  const rows = kind === 'numbers' ? 60 : s.pick([6, 12, 40]);
  for (const col of ['A', 'B', 'C', 'D'])
    for (let row = 1; row <= rows; row += 1) {
      if (s.next() < 0.1) continue;
      const amount = s.below(45) * 2 - 20;
      const other =
        kind === 'mixed'
          ? s.pick(MIXED)
          : kind === 'labels'
            ? s.pick(LABELS)
            : // Next to a bound at 15 significant digits, or equal to it.
              amount + s.pick([0, 0, 0, 1e-14]);
      cells[col + row] = col === 'D' ? amount : other;
    }
  const book = pass(cells, s.pick([undefined, undefined, 80]));
  const bound = () => text(s.pick(['>', '>=', '<', '<=']) + (s.below(45) * 2 - 20));
  const few = [s.pick(CRITERIA), s.pick(CRITERIA), s.pick(CRITERIA)];
  for (let i = 0; i < formulas; i += 1) {
    const top = s.pick([1, 1, 1, 2, 1 + s.below(rows)]);
    const height = s.pick([rows, rows, 1 + Math.floor((i * rows) / formulas), 5]);
    const wide = s.next() < 0.15;
    const block = (cols: string, first = top): Block => ({
      cols,
      top: first,
      bottom: first + height - 1,
    });
    const name = s.pick(NAMES);
    const { layout } = CRITERIA_SPECS.get(name)!;
    const size = layout === 'pair' || layout === 'tail' ? 1 : s.pick([1, 2, 2, 3, 5, 8]);
    // The ranges of one call can overlap and start on different rows.
    const shifted = s.next() < 0.5;
    const pairs = Array.from({ length: size }, () => ({
      range: block(s.pick(wide ? ['AB', 'BC'] : ['A', 'B', 'C']), top + (shifted ? s.below(4) : 0)),
      criterion: kind === 'numbers' && s.next() < 0.8 ? bound() : s.pick(few),
    }));
    // The target can start on another row than the criteria.
    const target =
      layout === 'pair' || layout === 'pairs'
        ? null
        : block(wide ? 'CD' : 'D', s.pick([top, top + 1]));
    const list = pairs.map((p) => `${refOf(p.range)},${p.criterion.text}`).join(',');
    const formula =
      target === null
        ? `${name}(${list})`
        : layout === 'tail'
          ? `${name}(${list},${refOf(target)})`
          : `${name}(${refOf(target)},${list})`;
    const expected = direct(cells, name, target, pairs);
    // A stop at the step cap leaves the scans correct for the next call.
    if (s.next() < 0.3) book.run(formula, 1 + s.below(80));
    const shared = book.run(formula);
    const alone = book.alone(formula);
    expect([seed, formula, shared.value]).toEqual([seed, formula, expected]);
    expect([seed, formula, alone.value]).toEqual([seed, formula, expected]);
    expect(shared.reads).toEqual(alone.reads);
  }
  return book.shared.work;
}

for (const [kind, seeds, formulas] of [
  ['mixed', 60, 40],
  ['labels', 40, 40],
  ['numbers', 40, 60],
] as const) {
  test(`shared scans of ${kind} give the results and the inputs of a direct comparison`, () => {
    let reused = 0;
    let restarts = 0;
    for (let seed = 1; seed <= seeds; seed += 1) {
      const work = compare(seed, kind, formulas);
      reused += work.reused;
      restarts += work.restarts;
    }
    // The sequence covers a kept result and a new start at the memory limit.
    expect(reused).toBeGreaterThan(0);
    expect(restarts).toBeGreaterThan(0);
  });
}
