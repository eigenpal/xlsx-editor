/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The caps of design D6 and the evaluator of designs D1 and D3 (workbook-formulas task 3.3):
// the operators of ECMA-376 Part 1, 18.17.2.2, an explicit stack, and the step count against
// the step cap.
import { describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  CALC_CASES,
  currentExpect,
  designValue,
} from '../../../../../scripts/fixtures/calc-cases.ts';
import { CALC_FIXTURE_PATH } from '../../../../../scripts/fixtures/calc-catalog.ts';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { readFileSync } from 'node:fs';
import {
  calculatedCell,
  calculatedRecord,
  type CalculatedCell,
} from '../../../../../scripts/fixtures/calculated.ts';
import {
  FORMULA_ERRORS,
  numberText,
  unsupported,
  type CalculatedValue,
  type FormulaResult,
  type OperandValue,
} from '../../formula/formula-values';
import { parseFormulaText } from '../../formula/parser';
import {
  ENGINE_CAPS,
  MAX_BUILD_CODE_UNITS,
  MAX_FORMULA_CELLS,
  MAX_GRAPH_REFERENCES,
  MAX_RUN_STEPS,
  MAX_TEXT_CODE_UNITS,
  RunCounter,
  resolveEngineLimits,
  type EngineCap,
  type EngineLimits,
  type Limit,
} from '../engine-limits';
import {
  evaluateFormula,
  evaluateTree,
  type EvalContext,
  type Reference,
  type ReferenceReader,
} from '../evaluate';
import { packageSource } from './package-source';

/**
 * A reference side for these tests: a cell reference on the formula sheet reads a value of
 * `cells`, one step for each cell. Every other reference node is the work of task 4.1.
 */
function cellsReader(
  cells: ReadonlyMap<string, OperandValue | FormulaResult>,
  counter: RunCounter
) {
  const calls: string[] = [];
  const reads: string[] = [];
  const reader: ReferenceReader = {
    node(node) {
      calls.push(node.kind);
      if (node.kind !== 'reference' || node.shape !== 'cell' || node.sheet)
        throw new Error('task 4.1');
      const row = node.from.row!.index;
      const col = node.from.col!.index;
      return {
        kind: 'reference',
        sheet: 'S',
        areas: [{ top: row, left: col, bottom: row, right: col }],
      };
    },
    scalar(reference: Reference) {
      calls.push('scalar');
      const { top, left } = reference.areas[0]!;
      counter.step();
      const key = `${String.fromCharCode(65 + left)}${top + 1}`;
      reads.push(key);
      const value = cells.get(key) ?? { kind: 'empty' };
      if (value.kind === 'unsupported' || value.kind === 'empty') return value;
      return value as OperandValue;
    },
    sheetError(node) {
      calls.push(`sheet ${node.sheet!.raw}`);
      return { kind: 'error', code: '#REF!' };
    },
    values(value, visit) {
      // The values of an array or one value; a reference is the work of task 4.1.
      calls.push('values');
      if (value.kind === 'unsupported') return value;
      if (value.kind === 'reference') throw new Error('task 4.1');
      if (value.kind !== 'array') visit(value, 0, 0);
      else
        for (let i = 0; i < value.items.length; i += 1) {
          counter.step();
          if (visit(value.items[i]!, Math.floor(i / value.cols), i % value.cols) === false) break;
        }
      return undefined;
    },
  };
  return { reader, calls, reads };
}

function run(
  text: string,
  cells: ReadonlyMap<string, OperandValue | FormulaResult> = new Map(),
  limits?: Partial<EngineLimits>,
  start = 0
) {
  const counter = new RunCounter(resolveEngineLimits(limits), start);
  const { reader, calls, reads } = cellsReader(cells, counter);
  const context: EvalContext = { sheet: 'S', row: 0, col: 0, counter, references: reader };
  return {
    result: evaluateFormula(text, context),
    steps: counter.steps,
    textUnits: counter.textUnits,
    calls,
    reads,
  };
}

const value = (text: string) => run(text).result;
const num = (v: number): CalculatedValue => ({ kind: 'number', value: v });

/** A result as the measured record writes a cell. */
function asCell(result: FormulaResult | { status: 'limit' }): CalculatedCell | string {
  if ('status' in result) return 'limit';
  switch (result.kind) {
    case 'number':
      return { t: 'n', v: numberText(result.value) };
    case 'string':
      return { t: 'str', v: result.text };
    case 'boolean':
      return { t: 'b', v: result.value ? '1' : '0' };
    case 'error':
      return { t: 'e', v: result.code };
    case 'unsupported':
      return `${result.reason}${result.subject ? ` ${result.subject}` : ''}`;
  }
}

/** The same type, text, and double as a cell of the record. */
function sameAsCell(result: FormulaResult | { status: 'limit' }, cell: CalculatedCell): boolean {
  const mine = asCell(result);
  if (typeof mine === 'string' || mine.t !== cell.t) return false;
  return cell.t === 'n' ? Number(mine.v) === Number(cell.v) : mine.v === cell.v;
}

describe('engine limits (design D6)', () => {
  test('the starting caps, one constant and one cap for each field', () => {
    expect(resolveEngineLimits()).toEqual({
      maxFormulaCells: MAX_FORMULA_CELLS,
      maxBuildCodeUnits: MAX_BUILD_CODE_UNITS,
      maxGraphReferences: MAX_GRAPH_REFERENCES,
      maxRunSteps: MAX_RUN_STEPS,
      maxTextCodeUnits: MAX_TEXT_CODE_UNITS,
    });
    expect([
      MAX_FORMULA_CELLS,
      MAX_BUILD_CODE_UNITS,
      MAX_GRAPH_REFERENCES,
      MAX_RUN_STEPS,
      MAX_TEXT_CODE_UNITS,
    ]).toEqual([100_000, 50_000_000, 4_000_000, 10_000_000, 10_000_000]);
    expect([...ENGINE_CAPS.values()].map((c) => c.cap)).toEqual([
      'formula-cells',
      'build-code-units',
      'graph-references',
      'run-steps',
      'text-code-units',
    ]);
  });

  test('a value can lower a cap, and never raises or removes it', () => {
    const steps = (v: unknown) => resolveEngineLimits({ maxRunSteps: v as number }).maxRunSteps;
    expect(steps(10.9)).toBe(10);
    expect(steps(1)).toBe(1);
    expect(steps(1.99)).toBe(1);
    for (const invalid of [0.5, 0, -3, -0.5, NaN, Infinity, -Infinity, '5', null, undefined])
      expect(steps(invalid)).toBe(MAX_RUN_STEPS);
    expect(steps(MAX_RUN_STEPS * 2)).toBe(MAX_RUN_STEPS);
    expect(resolveEngineLimits({ maxFormulaCells: 3 })).toMatchObject({
      maxFormulaCells: 3,
      maxRunSteps: MAX_RUN_STEPS,
    });
    expect(Object.isFrozen(resolveEngineLimits())).toBe(true);
  });

  test('a counter permits the cap itself and refuses the first unit past it, before counting', () => {
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 5, maxTextCodeUnits: 3 }));
    counter.step(4);
    counter.step();
    expect(counter.steps).toBe(5);
    expect(() => counter.step()).toThrow();
    expect(counter.steps).toBe(5);
    counter.text(3);
    expect(() => counter.text(1)).toThrow();
    expect(counter.textUnits).toBe(3);
    // A size that is not a whole count is refused too, and counts nothing.
    for (const bad of [1.5, -1, NaN, Number.MAX_SAFE_INTEGER + 1]) {
      const fresh = new RunCounter(resolveEngineLimits({ maxRunSteps: 100 }));
      expect(() => fresh.step(bad)).toThrow();
      expect(fresh.steps).toBe(0);
    }
    // A run starts at the steps of `reachFormulas`, within the cap.
    expect(new RunCounter(resolveEngineLimits({ maxRunSteps: 5 }), 5).steps).toBe(5);
    expect(() => new RunCounter(resolveEngineLimits({ maxRunSteps: 5 }), 6)).toThrow();
  });
});

describe('operators (18.17.2.2) and values (design D3)', () => {
  test('the precedence of the spec scenarios', () => {
    expect(value('-2^2')).toEqual(num(4));
    expect(value('2^3^2')).toEqual(num(64));
    expect(value('((-1+4^2)*3-2)/2')).toEqual(num(21.5));
    expect(value('1/0')).toEqual({ kind: 'error', code: '#DIV/0!' });
    expect(value('"abc"/0')).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(value('10.5%')).toEqual(num(0.105));
    expect(value('-50%')).toEqual(num(-0.5));
    expect(value('(-1)^0.5')).toEqual({ kind: 'error', code: '#NUM!' });
    expect(value('-0')).toEqual(num(0));
  });

  test('a prefix + keeps its operand, its kind included', () => {
    const str = (text: string): CalculatedValue => ({ kind: 'string', text });
    const cases: [string, CalculatedValue][] = [
      ['+12', num(12)],
      ['+"12"', str('12')],
      ['+"abc"', str('abc')],
      ['+TRUE', { kind: 'boolean', value: true }],
      ['++TRUE', { kind: 'boolean', value: true }],
      ['+FALSE', { kind: 'boolean', value: false }],
      ['+""', str('')],
      ['+#N/A', { kind: 'error', code: '#N/A' }],
      ['+(-12)', num(-12)],
      ['+2^3', num(8)],
      ['+("12")', str('12')],
      ['-2^2', num(4)],
    ];
    for (const [text, expected] of cases) expect([text, value(text)]).toEqual([text, expected]);
    // A binary + still reads its operands as numbers.
    expect(value('0+"12"')).toEqual(num(12));
    expect(value('1+"12"')).toEqual(num(13));
    expect(value('0+"abc"')).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(value('1+"abc"')).toEqual({ kind: 'error', code: '#VALUE!' });
    // It reads no text, so it counts one step for itself only.
    expect(run('+"abcdef"').steps).toBe(2);
  });

  test('a prefix + of a cell keeps its value, and an empty cell gives 0', () => {
    const cells = new Map<string, OperandValue | FormulaResult>([
      ['B13', { kind: 'string', text: '12' }],
      ['B14', { kind: 'string', text: 'abc' }],
      ['B15', { kind: 'boolean', value: true }],
      ['B17', unsupported('unknown-input', 'B17')],
      ['B18', { kind: 'error', code: '#DIV/0!' }],
    ]);
    expect(run('+B13', cells).result).toEqual({ kind: 'string', text: '12' });
    expect(run('+B14', cells).result).toEqual({ kind: 'string', text: 'abc' });
    expect(run('+B15', cells).result).toEqual({ kind: 'boolean', value: true });
    expect(run('+B16', cells).result).toEqual(num(0));
    expect(run('+B16=""', cells).result).toEqual({ kind: 'boolean', value: true });
    expect(run('+B17', cells).result).toEqual(unsupported('unknown-input', 'B17'));
    expect(run('+B18', cells).result).toEqual({ kind: 'error', code: '#DIV/0!' });
  });

  test('an array constant where one value is expected gives its first element (18.17.2.4)', () => {
    expect(value('{4,5}+1')).toEqual(num(5));
    expect(value('-{#N/A,1}')).toEqual({ kind: 'error', code: '#N/A' });
    expect(value('{"a";"b"}')).toEqual({ kind: 'string', text: 'a' });
  });

  test('a function outside the table is unsupported, and reads no operand', () => {
    expect(run('SIGN(1/0,2)')).toMatchObject({
      result: { kind: 'unsupported', reason: 'function-not-calculated', subject: 'SIGN' },
      steps: 1,
    });
    expect(value('_xlfn.CONCAT(1)')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'CONCAT',
    });
    const long = `F${'X'.repeat(200)}(1)`;
    expect(value(long)).toMatchObject({ subject: `F${'X'.repeat(63)}` });
  });

  test('an error literal outside 18.17.3 is unreadable-formula, in each place', () => {
    const forms = (x: string) => [
      x,
      `-${x}`,
      `+${x}`,
      `${x}+1`,
      `1+${x}`,
      `${x}=1`,
      `{${x}}`,
      `{1,${x}}`,
      `-{2;${x}}`,
    ];
    for (const code of [
      '#SPILL!',
      '#CALC!',
      '#BUSY!',
      '#FIELD!',
      '#BLOCKED!',
      '#CONNECT!',
      '#UNKNOWN!',
      '#spill!',
    ])
      for (const text of forms(code)) {
        const read = parseFormulaText(text);
        expect([text, read.ok]).toEqual([text, true]);
        expect([text, value(text)]).toEqual([text, unsupported('unreadable-formula')]);
      }
    // Each error value of 18.17.3 stays itself in the same places; an array gives its first item.
    for (const code of FORMULA_ERRORS) {
      const error: CalculatedValue = { kind: 'error', code };
      for (const text of forms(code).slice(0, 7))
        expect([text, value(text)]).toEqual([text, error]);
      expect(value(`{1,${code}}`)).toEqual(num(1));
      expect(value(`-{2;${code}}`)).toEqual(num(-2));
    }
  });

  test('text that does not parse is unreadable-formula', () => {
    expect(value('1+')).toEqual({ kind: 'unsupported', reason: 'unreadable-formula' });
    expect(value('')).toEqual({ kind: 'unsupported', reason: 'unreadable-formula' });
  });
});

describe('references through the reference side', () => {
  test('a cell value, an empty cell, and an unsupported input', () => {
    const cells = new Map<string, OperandValue | FormulaResult>([
      ['A1', num(2)],
      ['B1', { kind: 'unsupported', reason: 'unknown-input', subject: 'B1' }],
      ['C1', { kind: 'error', code: '#N/A' }],
    ]);
    expect(run('A1+1', cells)).toMatchObject({ result: num(3), calls: ['reference', 'scalar'] });
    // An empty cell is 0 in a number context, and an empty result is 0 (design D3).
    expect(run('D1*2', cells).result).toEqual(num(0));
    expect(run('D1', cells).result).toEqual(num(0));
    expect(run('D1=""', cells).result).toEqual({ kind: 'boolean', value: true });
    // An unsupported input comes before an error of the other operand (design D6, "Inputs").
    const why = unsupported('unknown-input', 'B1');
    expect(run('C1+B1', cells).result).toEqual(why);
    expect(run('B1+C1', cells).result).toEqual(why);
    expect(run('C1+A1', cells).result).toEqual({ kind: 'error', code: '#N/A' });
  });

  test('a sheet-qualified #REF! goes to the reference side', () => {
    expect(run('Data!#REF!+1')).toMatchObject({
      result: { kind: 'error', code: '#REF!' },
      calls: ['sheet Data!'],
    });
  });
});

describe('the step count (design D6)', () => {
  test('one step for each node, and one for each code unit of text that an operator reads', () => {
    expect(run('1+2*3').steps).toBe(5);
    // Two strings of 2 code units compared: 3 nodes and 4 code units.
    expect(run('"ab"="AB"').steps).toBe(7);
    // A text of 2 code units converted to a number.
    expect(run('"12"+1').steps).toBe(5);
    expect(run('A1+1', new Map([['A1', num(1)]])).steps).toBe(4);
  });

  test('a run at its cap reads no node more: the step of a node counts before the read', () => {
    // `reads` gives the nodes of the tree that a run reads, through a view of the node list.
    const reads = (text: string, maxRunSteps: number, start = 0) => {
      const parsed = parseFormulaText(text);
      if (!parsed.ok) throw new Error(text);
      const seen: number[] = [];
      const nodes = new Proxy(parsed.tree.nodes, {
        get(list, key, receiver) {
          if (typeof key === 'string' && /^\d+$/.test(key)) seen.push(Number(key));
          return Reflect.get(list, key, receiver);
        },
      });
      const counter = new RunCounter(resolveEngineLimits({ maxRunSteps }), start);
      const { reader } = cellsReader(new Map(), counter);
      const context: EvalContext = { sheet: 'S', row: 0, col: 0, counter, references: reader };
      const result = evaluateTree({ ...parsed.tree, nodes }, context);
      const { root } = parsed.tree;
      return { result, seen, root, steps: counter.steps, nodes: parsed.tree.nodes.length };
    };
    const limit = { status: 'limit', cap: 'run-steps' } as const;
    // A chain of prefix operators: a run with one step left reads the root only, and a run with
    // no step left reads no node.
    for (const depth of [4, 16, 64, 256]) {
      const chain = `${'-'.repeat(depth)}1`;
      const one = reads(chain, 1);
      expect(one).toMatchObject({ result: limit, seen: [one.root], steps: 1 });
      expect(reads(chain, 1, 1)).toMatchObject({ result: limit, seen: [], steps: 1 });
      // The totals stay: one step for each node, and each node read once.
      const full = reads(chain, depth + 1);
      expect(full.result).toEqual(num(depth % 2 === 0 ? 1 : -1));
      expect([full.steps, full.seen.length, new Set(full.seen).size]).toEqual([
        depth + 1,
        depth + 1,
        full.nodes,
      ]);
    }
    // Each cap below the total reads at most one node for each step, then gives limit.
    for (const text of ['1+2*3', '(1+2)*-3%', '-(1=2)']) {
      const total = reads(text, MAX_RUN_STEPS).steps;
      for (let cap = 1; cap < total; cap += 1) {
        const run = reads(text, cap);
        expect(run.result).toEqual(limit);
        expect(run.seen.length).toBeLessThanOrEqual(cap);
      }
      expect(reads(text, total).result).not.toEqual(limit);
    }
  });

  test('an array constant counts one step for each item, before the evaluator reads it', () => {
    // `items` gives the items of the array constants that a run reads, through a view.
    const items = (text: string, maxRunSteps = MAX_RUN_STEPS) => {
      const parsed = parseFormulaText(text);
      if (!parsed.ok) throw new Error(text);
      const seen: number[] = [];
      const nodes = parsed.tree.nodes.map((node) =>
        node.kind !== 'array'
          ? node
          : {
              ...node,
              items: new Proxy(node.items, {
                get(list, key, receiver) {
                  if (typeof key === 'string' && /^\d+$/.test(key)) seen.push(Number(key));
                  return Reflect.get(list, key, receiver);
                },
              }),
            }
      );
      const counter = new RunCounter(resolveEngineLimits({ maxRunSteps }), 0);
      const { reader } = cellsReader(new Map(), counter);
      const context: EvalContext = { sheet: 'S', row: 0, col: 0, counter, references: reader };
      const result = evaluateTree({ ...parsed.tree, nodes }, context);
      return { result, seen, steps: counter.steps };
    };
    const limit = { status: 'limit', cap: 'run-steps' } as const;
    const unreadable = unsupported('unreadable-formula');
    // One node and three items: the exact cap passes, and one step less reads no item more.
    expect(items('{1,2,3}', 4)).toMatchObject({ result: num(1), steps: 4 });
    expect(items('{1,2,3}', 3)).toMatchObject({ result: limit, steps: 3 });
    expect(items('{1,2,3}', 3).seen.filter((at) => at > 1)).toEqual([]);
    expect(items('{1,2,3}', 1)).toMatchObject({ result: limit, seen: [] });
    // An unreadable item stops the check: the items after it are not read or counted.
    expect(items('{1,#SPILL!,3}', 3)).toMatchObject({ result: unreadable, steps: 3 });
    expect(items('{1,#SPILL!,3}', 3).seen.filter((at) => at > 1)).toEqual([]);
    expect(items('{1,#SPILL!,3}', 2)).toMatchObject({ result: limit, steps: 2 });
    expect(items('{#SPILL!,2,3}')).toMatchObject({ result: unreadable, steps: 2 });
    expect(items('{1,2;3,4}')).toMatchObject({ result: num(1), steps: 5 });
    expect(items('-{2;3}')).toMatchObject({ result: num(-2), steps: 4 });
  });

  test('the step cap: the cap itself passes, one step less gives limit and no result', () => {
    expect(run('1+2*3', new Map(), { maxRunSteps: 5 }).result).toEqual(num(7));
    expect(run('1+2*3', new Map(), { maxRunSteps: 4 }).result).toEqual({
      status: 'limit',
      cap: 'run-steps',
    });
    // The steps of `reachFormulas` count first.
    expect(run('1+2*3', new Map(), { maxRunSteps: 7 }, 2).result).toEqual(num(7));
    expect(run('1+2*3', new Map(), { maxRunSteps: 7 }, 3).result).toEqual({
      status: 'limit',
      cap: 'run-steps',
    });
    // A text comparison past the cap stops before it compares.
    expect(run('"abcd"="ABCD"', new Map(), { maxRunSteps: 10 }).result).toMatchObject({
      status: 'limit',
    });
    expect(run('"abcd"="ABCD"', new Map(), { maxRunSteps: 11 }).result).toEqual({
      kind: 'boolean',
      value: true,
    });
  });
});

describe('text work and the order of reads (design D6)', () => {
  const limit = (cap: EngineCap): Limit => ({ status: 'limit', cap });

  test('a comparison of a text with an empty operand counts the text, in either order', () => {
    for (const op of ['=', '<>', '<', '>', '<=', '>='])
      for (const blank of ['A1', '+A1'])
        for (const text of [`"ABCD"${op}${blank}`, `${blank}${op}"ABCD"`]) {
          // The nodes, one read of A1, and the 4 code units of "ABCD".
          const cost = (blank === '+A1' ? 4 : 3) + 1 + 4;
          const pass = run(text, new Map(), { maxRunSteps: cost });
          expect([text, pass.steps, 'kind' in pass.result && pass.result.kind]).toEqual([
            text,
            cost,
            'boolean',
          ]);
          expect([text, run(text, new Map(), { maxRunSteps: cost - 1 }).result]).toEqual([
            text,
            limit('run-steps'),
          ]);
        }
    // A text with "", and two empty cells, and a text with a number.
    expect(run('""="ABCD"').steps).toBe(3 + 4);
    expect(run('A1=B1').steps).toBe(3 + 2);
    expect(run('1="ABCD"').steps).toBe(3);
  });

  test('a text result counts against the text cap: the cap itself passes, one unit less is limit', () => {
    const cells = new Map<string, OperandValue | FormulaResult>([
      ['A1', { kind: 'string', text: 'ABCD' }],
    ]);
    for (const text of ['"ABCD"', 'A1', '+"ABCD"', '{"ABCD","ABC"}', '+A1']) {
      const pass = run(text, cells, { maxTextCodeUnits: 4 });
      expect([text, pass.result, pass.textUnits]).toEqual([
        text,
        { kind: 'string', text: 'ABCD' },
        4,
      ]);
      expect([text, run(text, cells, { maxTextCodeUnits: 3 }).result]).toEqual([
        text,
        limit('text-code-units'),
      ]);
    }
    // Text that is no result counts no text unit.
    expect(run('"ABCD"="abcd"', cells, { maxTextCodeUnits: 1 })).toMatchObject({
      result: { kind: 'boolean', value: true },
      textUnits: 0,
    });
    expect(run('""', cells, { maxTextCodeUnits: 1 }).textUnits).toBe(0);
  });

  test('an operator reads its left operand before its right one: the first unsupported input', () => {
    const cells = new Map<string, OperandValue | FormulaResult>([
      ['A1', unsupported('input-not-calculated', 'A1')],
      ['B1', unsupported('input-not-calculated', 'B1')],
    ]);
    for (const text of ['A1+B1', 'A1+(B1+1)', 'A1+(-B1)', 'A1=(B1*1)', 'A1=(B1)', 'A1*(B1%)']) {
      const r = run(text, cells);
      expect([text, r.reads, r.result]).toEqual([
        text,
        ['A1', 'B1'],
        unsupported('input-not-calculated', 'A1'),
      ]);
    }
    const right = run('(B1+1)+A1', cells);
    expect([right.reads, right.result]).toEqual([
      ['B1', 'A1'],
      unsupported('input-not-calculated', 'B1'),
    ]);
  });
});

describe('explicit stacks', () => {
  const chain = `${'-'.repeat(4000)}1`;

  test('4,000 unary minus operators evaluate with one step each', () => {
    expect(run(chain)).toMatchObject({ result: num(1), steps: 4001 });
    expect(run(`-${chain}`).result).toEqual(num(-1));
  });

  function smallStack(mode: 'evaluate' | 'recurse') {
    const child = Bun.spawnSync(
      [process.execPath, join(import.meta.dir, 'evaluate-stack-child.ts'), mode],
      { env: { ...process.env, BUN_JSC_maxPerThreadStackUsage: '262144' } }
    );
    return { exit: child.exitCode, out: child.stdout.toString().trim() };
  }

  test('the evaluation needs no stack depth for the chain', () => {
    expect(smallStack('evaluate')).toEqual({ exit: 0, out: 'value 1 steps 4001' });
  });

  test('the small stack refuses an evaluation that recurses on the chain (negative control)', () => {
    const control = smallStack('recurse');
    expect(control.exit).not.toBe(0);
    expect(control.out).toBe('');
  });
});

// ECMA-376 Part 1, 18.17.2.2 specifies the binary +. The prefix grammar only lists -.
// These measurements distinguish the two readings of +. Each item records the input x:f
// (CT_CellFormula, 18.3.1.40), then the observed x:c/@t (ST_CellType, 18.18.11) and x:v
// (ST_Xstring, 18.3.1.96) after an explicit calculation of the synthetic worksheet.
const measuredAddition = [
  ['+12', 'n', '12'],
  ['+"12"', 'str', '12'],
  ['+"abc"', 'str', 'abc'],
  ['+TRUE', 'b', '1'],
  ['++TRUE', 'b', '1'],
  ['+FALSE', 'b', '0'],
  ['+""', 'str', ''],
  ['+#N/A', 'e', '#N/A'],
  ['0+"12"', 'n', '12'],
  ['0+"abc"', 'e', '#VALUE!'],
  ['1+"12"', 'n', '13'],
  ['1+"abc"', 'e', '#VALUE!'],
  ['+B13', 'str', '12'],
  ['+B14', 'str', 'abc'],
  ['+B15', 'b', '1'],
  ['+B16', 'n', '0'],
  ['+(-12)', 'n', '-12'],
  ['+2^3', 'n', '8'],
  ['-2^2', 'n', '4'],
  ['+("12")', 'str', '12'],
] as const;

test('prefix and binary addition preserve the measured result kinds and values', () => {
  const inputs = new Map<number, string | boolean>([
    [13, '12'],
    [14, 'abc'],
    [15, true],
  ]);
  const rows = measuredAddition
    .map(([f], i) => {
      const r = i + 1;
      const input = inputs.get(r);
      return row(r, [
        c(`A${r}`, undefined, { f }),
        ...(input === undefined ? [] : [c(`B${r}`, input)]),
      ]);
    })
    .join('');
  const bytes = buildXlsx({
    calcPr: 'calcId="191029" fullCalcOnLoad="1"',
    sheets: [{ name: 'Values', rows }],
  });
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(
    '482d2471d7277f2eaa403a6b25be10d12a97582608943d595e9f7591f517f6c2'
  );
  const source = packageSource(bytes);
  const cells = [...source.formulas()];
  expect(cells).toHaveLength(measuredAddition.length);
  for (const [i, cell] of cells.entries()) {
    const [formula, type, value] = measuredAddition[i]!;
    const input = source.cell(cell.sheet, cell.row, cell.col);
    if (input.kind !== 'formula') throw new Error('Missing input formula');
    expect(input.text).toBe(formula);
    expect(input.stored).toBeNull();
    const cells = new Map<string, OperandValue>();
    const right = source.cell(cell.sheet, cell.row, 1);
    if (right.kind === 'string' || right.kind === 'boolean') cells.set(`B${i + 1}`, right);
    else expect(right).toEqual({ kind: 'empty' });
    const result = run(input.text, cells);
    expect([formula, asCell(result.result)]).toEqual([formula, { t: type, v: value }]);
    expect(result.calls).toEqual(i >= 12 && i <= 15 ? ['reference', 'scalar'] : []);
  }
});

describe('the cases of the measured record that need operators only', () => {
  const record = calculatedRecord();
  const fixture = packageSource(
    readFileSync(join(import.meta.dir, '../../../../..', CALC_FIXTURE_PATH))
  );
  /** The text of each normal formula cell; an array or shared formula is the work of the run. */
  const formulas = new Map<string, string>();
  for (const f of fixture.formulas()) {
    const cell = fixture.cell(f.sheet, f.row, f.col);
    if (cell.kind === 'formula' && cell.type === 'normal')
      formulas.set(`${f.sheet}!${formatCellRef(f)}`, cell.text);
  }
  /** The cases of a normal formula whose tree holds constants and operators only. */
  const operatorCases = [...CALC_CASES].filter(([key]) => {
    const text = formulas.get(key);
    if (text === undefined) return false;
    const read = parseFormulaText(text);
    return (
      read.ok &&
      read.tree.nodes.every((n) =>
        ['number', 'string', 'boolean', 'error', 'array', 'prefix', 'percent', 'binary'].includes(
          n.kind
        )
      ) &&
      read.tree.nodes.every((n) => n.kind !== 'error' || !n.sheet)
    );
  });

  test('the operator cases are the ones of Ops and of the cases that the record decides', () => {
    expect(operatorCases.length).toBeGreaterThanOrEqual(40);
    for (const key of ['Ops!A1', 'Ops!A28', 'PowZeroZero!A1', 'TwoErrors!A1', 'Doubles!A4'])
      expect(operatorCases.some(([k]) => k === key)).toBe(true);
  });

  test('each operator case gives its current expectation', () => {
    for (const [key, c] of operatorCases) {
      const [sheet, ref] = key.split('!') as [string, string];
      const result = value(formulas.get(key)!);
      const measured = calculatedCell(record, sheet, ref);
      const expectation = currentExpect(c);
      const got = asCell(result);
      switch (expectation.kind) {
        case 'record':
          expect([key, sameAsCell(result, measured)]).toEqual([key, true]);
          break;
        case 'unsupported':
          expect([key, got]).toEqual([
            key,
            `${expectation.reason}${expectation.subject ? ` ${expectation.subject}` : ''}`,
          ]);
          break;
        case 'measured-difference':
          expect([key, sameAsCell(result, designValue(expectation.design, record.now))]).toEqual([
            key,
            true,
          ]);
          expect([key, sameAsCell(result, measured)]).toEqual([key, false]);
          break;
        case 'double-arithmetic':
          // A double result that the record holds rounded: a calculated value, not the record.
          expect([key, typeof got === 'object']).toEqual([key, true]);
          expect([key, sameAsCell(result, measured)]).toEqual([key, false]);
          break;
        case 'pending':
          // `&` before task 6.3: an unsupported result, never a value.
          expect([key, got]).toEqual([key, 'function-not-calculated &']);
          break;
      }
    }
  });
});
