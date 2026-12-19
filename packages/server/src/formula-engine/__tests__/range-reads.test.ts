/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The references of design D4 (workbook-formulas task 4.1): sheet prefixes, the reference
// operators of ECMA-376 Part 1, 18.17.2.2, the implicit intersection and the parameter kinds of
// 18.17.2.4, the sparse range reads, and their work (the work check `formula.sparse`).
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  CALC_CASES,
  currentExpect,
  designValue,
} from '../../../../../scripts/fixtures/calc-cases.ts';
import { CALC_FIXTURE_PATH } from '../../../../../scripts/fixtures/calc-catalog.ts';
import {
  calculatedCell,
  calculatedRecord,
  type CalculatedCell,
} from '../../../../../scripts/fixtures/calculated.ts';
import {
  errorValue,
  numberText,
  unsupported,
  type CalculatedValue,
  type FormulaResult,
} from '../../formula/formula-values';
import { parseFormulaText } from '../../formula/parser';
import {
  CapReached,
  RunCounter,
  resolveEngineLimits,
  type EngineLimits,
  type Limit,
} from '../engine-limits';
import { evaluateTree, evaluateValue, type EvalContext, type StackValue } from '../evaluate';
import { rangeReader, type ParameterKind, type RangeReadOptions } from '../range-reads';
import type { CellSource } from '../source';
import { packageSource } from './package-source';

const num = (value: number): CalculatedValue => ({ kind: 'number', value });

const source = packageSource(
  buildXlsx({
    sheets: [
      {
        name: 'Data',
        rows:
          row(1, [
            c('A1', 1),
            c('B1', 10),
            c('C1', 'x'),
            c('E1', '2024-01-01', { t: 'd' }),
            '<c r="F1"><f t="array" ref="F1:F3">1</f><v>1</v></c>',
          ]) +
          row(2, [c('A2', 2), c('B2', 20)]) +
          row(3, [c('A3', 3), c('B3', 30)]) +
          row(5, ['<c r="D5"><f>1</f><v>7</v></c>']) +
          row(6, ['<c r="D6"><f>1</f></c>']),
      },
      { name: 'Other Sheet', rows: row(1, [c('A1', 21)]) + row(2, ['<c r="A2"><f>1</f></c>']) },
      { name: 'Twin', rows: '' },
      { name: 'TWIN', rows: '' },
    ],
  })
);

interface At {
  readonly row?: number;
  readonly col?: number;
  readonly kind?: ParameterKind;
  readonly src?: CellSource;
  readonly input?: RangeReadOptions['input'];
  readonly limits?: Partial<EngineLimits>;
}

/** Evaluate formula text at a cell of Data (H2 by default). */
function evalAt(text: string, at: At = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const counter = new RunCounter(resolveEngineLimits(at.limits));
  const reader = rangeReader({
    source: at.src ?? source,
    sheet: 'Data',
    row: at.row ?? 1,
    col: at.col ?? 7,
    counter,
    name: () => errorValue('#NAME?'),
    ...(at.input ? { input: at.input } : {}),
  });
  const context: EvalContext = {
    sheet: 'Data',
    row: at.row ?? 1,
    col: at.col ?? 7,
    counter,
    references: reader,
  };
  const value: StackValue | FormulaResult | Limit =
    at.kind === 'many'
      ? evaluateValue(read.tree, read.tree.root, 'many', context)
      : evaluateTree(read.tree, context);
  return { value, reader, counter };
}
const value = (text: string, at: At = {}) => evalAt(text, at).value;

/** Every value that a range read visits, as numbers or kinds. */
function visited(text: string, at: At = {}) {
  const { value: v, reader, counter } = evalAt(text, { ...at, kind: 'many' });
  const seen: (number | string)[] = [];
  const stop = reader.values(v as StackValue, (x) =>
    seen.push(x.kind === 'number' ? x.value : x.kind)
  );
  return { seen, stop, work: { ...reader.work }, steps: counter.steps };
}

describe('sheet prefixes (18.17.2.3, design D4)', () => {
  test('a sheet by its key, and what a prefix cannot name', () => {
    expect(value("'Other Sheet'!A1*2")).toEqual(num(42));
    expect(value("'OTHER SHEET'!A1")).toEqual(num(21));
    expect(value('Data!A2')).toEqual(num(2));
    expect(value('NoSheet!A1+1')).toEqual(errorValue('#REF!'));
    expect(value('Twin!A1')).toEqual(unsupported('outside-subset', 'unavailable-sheet'));
    expect(value('[1]Data!A1')).toEqual(unsupported('outside-subset', 'external-reference'));
    expect(value("'Data:Other Sheet'!A1")).toEqual(unsupported('outside-subset', 'sheet-range'));
    expect(value('Data!#REF!')).toEqual(errorValue('#REF!'));
    expect(value('NoSheet!#REF!')).toEqual(errorValue('#REF!'));
    expect(value('[1]Data!#REF!')).toEqual(unsupported('outside-subset', 'external-reference'));
  });

  test('a structured reference is outside the subset', () => {
    expect(value('Table1[Amount]')).toEqual(unsupported('outside-subset', 'structured-reference'));
  });

  test('only #REF! can carry a sheet prefix', () => {
    for (const prefix of ["'Other Sheet'!", 'Data!']) {
      for (const code of ['#DIV/0!', '#N/A', '#VALUE!', '#NAME?', '#NUM!', '#NULL!', '#SPILL!']) {
        expect(parseFormulaText(prefix + code)).toMatchObject({
          ok: false,
          reason: 'unreadable-formula',
          problem: 'bad-error',
        });
      }
      expect(value(prefix + '#ref!')).toEqual(errorValue('#REF!'));
    }
  });

  test('the sheet key costs one step per code unit before lookup', () => {
    let lookups = 0;
    const src: CellSource = {
      ...source,
      sheet(key) {
        lookups++;
        return source.sheet(key);
      },
    };
    const name = 'Å'.repeat(31);
    expect(value(`'${name}'!A1`, { src, limits: { maxRunSteps: 31 } })).toEqual({
      status: 'limit',
      cap: 'run-steps',
    });
    expect(lookups).toBe(0);
    expect(value(`'${name}'!A1`, { src, limits: { maxRunSteps: 32 } })).toEqual(
      errorValue('#REF!')
    );
    expect(lookups).toBe(1);
  });
});

describe('one value where one value is expected (18.17.2.4)', () => {
  test('the implicit intersection of one area', () => {
    expect(value('A1:A3', { row: 1 })).toEqual(num(2));
    expect(value('A1:A3+1', { row: 1 })).toEqual(num(3));
    expect(value('A1:A3', { row: 4 })).toEqual(errorValue('#VALUE!'));
    expect(value('A1:A3+1', { row: 4 })).toEqual(errorValue('#VALUE!'));
    expect(value('A1:C1', { row: 9, col: 1 })).toEqual(num(10));
    expect(value('A1:B3', { row: 1, col: 1 })).toEqual(errorValue('#VALUE!'));
    expect(value('A:A', { row: 2 })).toEqual(num(3));
    expect(value('2:2', { col: 1 })).toEqual(num(20));
    // An empty cell is 0 as a result.
    expect(value('A1:A9', { row: 7 })).toEqual(num(0));
  });

  test('several areas are array-operation', () => {
    const operation = unsupported('outside-subset', 'array-operation');
    expect(value('(A1,B1)+0')).toEqual(operation);
    expect(value('(A1:A2,B1)')).toEqual(operation);
  });

  test('one step for the cell that a one-value read reads', () => {
    const { reader, counter } = evalAt('A1:A3+1', { row: 1 });
    expect(reader.work).toEqual({ cellReads: 1, positions: 0, areas: 0 });
    expect(counter.steps).toBe(4);
  });
});

describe('the reference operators (18.17.2.2)', () => {
  test('the intersection, and an empty intersection is #NULL!', () => {
    expect(value('A1:B3 B2:C2')).toEqual(num(20));
    expect(value('A1:A3 B1:B3')).toEqual(errorValue('#NULL!'));
    // The union binds tighter than the intersection (design D2): B2 only.
    expect(value('(A1:A3,B1:B3 B2:C2)')).toEqual(num(20));
    expect(value("A1 'Other Sheet'!A1")).toEqual(unsupported('outside-subset', 'sheet-range'));
  });

  test('the union keeps each area, so a cell of two areas counts twice', () => {
    expect(visited('(A1,A1)').seen).toEqual([1, 1]);
    expect(visited('(A1:A2,B1:B2)').seen).toEqual([1, 2, 10, 20]);
    expect(value("(A1,'Other Sheet'!A1)", { kind: 'many' })).toEqual(
      unsupported('outside-subset', 'sheet-range')
    );
  });

  test('the range operator between two references gives the area between them', () => {
    expect(visited('(A1):(B2)').seen).toEqual([1, 10, 2, 20]);
    expect(value("(A1):('Other Sheet'!A1)")).toEqual(unsupported('outside-subset', 'sheet-range'));
    // An operand that is no reference gives #VALUE! (18.17.2.2); an error stays.
    expect(value('(1):(A1)')).toEqual(errorValue('#VALUE!'));
    expect(value('(NoSheet!A1):(A1)')).toEqual(errorValue('#REF!'));
  });

  test('the intersection counts one step for each pair of areas that it checks', () => {
    // Seven nodes, the two areas that each union copies, and four pairs of areas checked.
    const { counter } = evalAt('(A1,B1) (A1,C1)', { kind: 'many' });
    expect(counter.steps).toBe(7 + 4 + 4);
    // Reserve all four pairs before allocating the first overlap.
    const tooSmall = evalAt('(A1,B1) (A1,C1)', { limits: { maxRunSteps: 14 } });
    expect(tooSmall.value).toEqual({ status: 'limit', cap: 'run-steps' });
    expect(tooSmall.counter.steps).toBe(7 + 4);
  });

  test('a union or a range counts each area of both operands before it copies or reads them', () => {
    const limit = { status: 'limit', cap: 'run-steps' } as const;
    // Seven nodes, and the unions copy 2, 3 and 4 areas: the copies grow with the steps.
    const chain = '(A1,A1,A1,A1)';
    expect(evalAt(chain).counter.steps).toBe(7 + 2 + 3 + 4);
    expect(value(chain, { limits: { maxRunSteps: 16 } })).toEqual(
      unsupported('outside-subset', 'array-operation')
    );
    expect(value(chain, { limits: { maxRunSteps: 15 } })).toEqual(limit);
    // Seven nodes, the unions copy 2 and 3 areas, and the range reads 3 areas and 1 area.
    const range = '(A1,B1,C1):(D1)';
    expect(evalAt(range).counter.steps).toBe(7 + 2 + 3 + 4);
    expect(value(range, { limits: { maxRunSteps: 16 } })).toEqual(errorValue('#VALUE!'));
    expect(value(range, { limits: { maxRunSteps: 15 } })).toEqual(limit);
    // Areas that come through a union in the right operand count too.
    expect(evalAt('(A1,(B1,C1))', { kind: 'many' }).counter.steps).toBe(5 + 2 + 3);
  });
});

describe('inputs and subjects (design D1, D6)', () => {
  for (const op of [':', ',', ' ']) {
    test(`reference operator "${op}" keeps unsupported inputs and real errors before type errors`, () => {
      const pair = (a: string, b: string) => `((${a})${op}(${b}))`;
      const missing = unsupported('input-not-calculated', 'D6');
      const input: RangeReadOptions['input'] = () => missing;
      expect(value(pair('NoSheet!A1', '-D6'), { input })).toEqual(missing);
      expect(value(pair('#REF!', '[1]Data!A1'))).toEqual(
        unsupported('outside-subset', 'external-reference')
      );
      expect(value(pair('1', '#REF!'))).toEqual(errorValue('#REF!'));
      expect(value(pair('1', '1/0'))).toEqual(errorValue('#DIV/0!'));
      expect(value(pair('#REF!', '1/0'))).toEqual(errorValue('#REF!'));
      expect(value(pair('1/0', '#REF!'))).toEqual(errorValue('#DIV/0!'));
      expect(value(pair('1', '2'))).toEqual(errorValue('#VALUE!'));
    });
  }

  test('each area keeps the spelling that names its own cell', () => {
    const expected = unsupported('unknown-input', "'OTHER SHEET'!A2");
    expect(value("'Other Sheet'!A1+'OTHER SHEET'!A2")).toEqual(expected);
    expect(value("'Other Sheet'!#REF!+'OTHER SHEET'!A2")).toEqual(expected);
    expect(visited("('Other Sheet'!A1,'OTHER SHEET'!A2)").stop).toEqual(expected);
    expect(visited("('Other Sheet'!A1,'OTHER SHEET'!A2) 'Other Sheet'!A:A").stop).toEqual(expected);
  });

  test('a formula cell reads its stored value, or unknown-input', () => {
    expect(value('D5+1')).toEqual(num(8));
    expect(value('D6+1')).toEqual(unsupported('unknown-input', 'D6'));
    expect(value('E1')).toEqual(unsupported('unknown-input', 'E1'));
    expect(value("'Other Sheet'!A2+1")).toEqual(unsupported('unknown-input', "'Other Sheet'!A2"));
    expect(value("'other sheet'!A2")).toEqual(unsupported('unknown-input', "'other sheet'!A2"));
  });

  test('a run gives the value of a formula cell input', () => {
    const seen: string[] = [];
    const input: RangeReadOptions['input'] = (ref, _cell, subject) => {
      seen.push(`${ref.sheet}!${formatCellRef(ref)} ${subject}`);
      return num(100);
    };
    expect(value('D6+1', { input })).toEqual(num(101));
    expect(value("'Other Sheet'!A2", { input })).toEqual(num(100));
    expect(seen).toEqual(['Data!D6 D6', "Other Sheet!A2 'Other Sheet'!A2"]);
  });
});

describe('parameter kinds (18.17.2.4, design D4)', () => {
  const operation = unsupported('outside-subset', 'array-operation');

  test('in an argument that takes several values, an operator on several values is array-operation', () => {
    expect(value('A1:A3*2', { kind: 'many' })).toEqual(operation);
    expect(value('-{1,2}', { kind: 'many' })).toEqual(operation);
    expect(value('+A1:A2', { kind: 'many' })).toEqual(operation);
    expect(value('A1:A3=1', { kind: 'many' })).toEqual(operation);
    // One cell, or one item, is one value.
    expect(value('A1*2', { kind: 'many' })).toEqual(num(2));
    expect(value('A1:A1+1', { kind: 'many' })).toEqual(num(2));
    expect(value('{5}*2', { kind: 'many' })).toEqual(num(10));
  });

  test('a reference and an array stay whole in such an argument', () => {
    expect(value('A1:A3', { kind: 'many' })).toEqual({
      kind: 'reference',
      sheet: 'Data',
      areas: [{ top: 0, left: 0, bottom: 2, right: 0 }],
    });
    expect(value('{1,2;3,4}', { kind: 'many' })).toEqual({
      kind: 'array',
      rows: 2,
      cols: 2,
      items: [num(1), num(2), num(3), num(4)],
    });
    expect(visited('{1,"a";TRUE,#N/A}').seen).toEqual([1, 'string', 'boolean', 'error']);
    // Where one value is expected, an array gives its first element.
    expect(value('{4,5}*2')).toEqual(num(8));
  });

  test('an array that stays counts one step for each item that it checks and converts', () => {
    const many = (text: string, maxRunSteps?: number) =>
      evalAt(text, { kind: 'many', ...(maxRunSteps ? { limits: { maxRunSteps } } : {}) });
    // One node and four items: the exact cap passes, and one step less stops the pass.
    const array = many('{1,2;3,4}', 5);
    expect(array.value).toMatchObject({ kind: 'array', rows: 2, cols: 2 });
    expect(array.counter.steps).toBe(5);
    expect(() => many('{1,2;3,4}', 4)).toThrow(CapReached);
    // An unreadable item stops the pass: the items after it are not checked or converted.
    const stop = many('{1,#SPILL!,3,4}', 3);
    expect([stop.value, stop.counter.steps]).toEqual([unsupported('unreadable-formula'), 3]);
    expect(() => many('{1,#SPILL!,3,4}', 2)).toThrow(CapReached);
    // A range read of the array then counts one step for each item that it visits.
    expect(visited('{1,2,3}')).toMatchObject({ seen: [1, 2, 3], steps: 1 + 3 + 3 });
  });
});

describe('sparse range reads (work check formula.sparse)', () => {
  test('the reader must reserve work before it opens even an empty area', () => {
    let calls = 0;
    const src: CellSource = {
      ...source,
      cells(sheet, area) {
        calls++;
        return source.cells(sheet, area);
      },
    };
    const sides = '(' + Array(8).fill('X:X').join(',') + ')';
    const text = sides + ' ' + sides;
    const build = evalAt(text, { kind: 'many' }).counter.steps;
    for (const allowed of [0, 1, 63]) {
      calls = 0;
      expect(() => visited(text, { src, limits: { maxRunSteps: build + allowed } })).toThrow(
        CapReached
      );
      expect(calls).toBe(allowed);
    }
    expect(visited(text, { src, limits: { maxRunSteps: build + 64 } }).work.areas).toBe(64);
  });

  test('a range does not fetch another cell value after the last permitted step', () => {
    const fetched: number[] = [];
    const src: CellSource = {
      ...source,
      *cells(sheet, area) {
        for (const cell of source.cells(sheet, area)) {
          yield {
            row: cell.row,
            col: cell.col,
            get input() {
              fetched.push(cell.row);
              return cell.input;
            },
          };
        }
      },
    };
    for (const cap of [1, 2, 3, 4]) {
      fetched.length = 0;
      expect(() => visited('A:A', { src, limits: { maxRunSteps: cap } })).toThrow(CapReached);
      expect(fetched).toEqual([0, 1, 2].slice(0, Math.max(0, cap - 2)));
    }
    fetched.length = 0;
    expect(visited('A:A', { src, limits: { maxRunSteps: 5 } }).seen).toEqual([1, 2, 3]);
    expect(fetched).toEqual([0, 1, 2]);
  });

  test('a capped array visit stops before fetching the next item', () => {
    const { reader } = evalAt('1', { limits: { maxRunSteps: 2 } });
    const fetched: number[] = [];
    const items = new Proxy([num(1), num(2)], {
      get(list, key, receiver) {
        if (key === '0' || key === '1') fetched.push(Number(key));
        return Reflect.get(list, key, receiver);
      },
    });
    const seen: unknown[] = [];
    expect(() =>
      reader.values({ kind: 'array', rows: 1, cols: 2, items }, (v) => seen.push(v))
    ).toThrow(CapReached);
    expect(seen).toEqual([num(1)]);
    expect(fetched).toEqual([0]);
  });

  test('a whole column reads the cells that exist, one step and one position each', () => {
    const read = visited('A:A');
    expect(read.seen).toEqual([1, 2, 3]);
    expect(read.stop).toBeUndefined();
    expect(read.work).toEqual({ cellReads: 0, positions: 3, areas: 1 });
    // One step for the reference node, one for its area and one for each position.
    expect(read.steps).toBe(1 + 1 + 3);
    // Over the whole grid, the read stops at the date in E1, which this source cannot give.
    const grid = visited('A1:XFD1048576');
    expect(grid.work).toEqual({ cellReads: 0, positions: 4, areas: 1 });
    expect(grid.stop).toEqual(unsupported('unknown-input', 'E1'));
  });

  test('negative control: a source that walks the empty positions gives the same sum and more work', () => {
    // A test double of the source: its `cells` yields every position of a small area.
    const walking: CellSource = {
      ...source,
      sheet: (key) => source.sheet(key),
      cell: (s, r, col) => source.cell(s, r, col),
      name: (key, scope) => source.name(key, scope),
      formulas: () => source.formulas(),
      *cells(sheet, area) {
        for (let r = area.top; r <= Math.min(area.bottom, 39); r += 1)
          for (let col = area.left; col <= Math.min(area.right, 0); col += 1)
            yield { row: r, col, input: source.cell(sheet, r, col) };
      },
    };
    const sparse = visited('A1:A40');
    const walked = visited('A1:A40', { src: walking });
    const sum = (seen: (number | string)[]) =>
      seen.reduce<number>((total, x) => total + (typeof x === 'number' ? x : 0), 0);
    expect(sum(walked.seen)).toBe(sum(sparse.seen));
    expect(sparse.work.positions).toBe(3);
    expect(walked.work.positions).toBe(40);
    expect(walked.work.positions).not.toBe(sparse.work.positions);
  });

  test('a read stops at its first unsupported input', () => {
    // F1:F3 is an array formula range: F2 and F3 are unknown, with no x:c.
    const read = visited('F1:F3');
    expect(read.seen).toEqual([1]);
    expect(read.stop).toEqual(unsupported('unknown-input', 'F2'));
    expect(read.work.positions).toBe(2);
    expect(visited('D5:D6').stop).toEqual(unsupported('unknown-input', 'D6'));
  });
});

describe('the cases of the measured record that read references', () => {
  const record = calculatedRecord();
  const fixture = packageSource(
    readFileSync(join(import.meta.dir, '../../../../..', CALC_FIXTURE_PATH))
  );
  /** A result as the record writes a cell. */
  const asCell = (r: FormulaResult): CalculatedCell | string => {
    switch (r.kind) {
      case 'number':
        return { t: 'n', v: numberText(r.value) };
      case 'string':
        return { t: 'str', v: r.text };
      case 'boolean':
        return { t: 'b', v: r.value ? '1' : '0' };
      case 'error':
        return { t: 'e', v: r.code };
      case 'unsupported':
        return `${r.reason}${r.subject ? ` ${r.subject}` : ''}`;
    }
  };
  const same = (r: FormulaResult, cell: CalculatedCell) => {
    const mine = asCell(r);
    return (
      typeof mine !== 'string' &&
      mine.t === cell.t &&
      (cell.t === 'n' ? Number(mine.v) === Number(cell.v) : mine.v === cell.v)
    );
  };

  test('each normal formula with references and no call or name gives its current expectation', () => {
    const checked: string[] = [];
    const formulaInputs: string[] = [];
    for (const f of fixture.formulas()) {
      const cell = fixture.cell(f.sheet, f.row, f.col);
      const key = `${f.sheet}!${formatCellRef(f)}`;
      const c = CALC_CASES.get(key);
      if (cell.kind !== 'formula' || cell.type !== 'normal' || !c) continue;
      const read = parseFormulaText(cell.text);
      if (!read.ok) continue;
      const kinds = new Set(read.tree.nodes.map((n) => n.kind));
      if (!['reference', 'range', 'intersect', 'union'].some((k) => kinds.has(k as never)))
        continue;
      if (kinds.has('call') || kinds.has('name')) continue;
      const counter = new RunCounter(resolveEngineLimits());
      let readFormula = false;
      const reader = rangeReader({
        source: fixture,
        sheet: f.sheet,
        row: f.row,
        col: f.col,
        counter,
        name: () => {
          throw new Error('no name here');
        },
        input: (_ref, input, subject) => {
          readFormula = true;
          return input.stored ?? unsupported('unknown-input', subject);
        },
      });
      const result = evaluateTree(read.tree, {
        sheet: f.sheet,
        row: f.row,
        col: f.col,
        counter,
        references: reader,
      }) as FormulaResult;
      if (readFormula) {
        // A formula input of a formula: the work of the run (task 5.2). The fixture stores no
        // value, so the read is unknown-input here.
        expect([key, result.kind === 'unsupported' && result.reason]).toEqual([
          key,
          'unknown-input',
        ]);
        formulaInputs.push(key);
        continue;
      }
      const expectation = currentExpect(c);
      const measured = calculatedCell(record, f.sheet, formatCellRef(f));
      switch (expectation.kind) {
        case 'record':
          expect([key, same(result, measured)]).toEqual([key, true]);
          break;
        case 'unsupported':
          expect([key, asCell(result)]).toEqual([
            key,
            `${expectation.reason}${expectation.subject ? ` ${expectation.subject}` : ''}`,
          ]);
          break;
        case 'measured-difference':
          expect([key, same(result, designValue(expectation.design, record.now))]).toEqual([
            key,
            true,
          ]);
          expect([key, same(result, measured)]).toEqual([key, false]);
          break;
        case 'pending':
          expect([key, asCell(result)]).toEqual([key, 'function-not-calculated &']);
          break;
        default:
          throw new Error(`${key}: ${expectation.kind}`);
      }
      checked.push(key);
    }
    expect(checked).toEqual([
      'Errors!B1',
      'Errors!B2',
      'Errors!B3',
      'Errors!B4',
      'RangeOperatorInside!C2',
      'RangeOperatorOutside!C5',
      'RangeResultInside!C2',
      'RangeResultOutside!C5',
      'EmptyCompare!B1',
      'EmptyCompare!C1',
      'EmptyCompare!D1',
      'TextConversion!B1',
      'TextConversion!B2',
      'Refs!D4',
      'Refs!D8',
    ]);
    expect(formulaInputs).toEqual(['Errors!D2', 'Errors!D3', 'Errors!D5', 'Dynamic!C1']);
  });
});
