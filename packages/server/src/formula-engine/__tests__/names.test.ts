/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The names of design D4 (workbook-formulas task 4.2): the sheet scope before the workbook scope
// (`definedName/@localSheetId`, ECMA-376 Part 1, 18.2.5), names without case (18.17.2.5),
// sheet-qualified names, table names (18.5.1.2), two names of one key, simple names, and
// `#NAME?` (18.17.3).
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { NS_X, REL_BASE, buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { CALC_CASES, currentExpect } from '../../../../../scripts/fixtures/calc-cases.ts';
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
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../engine-limits';
import { evaluateTree, evaluateValue, type EvalContext } from '../evaluate';
import { nameResolver, simpleNameTarget } from '../names';
import { rangeReader, type ParameterKind } from '../range-reads';
import type { CellSource, SheetId } from '../source';
import { packageSource } from './package-source';

const enc = new TextEncoder();
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const num = (value: number): CalculatedValue => ({ kind: 'number', value });
const outside = (subject: Parameters<typeof unsupported>[1]) =>
  unsupported('outside-subset', subject);

const name = (key: string, text: string, local?: number) =>
  `<definedName name="${key}"${local === undefined ? '' : ` localSheetId="${local}"`}>${text}</definedName>`;

/** Each kind of defined text that is not a simple name. */
const COMPLEX: readonly (readonly [string, string])[] = [
  ['Total', 'SUM(S1!$A:$A)'],
  ['Mixed', 'S2!A$1'],
  ['Relative', 'S2!A1'],
  ['HalfRange', 'S2!$A$1:B$2'],
  ['HalfColumns', 'S2!$A:B'],
  ['NoPrefix', '$A$1'],
  ['Book', '[1]S2!$A$1'],
  ['TwoSheets', "'S1:S2'!$A$1"],
  ['Union', 'S2!$A$1,S2!$B$1'],
  ['Spaced', ' S2!$A$1'],
  ['Constant', '0.5'],
  ['Alias', 'Rate'],
  ['Broken', 'S2!#REF!'],
];

const source = packageSource(
  buildXlsx({
    definedNames:
      name('Rate', 'S1!$A$1', 0) +
      name('Rate', 'S2!$A$1') +
      name('Only', 'S2!$A$2', 1) +
      name('Amounts', 'S2!$A:$A') +
      name('Padded', 'S2!$A$001') +
      name('Band', 'S2!$A$01:$A$002') +
      name('FirstRow', 'S2!$001:$01') +
      name('UnknownTarget', "'s2'!$A$4") +
      name('XFE1', 'S1!$A$1') +
      name('Top', 'S2!$1:$1') +
      name('Box', 'S2!$A$1:$B$2') +
      name('Quoted', "'Other Sheet'!$A$1") +
      name('Gone', 'Missing!$A$1') +
      name('Dup', 'S2!$A$1') +
      name('DUP', 'S2!$A$2') +
      COMPLEX.map(([key, text]) => name(key, text)).join(''),
    sheets: [
      { name: 'S1', rows: row(1, [c('A1', 3)]) },
      {
        name: 'S2',
        rows:
          row(1, [c('A1', 5), c('B1', 50)]) +
          row(2, [c('A2', 6), c('B2', 60)]) +
          row(4, ['<c r="A4"><f>1</f></c>']),
        rels: [['rIdT1', `${REL_BASE}/table`, '../tables/table1.xml']],
      },
      { name: 'Other Sheet', rows: row(1, [c('A1', 21)]) },
    ],
    extraParts: [
      [
        'xl/tables/table1.xml',
        `${CT}.table+xml`,
        enc.encode(
          `<table xmlns="${NS_X}" id="1" name="Sales" displayName="Sales" ref="D1:D2">` +
            '<tableColumns count="1"><tableColumn id="1" name="Amount"/></tableColumns></table>'
        ),
      ],
    ],
  })
);

interface At {
  readonly sheet?: SheetId;
  readonly row?: number;
  readonly col?: number;
  readonly kind?: ParameterKind;
  readonly limits?: Partial<EngineLimits>;
  readonly src?: CellSource;
}

/** Evaluate formula text at a cell (S1!H2 by default), with the names of task 4.2. */
function evalAt(text: string, at: At = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const src = at.src ?? source;
  const sheet = at.sheet ?? 'S1';
  const row = at.row ?? 1;
  const col = at.col ?? 7;
  const counter = new RunCounter(resolveEngineLimits(at.limits));
  const names = nameResolver({ source: src, sheet, counter });
  const reader = rangeReader({ source: src, sheet, row, col, counter, name: names.resolve });
  const context: EvalContext = { sheet, row, col, counter, references: reader };
  const value =
    at.kind === 'many'
      ? evaluateValue(read.tree, read.tree.root, 'many', context)
      : evaluateTree(read.tree, context);
  return { value, reader, names, counter };
}
const value = (text: string, at: At = {}) => evalAt(text, at).value;

describe('the scope of a name (18.2.5, design D4)', () => {
  test('the sheet scope first, then the workbook scope', () => {
    // Spec scenario "A sheet-scoped name": the engine reads S1!A1.
    const local = evalAt('Rate*2');
    expect(local.value).toEqual(num(6));
    expect(local.reader.work).toEqual({ cellReads: 1, positions: 0, areas: 0 });
    expect(local.names.work).toEqual({ lookups: 1, targets: 1 });
    // S2 scopes no Rate: the workbook Rate, S2!A1.
    const book = evalAt('Rate*2', { sheet: 'S2' });
    expect(book.value).toEqual(num(10));
    expect(book.names.work).toEqual({ lookups: 2, targets: 1 });
    // A name of the scope of another sheet only.
    expect(value('Only', { sheet: 'S2' })).toEqual(num(6));
    expect(value('Only')).toEqual(errorValue('#NAME?'));
  });

  test('names compare without case (18.17.2.5)', () => {
    expect(value('rate')).toEqual(num(3));
    expect(value('RATE', { sheet: 'S2' })).toEqual(num(5));
    expect(value('s1!rATe', { sheet: 'S2' })).toEqual(num(3));
  });

  test('a sheet-qualified name resolves only in the scope of its sheet', () => {
    expect(value('S1!Rate*7', { sheet: 'S2' })).toEqual(num(21));
    expect(value('S2!Only')).toEqual(num(6));
    // S2 scopes no Rate, and the workbook Rate is no name of the scope of S2.
    const qualified = evalAt('S2!Rate');
    expect(qualified.value).toEqual(outside('complex-name'));
    expect(qualified.names.work).toEqual({ lookups: 1, targets: 0 });
    expect(value('S1!NoSuchName')).toEqual(outside('complex-name'));
    // A prefix that names no sheet can name a workbook (18.17.2.5): no guessed error.
    expect(value('NoSheet!Rate')).toEqual(outside('complex-name'));
    expect(evalAt('NoSheet!Rate').names.work.lookups).toBe(0);
    // The reasons of the sheet prefixes of task 4.1.
    expect(value('[1]S1!Rate')).toEqual(outside('external-reference'));
    expect(value("'S1:S2'!Rate")).toEqual(outside('sheet-range'));
  });

  test('an undefined name is #NAME? (18.17.3)', () => {
    // Spec scenario "A name that is not defined".
    const missing = evalAt('NoSuchName+1');
    expect(missing.value).toEqual(errorValue('#NAME?'));
    expect(missing.names.work).toEqual({ lookups: 2, targets: 0 });
  });

  test('two names of one key, and a table name, are outside the subset', () => {
    expect(value('Dup')).toEqual(outside('duplicate-name'));
    expect(value('dup+1')).toEqual(outside('duplicate-name'));
    // A table name shares the namespace of defined names (18.5.1.2).
    expect(value('Sales')).toEqual(outside('structured-reference'));
    expect(value('SALES*2')).toEqual(outside('structured-reference'));
  });
});

describe('simple names (design D4)', () => {
  test('a cell, a range, whole columns and whole rows, each with $ on each row and column', () => {
    const area = (text: string) => simpleNameTarget(text)?.shape;
    expect(area('S2!$A$1')).toBe('cell');
    expect(area('S2!$A$1:$B$2')).toBe('range');
    expect(area('S2!$A:$A')).toBe('columns');
    expect(area('S2!$1:$1')).toBe('rows');
    expect(area("'Other Sheet'!$A$1")).toBe('cell');
    for (const [, text] of COMPLEX) expect([text, area(text)]).toEqual([text, undefined]);
  });

  test('every other defined text gives complex-name', () => {
    // Spec scenario "A name that holds a formula".
    for (const [key] of COMPLEX) {
      const run = evalAt(key);
      expect([key, run.value]).toEqual([key, outside('complex-name')]);
      expect([key, run.names.work.targets, run.reader.work.cellReads]).toEqual([key, 0, 0]);
    }
  });

  test('the target carries its own spelling, even after a direct read on that sheet', () => {
    expect(value('S2!A1+UnknownTarget')).toEqual(unsupported('unknown-input', "'s2'!A4"));
    expect(value('UnknownTarget', { sheet: 'S2' })).toEqual(unsupported('unknown-input', 'A4'));
  });

  test('a padded row identifies the same target as its unpadded form (18.17.2.3.1)', () => {
    expect(value('Padded')).toEqual(num(5));
    expect(value('Band', { row: 1 })).toEqual(num(6));
    expect(value('FirstRow', { col: 1 })).toEqual(num(50));
    expect(simpleNameTarget("'Data!'!$XFD$01048576")?.from.row?.index).toBe(1048575);
    for (const invalid of ['S2!$A$000', 'S2!$A$01048577', 'S2!$01:$0', 'S2!$A$01+1'])
      expect(simpleNameTarget(invalid)).toBeUndefined();
  });

  test('an address outside the grid can be a name (18.17.5.1)', () => {
    expect(value('XFE1')).toEqual(num(3));
    expect(value('XFD1')).toEqual(num(0));
  });

  test('the value of a simple name is its target: a reference, read only where used', () => {
    expect(value('Quoted*2')).toEqual(num(42));
    expect(value('Box', { kind: 'many' })).toEqual({
      kind: 'reference',
      sheet: 'S2',
      areas: [{ top: 0, left: 0, bottom: 1, right: 1, prefix: 'S2!' }],
    });
    expect(value('Top', { kind: 'many' })).toMatchObject({
      areas: [{ top: 0, left: 0, bottom: 0, right: 16383 }],
    });
    // Where one value is expected, the implicit intersection of the target (18.17.2.4).
    expect(value('Amounts', { row: 1 })).toEqual(num(6));
    // A target on an undefined sheet is #REF!, as a reference with that prefix (design D4).
    expect(value('Gone')).toEqual(errorValue('#REF!'));
  });

  test('a range read through a name reads the cells that exist, with the subjects of its sheet', () => {
    const run = evalAt('Amounts', { kind: 'many' });
    expect(run.value).toEqual({
      kind: 'reference',
      sheet: 'S2',
      areas: [{ top: 0, left: 0, bottom: 1048575, right: 0, prefix: 'S2!' }],
    });
    const seen: number[] = [];
    const stop = run.reader.values(run.value as never, (v) => {
      if (v.kind === 'number') seen.push(v.value);
    });
    // S2!A4 is a formula with no stored value: the read stops there, after three positions.
    expect(seen).toEqual([5, 6]);
    expect(stop).toEqual(unsupported('unknown-input', 'S2!A4'));
    expect(run.reader.work).toEqual({ cellReads: 0, positions: 3, areas: 1 });
    expect(run.names.work).toEqual({ lookups: 2, targets: 1 });
  });
});

describe('the work of names (design D6)', () => {
  test('one step for each scope looked up and each code unit of the defined text, first', () => {
    // Charge both folded keys, both lookups, the target text and the cell read.
    const steps = 1 + 'Rate'.length + 2 + 'S2!$A$1'.length + 'S2'.length + 1;
    expect(evalAt('Rate', { sheet: 'S2' }).counter.steps).toBe(steps);
    expect(value('Rate', { sheet: 'S2', limits: { maxRunSteps: steps } })).toEqual(num(5));
    const limit = { status: 'limit', cap: 'run-steps' } as const;
    expect(value('Rate', { sheet: 'S2', limits: { maxRunSteps: steps - 1 } })).toEqual(limit);
    // The text counts before the engine reads it: with the lookups only, the run stops.
    expect(
      value('Rate', { sheet: 'S2', limits: { maxRunSteps: 1 + 'Rate'.length + 2 + 6 } })
    ).toEqual(limit);
    // A complex name counts its text too, and reads no cell: two lookups, as Total is no name
    // of the scope of S1.
    const total = 1 + 'Total'.length + 2 + 'SUM(S1!$A:$A)'.length;
    expect(evalAt('Total').counter.steps).toBe(total);
    expect(value('Total', { limits: { maxRunSteps: total - 1 } })).toEqual(limit);
  });

  test('a lookup asks the source for one key and scope, never for the names of the workbook', () => {
    const asked: string[] = [];
    const counting: CellSource = {
      ...source,
      name: (key, scope) => {
        asked.push(`${scope ?? '(workbook)'} ${key}`);
        return source.name(key, scope);
      },
    };
    expect(value('Rate', { src: counting, limits: { maxRunSteps: 4 } })).toEqual({
      status: 'limit',
      cap: 'run-steps',
    });
    expect(asked).toEqual([]);
    expect(value('Rate+NoSuchName', { sheet: 'S2', src: counting })).toEqual(errorValue('#NAME?'));
    expect(asked).toEqual(['S2 RATE', '(workbook) RATE', 'S2 NOSUCHNAME', '(workbook) NOSUCHNAME']);
  });
});

describe('the cases of the measured record that use names', () => {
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

  test('each normal formula with a name gives its current expectation', () => {
    const checked: string[] = [];
    for (const f of fixture.formulas()) {
      const cell = fixture.cell(f.sheet, f.row, f.col);
      const key = `${f.sheet}!${formatCellRef(f)}`;
      const c = CALC_CASES.get(key);
      if (cell.kind !== 'formula' || cell.type !== 'normal' || !c) continue;
      const read = parseFormulaText(cell.text);
      if (!read.ok || !read.tree.nodes.some((n) => n.kind === 'name')) continue;
      const counter = new RunCounter(resolveEngineLimits());
      const names = nameResolver({ source: fixture, sheet: f.sheet, counter });
      const reader = rangeReader({
        source: fixture,
        sheet: f.sheet,
        row: f.row,
        col: f.col,
        counter,
        name: names.resolve,
      });
      const result = evaluateTree(read.tree, {
        sheet: f.sheet,
        row: f.row,
        col: f.col,
        counter,
        references: reader,
      }) as FormulaResult;
      const expectation = currentExpect(c);
      switch (expectation.kind) {
        case 'record': {
          const measured = calculatedCell(record, f.sheet, formatCellRef(f));
          const mine = asCell(result);
          expect([key, typeof mine !== 'string' && mine.t, mine]).toEqual([
            key,
            measured.t,
            measured.t === 'n' ? { t: 'n', v: numberText(Number(measured.v)) } : measured,
          ]);
          break;
        }
        case 'unsupported':
          expect([key, asCell(result)]).toEqual([
            key,
            `${expectation.reason}${expectation.subject ? ` ${expectation.subject}` : ''}`,
          ]);
          break;
        default:
          throw new Error(`${key}: ${expectation.kind}`);
      }
      checked.push(key);
    }
    expect(checked).toEqual([
      'Refs!D5',
      'NameLocal!B1',
      'NameBook!B1',
      'NameBook!C1',
      'NameBook!D1',
      'NameBook!E1',
    ]);
  });
});
