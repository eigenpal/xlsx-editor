/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cells of a structured reference (x:table, CT_Table, ECMA-376 Part 1, 18.5.1.2, and
// x:tableColumn, CT_TableColumn, 18.5.1.3), and the order of a refusal: the graph and the
// evaluator decide from the table definition, before a read of any cell.
import { expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, sheetNameKey } from '@xlsx-editor.dev/core/store';
import { parseFormulaText } from '../../formula/parser';
import { unsupported } from '../../formula/formula-values';
import { resolveEngineLimits, RunCounter } from '../engine-limits';
import { evaluateTree } from '../evaluate';
import { referenceBinder } from '../graph';
import { rangeReader } from '../range-reads';
import type { CellSource, TableInput } from '../source';
import { structuredBinder } from '../structured';

const COLUMNS: Record<string, number | null> = { QTY: 1, 'UNIT PRICE': 2, '#DATA': 3, TWICE: null };
// `Orders` is S!B2:E6: a header, three records and a totals row.
const orders: TableInput = {
  sheet: 'S',
  area: { top: 1, left: 1, bottom: 5, right: 4 },
  header: [1, 1],
  data: [2, 4],
  totals: [5, 5],
  column: (key) => (Object.hasOwn(COLUMNS, key) ? COLUMNS[key] : undefined),
};

function at(text: string, cell = 'H4', table: TableInput = orders, sheet = 'S') {
  let units = 0;
  const bind = structuredBinder(
    { table: (key) => (key === sheetNameKey('Orders') ? table : undefined) },
    (n) => (units += n)
  );
  const place = { sheet, ...parseCellRef(cell)! };
  const found = bind(text, place);
  if (found) expect(units).toBe(text.length);
  // The same text again takes the same cells and pays for no text.
  const paid = units;
  expect(bind(text, place)).toEqual(found);
  expect(units).toBe(paid);
  if (!found) return undefined;
  const { top, left, bottom, right } = found.area;
  const ends = [formatCellRef({ row: top, col: left }), formatCellRef({ row: bottom, col: right })];
  return ends[0] === ends[1] ? ends[0] : ends.join(':');
}

test('a reference gives one area of the table', () => {
  const cases: Readonly<Record<string, string>> = {
    'Orders[Qty]': 'B3:B5',
    'ORDERS[qty]': 'B3:B5',
    'Orders[[Qty]]': 'B3:B5',
    'Orders[ [Unit Price] ]': 'C3:C5',
    'Orders[]': 'B3:E5',
    'Orders[#Data]': 'B3:E5',
    "Orders['#Data]": 'D3:D5',
    'Orders[#All]': 'B2:E6',
    'Orders[[#All],[Qty]]': 'B2:B6',
    'Orders[[#Headers],[Qty]:[Unit Price]]': 'B2:C2',
    'Orders[[Unit Price]:[Qty]]': 'B3:C5',
    'Orders[#Totals]': 'B6:E6',
    'Orders[[#Data],[#Totals],[Qty]]': 'B3:B6',
    'Orders[[#Headers],[#Data],[Qty]]': 'B2:B5',
    'Orders[@]': 'B4:E4',
    'Orders[@Qty]': 'B4',
    'Orders[@[Unit Price]]': 'C4',
    'Orders[@[Qty]:[Unit Price]]': 'B4:C4',
    'Orders[[#This Row],[Qty]]': 'B4',
    'Orders[[#this row],[Qty]]': 'B4',
  };
  for (const [text, area] of Object.entries(cases)) expect([text, at(text)]).toEqual([text, area]);
});

test('the current row is a record of the table on its own sheet', () => {
  expect(['H2', 'H3', 'H5', 'H6', 'H7'].map((cell) => at('Orders[@Qty]', cell))).toEqual([
    undefined,
    'B3',
    'B5',
    undefined,
    undefined,
  ]);
  expect(at('Orders[@Qty]', 'H4', orders, 'Other')).toBeUndefined();
  expect(at('Orders[Qty]', 'H40', orders, 'Other')).toBe('B3:B5');
  const bare = { ...orders, header: undefined, data: undefined, totals: undefined };
  for (const text of ['Orders[Qty]', 'Orders[@Qty]', 'Orders[#Headers]', 'Orders[#Totals]'])
    expect([text, at(text, 'H4', bare)]).toEqual([text, undefined]);
});

const REFUSED = [
  '[Qty]',
  '[@Qty]',
  '[[#This Row],[Qty]]',
  'Unknown[Qty]',
  'Orders[Unknown]',
  'Orders[Twice]',
  'Orders[__proto__]',
  'Orders[[Qty],[Unit Price]]',
  'Orders[[Qty],[#Data]]',
  'Orders[[#Data],[#Data],[Qty]]',
  'Orders[[#Headers],[#Totals]]',
  'Orders[[#This Row],[#Headers],[Qty]]',
  'Orders[#Other]',
  'Orders[[#Data],[Qty]:[Twice]]',
];

/** A source of the table that fails the test on any read of a cell. */
const closed: CellSource = {
  sheet: (key) => (key === 'S' ? { id: 'S' } : undefined),
  cell: () => {
    throw Error('a cell was read');
  },
  cells: () => {
    throw Error('a range was read');
  },
  name: (key) => (key === 'ORDERS' ? { kind: 'table' } : undefined),
  table: (key) => (key === 'ORDERS' ? orders : undefined),
  *formulas() {},
};

test('a refusal comes before any read, in the graph and in the evaluator', () => {
  const cell = { sheet: 'S', ...parseCellRef('H4')! };
  for (const text of REFUSED) {
    expect([text, at(text)]).toEqual([text, undefined]);
    const read = parseFormulaText('SUM(' + text + ')');
    if (!read.ok) throw Error(text);
    const bound = referenceBinder(closed, { charge: () => undefined }).inputsOf(read.tree, cell);
    // With no certain area, the formula stays a reader of any cell.
    expect([text, bound.inputs, bound.anywhere]).toEqual([text, [], true]);
    const counter = new RunCounter(resolveEngineLimits());
    const references = rangeReader({
      source: closed,
      ...cell,
      counter,
      structured: bound.structured,
      name: () => unsupported('outside-subset', 'defined-name'),
      input: () => {
        throw Error('an input was read');
      },
    });
    const result = evaluateTree(read.tree, { ...cell, counter, references });
    expect([text, result]).toEqual([text, unsupported('outside-subset', 'structured-reference')]);
  }
});

test('the graph names exactly the cells of the reference', () => {
  const read = parseFormulaText('SUMIFS(Orders[Qty],Orders[Unit Price],Orders[@Qty])');
  if (!read.ok) throw Error('parse');
  const bound = referenceBinder(closed, { charge: () => undefined }).inputsOf(read.tree, {
    sheet: 'S',
    ...parseCellRef('H4')!,
  });
  expect(bound.anywhere).toBe(false);
  expect(bound.spans).toEqual([]);
  expect(bound.inputs.map((input) => [input.sheet, ...input.areas])).toEqual([
    ['S', { top: 2, bottom: 4, left: 1, right: 1 }],
    ['S', { top: 2, bottom: 4, left: 2, right: 2 }],
    ['S', { top: 3, bottom: 3, left: 1, right: 1 }],
  ]);
});

test('one text binds once for a column, and each record takes its own row', () => {
  let lookups = 0;
  let units = 0;
  const long: TableInput = { ...orders, data: [2, 50_001] };
  const bind = structuredBinder({ table: () => (lookups++, long) }, (n) => (units += n));
  const text = 'Orders[[#This Row],[Qty]]';
  for (const row of [2, 3, 50_001])
    expect(bind(text, { sheet: 'S', row, col: 9 })?.area).toEqual({
      top: row,
      bottom: row,
      left: 1,
      right: 1,
    });
  // A known text keeps no row of another formula.
  for (const row of [1, 50_002]) expect(bind(text, { sheet: 'S', row, col: 9 })).toBeUndefined();
  expect(bind(text, { sheet: 'Other', row: 3, col: 9 })).toBeUndefined();
  expect([lookups, units]).toEqual([1, text.length]);
});

test('the evaluator takes the bound area for the step of its node, with no table lookup', () => {
  const cell = { sheet: 'S', ...parseCellRef('H4')! };
  const read = parseFormulaText('ROWS(Orders[Qty])');
  if (!read.ok) throw Error('parse');
  const node = read.tree.nodes.find((n) => n.kind === 'structured')!;
  if (node.kind !== 'structured') throw Error('node');
  const bound = referenceBinder(closed, { charge: () => undefined }).inputsOf(read.tree, cell);
  const counter = new RunCounter(resolveEngineLimits());
  const references = (structured: typeof bound.structured) =>
    rangeReader({
      source: {
        ...closed,
        table: () => {
          throw Error('a table was read');
        },
      },
      ...cell,
      counter,
      structured,
      name: () => unsupported('outside-subset', 'defined-name'),
    });
  expect(references(bound.structured).node(node, [])).toMatchObject({
    kind: 'reference',
    areas: [{ top: 2, bottom: 4, left: 1, right: 1 }],
  });
  // An area that the graph does not hold has no edge, so the evaluator refuses it.
  expect(references(undefined).node(node, [])).toEqual(
    unsupported('outside-subset', 'structured-reference')
  );
  expect(counter.steps).toBe(0);
});

test('an escaped bracket in a caption is no special item, and a long caption reads once', () => {
  const captions = new Map([
    [sheetNameKey('A[#\u00e9'), 1],
    [sheetNameKey('[#a'.repeat(100_000)), 2],
  ]);
  const table: TableInput = { ...orders, column: (key) => captions.get(key) };
  const special = structuredBinder({ table: () => table }, () => undefined);
  const cell = { sheet: 'S', row: 3, col: 9 };
  expect(special("Orders[A'[#\u00e9]", cell)?.area.left).toBe(1);
  expect(special('Orders[#Hea\u0111ers]', cell)).toBeUndefined();
  expect(special('Orders[[#Th\u0131s Row],[Qty]]', cell)).toBeUndefined();
  // A quadratic scan of these 400,000 code units would pass the time limit of the test.
  expect(special('Orders[' + "'[#a".repeat(100_000) + ']', cell)?.area.left).toBe(2);
});
