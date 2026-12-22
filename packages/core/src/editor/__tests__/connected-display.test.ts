// The text of a connected cell outside the grid (`connected-display.ts`), read through the results
// of a mounted editor on a small synthetic workbook. The label uses the cell's number format
// (`x:numFmt`, ECMA-376 Part 1, 18.8.30 and 18.8.31); the stored `x:v` (18.3.1.96) stays as it is.

import { afterEach, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { sheetIndex, xmlPartOf } from '../../store/index.ts';
import { connectedResultsOf } from '../connected-editor.ts';
import type { ConnectionCell } from '../connection/types.ts';
import { GEN, ManualScheduler, opened, page } from '../connection/__tests__/harness.ts';
import { editingOf } from '../editing-registry.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { mountConnected } from './connected-mount.ts';

const [EUR, DATE, TEXT, HIDDEN] = [1, 2, 3, 4];
const xf = (id: number) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0"/>`;
const SUBTOTAL = 55.129999999999995;
const TOTAL = 119.77199999999999;

// Column A holds formulas with stored results, column B holds inputs.
const WORKBOOK = buildXlsx({
  styles: {
    numFmts: [
      '<numFmt numFmtId="164" formatCode="[$€-2]#,##0.00"/>',
      '<numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd"/>',
      '<numFmt numFmtId="166" formatCode=";;;"/>',
    ],
    cellXfs: [xf(164), xf(165), xf(49), xf(166)],
  },
  sheets: [
    {
      name: 'Items',
      cols: '<cols><col min="5" max="5" width="9" style="1"/></cols>',
      rows:
        row(1, [c('A1', SUBTOTAL, { f: 'B1*1' }), c('B1', SUBTOTAL)]) +
        row(2, [c('A2', SUBTOTAL, { f: 'B1*1', s: EUR }), c('B2', TOTAL, { s: EUR })]) +
        row(3, [c('A3', 46377, { f: 'B3*1', s: DATE }), c('B3', '00119.770', { s: EUR })]) +
        row(4, [c('A4', '00119.770', { f: 'B3&""', s: TEXT, t: 'str' })]) +
        row(5, [c('A5', 5, { f: 'B1*1', s: HIDDEN })]),
    },
  ],
});

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function shown(state: 'stored' | 'current', cells: readonly ConnectionCell[]) {
  const { viewer } = await mountConnected(viewers, WORKBOOK);
  const sent: { kind: string; viewId?: number }[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m as (typeof sent)[number]) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const runId = state === 'current' ? 1 : 0;
  if (runId)
    r.connection.receive({ kind: 'calculation', generation: GEN, revision: 1, runId, state });
  r.connection.setView('Items', { top: 0, left: 0, bottom: 9, right: 4 });
  const viewId = sent.filter((m) => m.kind === 'view').at(-1)!.viewId!;
  r.connection.receive(page(viewId, 1, runId, 0, true, [...cells]));
  const results = connectedResultsOf(viewer)!;
  const at = (rowAt: number, col = 0) => {
    const cell = results.cell('Items', rowAt, col)!;
    return results.text!('Items', cell);
  };
  return { viewer, results, at };
}

const current = (
  rowAt: number,
  text: string,
  valueKind: ConnectionCell['valueKind'],
  col = 0
): ConnectionCell => ({
  row: rowAt,
  col,
  text,
  state: 'current',
  ...(valueKind ? { valueKind } : {}),
});
const stored = (rowAt: number, text: string, col = 0): ConnectionCell => ({
  row: rowAt,
  col,
  text,
  state: 'stored',
});

test('a calculated number takes the format of its cell and keeps its value', async () => {
  const h = await shown('current', [
    current(0, String(TOTAL), 'number'),
    current(1, String(TOTAL), 'number'),
    current(2, '46378', 'number'),
    current(6, String(TOTAL), 'number', 4),
  ]);
  expect(h.at(0)).toBe('119.772');
  expect(h.at(1)).toBe('€119.77');
  expect(h.at(2)).toBe('2026-12-22');
  // No x:c: the column format (`x:col/@style`) applies, as in the grid.
  expect(h.at(6, 4)).toBe('€119.77');
  expect(h.results.cell('Items', 1, 0)?.text).toBe('119.77199999999999');
  h.viewer.select({ row: 1, col: 1 });
  expect(h.viewer.snapshot().activeCell?.content).toBe('119.77199999999999');
  h.viewer.select({ row: 1, col: 0 });
  expect(h.viewer.snapshot().activeCell?.content).toBe('=B1*1');
  h.viewer.setNumberLocale({ ...h.viewer.snapshot().numberLocale, decimal: ',', group: '.' });
  expect(h.at(1)).toBe('€119,77');
});

test('a stored number takes its type and its format from the workbook', async () => {
  const h = await shown('stored', [
    stored(0, String(SUBTOTAL)),
    stored(1, String(SUBTOTAL)),
    stored(1, String(TOTAL), 1),
    stored(2, '46377'),
  ]);
  expect(h.at(0)).toBe('55.13');
  expect(h.at(1)).toBe('€55.13');
  expect(h.at(1, 1)).toBe('€119.77');
  expect(h.at(2)).toBe('2026-12-21');
});

test('an identifier, an error and a boolean keep their text', async () => {
  const kept = await shown('stored', [stored(2, '00119.770', 1), stored(3, '00119.770')]);
  expect(kept.at(2, 1)).toBe('00119.770');
  expect(kept.at(3)).toBe('00119.770');
  const h = await shown('current', [
    current(0, 'TRUE', 'boolean'),
    current(1, '#DIV/0!', 'error'),
    current(3, '119.77199999999999', 'string'),
  ]);
  expect(h.at(0)).toBe('TRUE');
  expect(h.at(1)).toBe('#DIV/0!');
  expect(h.at(3)).toBe('119.77199999999999');
});

test('text of the host with no known type is not read as a number', async () => {
  const h = await shown('current', [current(1, '119.77199999999999', undefined)]);
  expect(h.at(1)).toBe('119.77199999999999');
  const other = await shown('stored', [stored(1, '55.1 approx.')]);
  expect(other.at(1)).toBe('55.1 approx.');
});

test('a number that its date format cannot show stays readable; a hidden one stays hidden', async () => {
  const h = await shown('current', [
    current(2, '-1.2000000000000002', 'number'),
    current(4, '5', 'number'),
  ]);
  expect(h.at(2)).toBe('-1.2');
  expect(h.at(4)).toBe('');
});

test('one label reads one cell, never the cells of the sheet', async () => {
  const h = await shown('current', [current(1, String(TOTAL), 'number')]);
  const { pkg, index } = editingOf(h.viewer)!.target!;
  const { cells } = sheetIndex(xmlPartOf(pkg, index.sheets[0]!.partName)!);
  const keys: unknown[] = [];
  const get = cells.get.bind(cells);
  const walk = () => {
    throw new Error('sheet scan');
  };
  Object.defineProperties(cells, {
    get: { configurable: true, value: (key: never) => (keys.push(key), get(key)) },
    [Symbol.iterator]: { configurable: true, value: walk },
    forEach: { configurable: true, value: walk },
    values: { configurable: true, value: walk },
    entries: { configurable: true, value: walk },
    keys: { configurable: true, value: walk },
  });
  expect(h.at(1)).toBe('€119.77');
  expect(new Set(keys).size).toBe(1);
});
