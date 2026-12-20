/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Workbook and sheet metadata in markup-compatibility branches (ECMA-376 Part 3, 7.5 to 7.7 and
// 9.3), and the work of repeated reads (server task 2.2): report locations (`CT_Location`, Part 1,
// 18.10.1.49), sheet entries (`CT_Sheets`, 18.2.20; `CT_Sheet`, 18.2.19), defined names
// (`CT_DefinedName`, 18.2.5), calculation flags (`CT_CalcPr`, 18.2.2; `CT_SheetCalcPr`,
// 18.3.1.79), and shared formula children (`CT_CellFormula`, 18.3.1.40).
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { xmlPartOf } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  SALES,
  buildPivotWorkbook,
  salesOutput,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { runFormulas } from '../../formula-engine/run';
import { proofLayer, provenCellSource } from '../proven-source';
import { readStoredPage } from '../read-pages';
import { snapshotCellSource } from '../sheet-reader';
import { openWorkbookSnapshot, snapshotState, type WorkbookSnapshot } from '../snapshot';
import { open } from './fixtures';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const alt = (inner: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:u="urn:example"><mc:Choice Requires="u">` +
  `${inner}</mc:Choice><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

function patch(bytes: Uint8Array, suffix: string, change: (xml: string) => string): Uint8Array {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  const files = new Map(zip.entries);
  const key = [...files.keys()].find((k) => k.endsWith(suffix))!;
  const xml = new TextDecoder().decode(files.get(key));
  const changed = change(xml);
  expect(changed).not.toBe(xml);
  files.set(key, new TextEncoder().encode(changed));
  return writeZip(files);
}
function proven(s: WorkbookSnapshot) {
  const made = provenCellSource(s, null);
  if (!made.ok) throw new Error(made.refusal);
  return made;
}
function run(s: WorkbookSnapshot, sheet: string) {
  const { source } = proven(s);
  const r = runFormulas(source, source.formulas());
  if (r.status !== 'done') throw new Error(r.cap);
  return r.results.get(sheet);
}
function firstPage(s: WorkbookSnapshot, sheet = 0) {
  const r = readStoredPage(s, null, {
    revision: s.revision,
    generation: 0,
    sheet,
    r0: 0,
    c0: 0,
    r1: 99,
    c1: 9,
  });
  if (!r.ok) throw new Error(r.refusal);
  return r.page;
}

describe('a report location that does not read', () => {
  test('the report owns its whole sheet: unknown, no proof, stale on a read', () => {
    const output = new Map(salesOutput());
    output.set(5, ['<c r="B5"><f>10+35</f><v>45</v></c>']);
    const base = buildPivotWorkbook({ reports: [{ ...SALES, output }], cache: { invalid: true } });
    const bytes = patch(base, 'pivotTable1.xml', (x) => x.replace(/<location [^>]+\/>/, alt));
    const { snapshot: s } = open(bytes);
    const { source } = proven(s);
    expect(source.cell('Report', 4, 1)).toEqual({ kind: 'unknown' });
    expect([...source.formulas()].some((p) => p.sheet === 'Report')).toBe(false);
    const value = { kind: 'number', value: 75 } as const;
    expect(proofLayer(s, 1, [{ sheet: 'Report', row: 4, col: 1, value }])).toEqual({
      ok: false,
      refusal: 'report-output',
    });
    const b5 = firstPage(s, 1).cells.find((x) => x.row === 4 && x.col === 1);
    expect(b5).toMatchObject({ derived: 'report', stale: true });
  });
});

describe('workbook entries in a markup-compatibility branch', () => {
  const local = '<definedName name="Amount" localSheetId="0">S!$A$1</definedName>';
  const global = '<definedName name="Amount">S!$A$2</definedName>';
  const book = (definedNames: string, calcPr = 'calcId="1"') =>
    buildXlsx({
      calcPr,
      definedNames,
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 9), c('B1', 999, { f: 'Amount+1' })]) + row(2, [c('A2', 20)]),
        },
      ],
    });

  test('a wrapped local name makes its key ambiguous, never the workbook name', () => {
    expect(run(open(book(global + local)).snapshot, 'S')!.get('B1')).toEqual({
      kind: 'number',
      value: 10,
    });
    const wrapped = patch(book(global + local), 'workbook.xml', (x) =>
      x.replace(local, alt(local))
    );
    const b1 = run(open(wrapped).snapshot, 'S')!.get('B1');
    expect(b1?.kind).toBe('unsupported');
  });

  test('a wrapped list of names makes every name ambiguous', () => {
    const wrapped = patch(book(global), 'workbook.xml', (x) =>
      x.replace(/<definedNames>.*<\/definedNames>/, (d) => alt(d))
    );
    const source = snapshotCellSource(open(wrapped).snapshot)!;
    expect(source.name('AMOUNT', null)).toEqual({ kind: 'ambiguous' });
  });

  test('name records are frozen', () => {
    const source = snapshotCellSource(open(book(global + local)).snapshot)!;
    const name = source.name('AMOUNT', 'S');
    expect(name).toMatchObject({ kind: 'defined', text: 'S!$A$1' });
    expect(Object.isFrozen(name)).toBe(true);
  });

  test('a wrapped sheet entry refuses the open: no sheet gets another position', () => {
    const two = buildXlsx({
      sheets: [
        { name: 'T', rows: row(1, [c('A1', 1)]) },
        { name: 'S', rows: row(1, [c('A1', 9)]) },
      ],
    });
    expect(openWorkbookSnapshot(two).ok).toBe(true);
    const wrapped = patch(two, 'workbook.xml', (x) => x.replace(/<sheet [^>]+\/>/, alt));
    expect(openWorkbookSnapshot(wrapped)).toEqual({ ok: false, refusal: 'ambiguous-workbook' });
  });

  test('a wrapped calculation flag still asks for calculation', () => {
    const bytes = patch(book(global, 'calcId="1" fullCalcOnLoad="1"'), 'workbook.xml', (x) =>
      x.replace(/<calcPr[^>]*\/>/, alt)
    );
    const s = open(bytes).snapshot;
    expect(s.calc.fullCalcOnLoad).toBe(true);
    expect(firstPage(s).cells[1]).toMatchObject({ formula: true, stale: true });
  });

  test('a wrapped sheet calculation flag still asks for calculation', () => {
    const plain = buildXlsx({
      sheets: [
        { name: 'S', rows: row(1, [c('B1', 999, { f: '1+1' })]), calcPr: 'fullCalcOnLoad="1"' },
      ],
    });
    const bytes = patch(plain, 'sheet1.xml', (x) => x.replace(/<sheetCalcPr[^>]*\/>/, alt));
    const s = open(bytes).snapshot;
    expect(s.sheets[0]!.stale).toBe(true);
    expect(firstPage(s).cells[0]).toMatchObject({ stale: true });
  });
});

describe('the work of repeated reads', () => {
  test('the root of a worksheet is read once for a snapshot, not once for each formula', () => {
    const rows = Array.from({ length: 64 }, (_, i) =>
      row(i + 1, [c(`A${i + 1}`, 2, { f: '1+1' })])
    );
    const { snapshot: s } = open(buildXlsx({ sheets: [{ name: 'S', rows: rows.join('') }] }));
    const state = snapshotState(s)!;
    const root = xmlPartOf(state.pkg, state.book.sheets[0]!.partName)!.root;
    const iterator = Array.prototype[Symbol.iterator];
    let scans = 0;
    const { source } = proven(s);
    try {
      Array.prototype[Symbol.iterator] = function (this: unknown[]) {
        if (this === root.children) scans += 1;
        return iterator.call(this);
      };
      expect([...source.formulas()].length).toBe(64);
      expect([...proven(s).source.formulas()].length).toBe(64);
      expect(runFormulas(source, source.formulas()).status).toBe('done');
    } finally {
      Array.prototype[Symbol.iterator] = iterator;
    }
    expect(scans).toBeLessThanOrEqual(2);
  });

  /** A shared group of `n` children whose master text is 2,000 code units long. */
  const group = (n: number) => {
    const text = `B1+"${'x'.repeat(2000)}"`;
    const master = `<f t="shared" si="0" ref="A1:A${n + 1}">${text}</f><v>0</v>`;
    const rows =
      row(1, [`<c r="A1">${master}</c>`, c('B1', 1)]) +
      Array.from({ length: n }, (_, j) =>
        row(j + 2, [`<c r="A${j + 2}"><f t="shared" si="0"/><v>0</v></c>`])
      ).join('');
    return open(buildXlsx({ sheets: [{ name: 'S', rows }] })).snapshot;
  };

  test('a shared child is moved on first read only, once for each snapshot', () => {
    const s = group(32);
    const { source } = proven(s);
    const limited = runFormulas(source, source.formulas(), { limits: { maxBuildCodeUnits: 1 } });
    expect(limited.status).toBe('limit');
    expect(proven(s).source.cell('S', 0, 1)).toEqual({ kind: 'number', value: 1 });
    expect(
      proofLayer(s, 1, [{ sheet: 'S', row: 0, col: 1, value: { kind: 'number', value: 8 } }])
    ).toEqual({ ok: false, refusal: 'not-formula' });
    expect(s.work().translations).toBe(0);
    expect(run(s, 'S')!.size).toBe(33);
    expect(s.work()).toMatchObject({ translations: 32, translatedUnits: 32 * 2005 });
    expect(run(s, 'S')!.size).toBe(33);
    expect(s.work().translations).toBe(32);
  });

  test('a child whose formula cannot move is unknown, and its sheet stays available', () => {
    const master = '<f t="shared" si="0" ref="A1:A2">B1048576+1</f><v>1</v>';
    const rows =
      row(1, [`<c r="A1">${master}</c>`]) +
      row(2, ['<c r="A2"><f t="shared" si="0"/><v>2</v></c>', '<c r="C2"><f>A2+1</f></c>']);
    const s = open(buildXlsx({ sheets: [{ name: 'S', rows }] })).snapshot;
    const source = snapshotCellSource(s)!;
    expect(source.sheet('S')).toEqual({ id: 'S' });
    expect(source.cell('S', 1, 0)).toEqual({ kind: 'unknown' });
    expect(source.cell('S', 0, 0)).toMatchObject({ kind: 'formula', text: 'B1048576+1' });
    expect(run(s, 'S')!.get('C2')?.kind).toBe('unsupported');
  });
});

describe('content in an element that a reader can unwrap', () => {
  // An ignorable element with a ProcessContent name pair: a reader reads its children in its
  // place (ECMA-376 Part 3, 7.2, 7.3 and 9.2).
  const keep = (body: string) =>
    `<u:keep xmlns:mc="${MC}" xmlns:u="urn:example" mc:Ignorable="u" ` +
    `mc:ProcessContent="u:keep">${body}</u:keep>`;
  const cells = buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 177)]) + row(2, [c('A2', 178, { f: 'A1+1' })]) }],
  });

  for (const [label, change] of [
    ['a row', (x: string) => x.replace(/<row [^>]+>.*?<\/row>/, keep)],
    ['a nested row', (x: string) => x.replace(/<row [^>]+>.*?<\/row>/, (r) => keep(keep(r)))],
    ['a cell', (x: string) => x.replace(/<c [^>]+>.*?<\/c>/, keep)],
  ] as const)
    test(`${label}: the sheet is unavailable to a read and a run, never blank`, () => {
      const s = open(patch(cells, 'sheet1.xml', change)).snapshot;
      const read = readStoredPage(s, null, {
        revision: s.revision,
        generation: 0,
        sheet: 0,
        r0: 0,
        c0: 0,
        r1: 9,
        c1: 9,
      });
      expect(read).toEqual({ ok: false, refusal: 'unavailable-sheet' });
      expect(proven(s).source.cell('S', 0, 0)).toEqual({ kind: 'unknown' });
      expect(run(s, 'S')!.get('A2')).toEqual({
        kind: 'unsupported',
        reason: 'outside-subset',
        subject: 'unreached-sheet',
      });
    });

  const local = '<definedName name="Amount" localSheetId="0">S!$A$1</definedName>';
  const global = '<definedName name="Amount">S!$A$2</definedName>';
  const book = buildXlsx({
    calcPr: 'calcId="1" fullCalcOnLoad="1"',
    definedNames: global + local,
    sheets: [
      {
        name: 'S',
        rows: row(1, [c('A1', 9), c('B1', 999, { f: 'Amount+1' })]) + row(2, [c('A2', 20)]),
      },
    ],
  });

  test('a local name makes its key ambiguous, never the workbook name', () => {
    const s = open(patch(book, 'workbook.xml', (x) => x.replace(local, keep(local)))).snapshot;
    expect(run(s, 'S')!.get('B1')?.kind).toBe('unsupported');
  });

  test('a calculation flag of the workbook or the sheet still asks for calculation', () => {
    const wb = open(
      patch(book, 'workbook.xml', (x) => x.replace(/<calcPr[^>]*\/>/, keep))
    ).snapshot;
    expect(wb.calc.fullCalcOnLoad).toBe(true);
    expect(firstPage(wb).cells[1]).toMatchObject({ formula: true, stale: true });
    const plain = buildXlsx({
      sheets: [
        { name: 'S', rows: row(1, [c('B1', 999, { f: '1+1' })]), calcPr: 'fullCalcOnLoad="1"' },
      ],
    });
    const sheet = open(
      patch(plain, 'sheet1.xml', (x) => x.replace(/<sheetCalcPr[^>]*\/>/, keep))
    ).snapshot;
    expect(sheet.sheets[0]!.stale).toBe(true);
  });

  test('a sheet entry refuses the open', () => {
    const bytes = patch(book, 'workbook.xml', (x) => x.replace(/<sheet [^>]+\/>/, keep));
    expect(openWorkbookSnapshot(bytes)).toEqual({ ok: false, refusal: 'ambiguous-workbook' });
  });
});
