/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Edge cases of the snapshot reads (server task 2.2): markup-compatibility branches with no
// single formula (ECMA-376 Part 3, 7.5 to 7.7), worksheets with no single `x:sheetData`
// (`CT_Worksheet`, Part 1, 18.3.1.99; 18.3.1.80), report output on a sheet whose `@name` holds an
// escape (`CT_Sheet`, 18.2.19; `ST_Xstring`, 22.9.2.19; `CT_Location`, 18.10.1.49), the stale
// state and the owner of each derived cell, frozen values, and the work of range reads.
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  SALES,
  buildPivotWorkbook,
  salesOutput,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { runFormulas } from '../../formula-engine/run';
import { proofLayer, provenCellSource } from '../proven-source';
import { readStoredPage, type ReadPage, type ReadRequest } from '../read-pages';
import { snapshotCellSource } from '../sheet-reader';
import type { WorkbookSnapshot } from '../snapshot';
import { open } from './fixtures';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const wrap = (inner: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:u="urn:example">${inner}</mc:AlternateContent>`;
const choice = (inner: string) => `<mc:Choice Requires="u">${inner}</mc:Choice>`;
const fallback = (inner: string) => `<mc:Fallback>${inner}</mc:Fallback>`;

function read(s: WorkbookSnapshot, request: Partial<ReadRequest> = {}) {
  return readStoredPage(s, null, {
    revision: s.revision,
    generation: 0,
    sheet: 0,
    r0: 0,
    c0: 0,
    r1: 299,
    c1: 9,
    ...request,
  });
}
function page(s: WorkbookSnapshot, request: Partial<ReadRequest> = {}): ReadPage {
  const r = read(s, request);
  if (!r.ok) throw new Error(r.refusal);
  return r.page;
}
function proven(s: WorkbookSnapshot) {
  const made = provenCellSource(s, null);
  if (!made.ok) throw new Error(made.refusal);
  return made;
}
/** A copy of a package with one part changed by `change`. */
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
const book = (a1: string) =>
  buildXlsx({ sheets: [{ name: 'S', rows: row(1, [a1, '<c r="B1"><f>A1+1</f></c>']) }] });

describe('wrapped formulas with no single meaning', () => {
  const f = '<f>20+3</f><v>23</v>';
  for (const [label, inner] of [
    ['an empty Fallback', choice(f) + fallback('')],
    ['no Fallback', choice(f)],
    ['an empty Choice', choice('') + fallback(f)],
    ['two Fallbacks', choice(f) + fallback(f) + fallback(f)],
    ['a nested wrapper', choice(f) + fallback(wrap(choice(f) + fallback(f)))],
  ] as const)
    test(`${label}: shown by the core choice, never calculated or read by a run`, () => {
      const { snapshot: s } = open(book(`<c r="A1">${wrap(inner)}</c>`));
      expect(page(s).cells[0]).toMatchObject({ formula: true });
      const { source } = proven(s);
      expect(source.cell('S', 0, 0)).toEqual({ kind: 'unknown' });
      const r = runFormulas(source, source.formulas());
      if (r.status !== 'done') throw new Error(r.cap);
      expect(r.results.get('S')!.has('A1')).toBe(false);
      expect(r.results.get('S')!.get('B1')).toEqual({
        kind: 'unsupported',
        reason: 'unknown-input',
        subject: 'A1',
      });
    });

  test('one Choice and one Fallback with the same formula still calculate (control)', () => {
    const { snapshot: s } = open(book(`<c r="A1">${wrap(choice(f) + fallback(f))}</c>`));
    const { source } = proven(s);
    const r = runFormulas(source, source.formulas());
    expect(r.status === 'done' && r.results.get('S')!.get('B1')).toEqual({
      kind: 'number',
      value: 24,
    });
  });
});

describe('a worksheet with no single x:sheetData', () => {
  const base = buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 177)]) }] });
  const body = /<sheetData>.*?<\/sheetData>/;
  for (const [label, change] of [
    ['wrapped', (x: string) => x.replace(body, (d) => wrap(choice(d) + fallback(d)))],
    ['absent', (x: string) => x.replace(body, '')],
    ['repeated', (x: string) => x.replace('<sheetData>', '<sheetData/><sheetData>')],
  ] as const)
    test(`${label}: the read is refused and the sheet is unavailable to a run`, () => {
      const { snapshot: s } = open(patch(base, 'sheet1.xml', change));
      expect(read(s)).toEqual({ ok: false, refusal: 'unavailable-sheet' });
      expect(proven(s).source.sheet('S')).toEqual({ unavailable: true });
    });
});

describe('report output on a sheet whose name holds an escape', () => {
  test('the decoded name finds the report: unknown to a run, no proof, derived on a read', () => {
    const output = new Map(salesOutput());
    output.set(5, ['<c r="B5"><f>10+35</f><v>45</v></c>']);
    const bytes = patch(
      buildPivotWorkbook({ reports: [{ ...SALES, output }] }),
      'workbook.xml',
      (x) => x.replace('name="Report"', 'name="Report_x0041_"')
    );
    const { snapshot: s } = open(bytes);
    expect(s.sheets[1]!.name).toBe('ReportA');
    const { source } = proven(s);
    expect(source.cell('ReportA', 4, 1)).toEqual({ kind: 'unknown' });
    expect([...source.formulas()].some((p) => p.sheet === 'ReportA')).toBe(false);
    const value = { kind: 'number', value: 75 } as const;
    expect(proofLayer(s, 1, [{ sheet: 'ReportA', row: 4, col: 1, value }])).toEqual({
      ok: false,
      refusal: 'report-output',
    });
    const b5 = page(s, { sheet: 1 }).cells.find((x) => x.row === 4 && x.col === 1);
    expect(b5).toMatchObject({ derived: 'report' });
  });
});

describe('the stale state of derived cells', () => {
  const report = (formula: string, full: boolean) => {
    const output = new Map(salesOutput());
    output.set(5, [`<c r="B5">${formula}</c>`]);
    let bytes = buildPivotWorkbook({ reports: [{ ...SALES, output }] });
    if (full)
      bytes = patch(bytes, 'workbook.xml', (x) =>
        x.includes('<calcPr')
          ? x.replace(/<calcPr[^>]*\/>/, '<calcPr calcId="1" fullCalcOnLoad="1"/>')
          : x.replace('</workbook>', '<calcPr calcId="1" fullCalcOnLoad="1"/></workbook>')
      );
    const s = open(bytes).snapshot;
    return page(s, { sheet: 1 }).cells.find((x) => x.row === 4 && x.col === 1);
  };

  test('a report formula keeps the formula rules: a flag or no cached value is stale', () => {
    expect(report('<f>10+35</f><v>45</v>', false)).toMatchObject({ stale: false });
    expect(report('<f>10+35</f><v>45</v>', true)).toMatchObject({ stale: true });
    expect(report('<f>10+35</f>', false)).toMatchObject({ stale: true, derived: 'report' });
  });

  test('an array output cell is derived with or without a flag', () => {
    const s = open(
      buildXlsx({
        calcPr: 'calcId="1" fullCalcOnLoad="0"',
        sheets: [
          {
            name: 'Calc',
            rows: row(1, ['<c r="A1"><f t="array" ref="A1:B1">{2,4}</f><v>2</v></c>', c('B1', 4)]),
          },
        ],
      })
    ).snapshot;
    expect(page(s).cells[1]).toMatchObject({ derived: 'array', stale: false });
  });
});

describe('frozen values', () => {
  test('a read value cannot change a later read', () => {
    const s = open(
      buildXlsx({
        strings: ['original'],
        sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' }), c('B1', 0, { t: 's' })]) }],
      })
    ).snapshot;
    const first = page(s);
    expect(Object.isFrozen(first.cells[0]!.value)).toBe(true);
    expect(() => {
      (first.cells[0]!.value as { value: string }).value = 'changed';
    }).toThrow();
    expect(page(s).cells[1]!.value).toEqual({ kind: 'string', value: 'original' });
    const source = snapshotCellSource(s)!;
    expect(Object.isFrozen(source.cell('S', 0, 0))).toBe(true);
  });
});

describe('the work of reads', () => {
  test('a shared item named by formula caches is sized once', () => {
    const text = '界'.repeat(22_000);
    const rows = Array.from({ length: 16 }, (_, i) =>
      row(i + 1, [c(`A${i + 1}`, 0, { t: 's', f: '"abc"' })])
    ).join('');
    const s = open(buildXlsx({ strings: [text], sheets: [{ name: 'S', rows }] })).snapshot;
    const cold = page(s, { r1: 15, c1: 0 });
    expect(cold.cells.map((x) => x.value.kind)).toEqual(Array(16).fill('too-large'));
    expect(cold.work.textUnits).toBeLessThanOrEqual(22_000);
    expect(page(s, { r1: 15, c1: 0 }).work.textUnits).toBe(0);
  });

  /** Block visits of a range read over `n` unrelated rows, then `n` array rows. */
  function rangeVisits(n: number) {
    const rows = Array.from({ length: 2 * n }, (_, i) =>
      row(
        i + 1,
        i < n
          ? [c(`A${i + 1}`, 1)]
          : [
              `<c r="C${i + 1}"><f t="array" ref="C${i + 1}:D${i + 1}">{1,2}</f><v>1</v></c>`,
              c(`D${i + 1}`, 2),
            ]
      )
    ).join('');
    const { snapshot: s } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const { source } = proven(s);
    const before = s.work().blockVisits;
    const first = [...source.cells('S', { top: 0, bottom: 2 * n, left: 3, right: 3 })][0];
    expect(first).toMatchObject({ row: n, col: 3 });
    return s.work().blockVisits - before;
  }

  test('a range read checks the ranges of its rows, not every range for every row', () => {
    const small = rangeVisits(16);
    const large = rangeVisits(128);
    expect(large / small).toBeLessThan(12);
    expect(large).toBeLessThanOrEqual(128 * 8);
  });

  test('a read of a sheet with more ranges than an index takes is refused', () => {
    const rows = Array.from({ length: 257 }, (_, k) =>
      row(k + 1, [`<c r="A${k + 1}"><f t="array" ref="A${k + 1}:B${k + 1}">{1,2}</f><v>1</v></c>`])
    ).join('');
    const { snapshot: s } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    expect(read(s)).toEqual({ ok: false, refusal: 'unavailable-sheet' });
  });

  test('the branches of a wrapped master give one range', () => {
    const n = 129;
    const f = (i: number) => `<f t="array" ref="A${i}:B${i}">{1,2}</f><v>1</v>`;
    const rows = Array.from({ length: n }, (_, k) =>
      row(k + 1, [
        `<c r="A${k + 1}">${wrap(choice(f(k + 1)) + fallback(f(k + 1)))}</c>`,
        c(`B${k + 1}`, 2),
        c(`D${k + 1}`, 10),
      ])
    ).join('');
    const { snapshot: s } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const source = snapshotCellSource(s)!;
    expect(source.sheet('S')).toEqual({ id: 'S' });
    expect(source.cell('S', 0, 3)).toEqual({ kind: 'number', value: 10 });
    expect(source.cell('S', 0, 1)).toEqual({ kind: 'unknown' });
  });
});

describe('shared formula children of an uncertain master', () => {
  const master = (text: string) => `<f t="shared" si="0" ref="A1:A2">${text}</f><v>101</v>`;
  const make = (a1: string) =>
    open(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows:
              row(1, [`<c r="A1">${a1}</c>`, c('B1', 1)]) +
              row(2, [
                '<c r="A2"><f t="shared" si="0"/><v>102</v></c>',
                c('B2', 2),
                '<c r="C2"><f>A2+1</f></c>',
              ]),
          },
        ],
      })
    ).snapshot;
  const run = (s: WorkbookSnapshot) => {
    const { source } = proven(s);
    const r = runFormulas(source, source.formulas());
    if (r.status !== 'done') throw new Error(r.cap);
    return { source, results: r.results.get('S')! };
  };
  const value = { kind: 'number', value: 88 } as const;

  test('a master with disagreeing branches makes its children unknown', () => {
    const s = make(wrap(choice(master('B1+100')) + fallback(master('B1+200'))));
    const { source, results } = run(s);
    expect(source.cell('S', 1, 0)).toEqual({ kind: 'unknown' });
    expect([...source.cells('S', { top: 1, bottom: 1, left: 0, right: 0 })][0]!.input).toEqual({
      kind: 'unknown',
    });
    expect(results.has('A2')).toBe(false);
    expect(results.get('C2')).toEqual({
      kind: 'unsupported',
      reason: 'unknown-input',
      subject: 'A2',
    });
    expect(proofLayer(s, 1, [{ sheet: 'S', row: 1, col: 0, value }])).toEqual({
      ok: false,
      refusal: 'ambiguous-formula',
    });
  });

  test('a master with equal branches keeps its children (control)', () => {
    const s = make(wrap(choice(master('B1+100')) + fallback(master('B1+100'))));
    expect(run(s).results.get('C2')).toEqual({ kind: 'number', value: 103 });
    expect(proofLayer(s, 1, [{ sheet: 'S', row: 1, col: 0, value }]).ok).toBe(true);
  });

  test('a master inside report output makes its children outside the report unknown', () => {
    const output = new Map(salesOutput());
    output.set(5, ['<c r="B5"><f t="shared" si="0" ref="B5:F5">10+35</f><v>45</v></c>']);
    const bytes = patch(
      buildPivotWorkbook({ reports: [{ ...SALES, output }] }),
      'sheet2.xml',
      (x) =>
        x.replace(
          '</row><row r="6"',
          '<c r="F5"><f t="shared" si="0"/><v>45</v></c></row><row r="6"'
        )
    );
    const s = open(bytes).snapshot;
    const { source } = proven(s);
    // The stored source reads the child as a formula outside the report (control).
    expect(snapshotCellSource(s)!.cell('Report', 4, 5)).toMatchObject({ kind: 'formula' });
    expect(source.cell('Report', 4, 5)).toEqual({ kind: 'unknown' });
    expect([...source.formulas()].some((p) => p.sheet === 'Report')).toBe(false);
  });
});
