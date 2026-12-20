/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Later saves of one session (server task 2.4; design sections 4 and 5; spec "Safe save and
// reopen"). An unresolved formula cell keeps the last verified value of the session for the same
// formula (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) as its cached `x:v` (18.3.1.96), never
// the imported cache and never a fabricated one, and it stays stale: its worksheet gets
// `x:sheetCalcPr/@fullCalcOnLoad` (`CT_SheetCalcPr`, 18.3.1.79) and the workbook records
// incomplete calculation in `x:calcPr` (`CT_CalcPr`, 18.2.2). A closed ledger saves nothing
// before any decision. A cell that core refuses keeps its markup, and the save stays incomplete.
import { describe, expect, test } from 'bun:test';
import { readZip } from '@eigenpal/ooxml-core';
import { createSaveCopyStore, readXlsx, type CachedResults } from '@xlsx-editor.dev/core/store';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { readStoredPage } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import type { SuppliedResult } from '../../workbook-results/types';
import {
  calculate,
  edit,
  ledgerOf,
  totals,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import { MAX_WRITE_FALLBACKS, writeWithFallback } from '../cache-write-fallback';
import { saveWorkbookCopy, type SaveCopyResult } from '../save-copy';

const plain = { kind: 'plain', unattended: false } as const;
const stale = { kind: 'stale-save', unattended: false } as const;
const number = (value: number) => ({ type: 'number', value }) as const;

function saved(r: SaveCopyResult) {
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r;
}

/** The stored cell of a saved copy at row 0 of sheet `sheet`, column `col`. */
function cellOf(r: SaveCopyResult, sheet: number, col: number) {
  const opened = openWorkbookSnapshot(saved(r).bytes);
  if (!opened.ok) throw new Error(opened.refusal);
  const s = opened.snapshot;
  const page = readStoredPage(s, null, {
    revision: s.revision,
    generation: 0,
    sheet,
    r0: 0,
    r1: 0,
    c0: col,
    c1: col,
  });
  if (!page.ok) throw new Error(page.refusal);
  return page.page.cells[0];
}

function part(r: SaveCopyResult, name: string): string | undefined {
  const zip = readZip(saved(r).bytes);
  if (!zip.ok) throw new Error(zip.reason);
  const item = zip.entries.get(name);
  return item && new TextDecoder().decode(item);
}

const supplied = (col: number, formula: string, result: SuppliedResult['result']) =>
  ({ sheet: 'Inputs', row: 0, col, formula, result }) as SuppliedResult;
const unsupported = { kind: 'unsupported', reason: 'input-not-calculated' } as const;

/** One worksheet: `A1 = 2`, and the cells of `more` after it. */
const inputs = (...more: string[]) =>
  buildXlsx({ sheets: [{ name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>', ...more]) }] });

describe('a later save keeps the last verified value of an unchanged formula', () => {
  test('an imported formula keeps its verified value, not its imported cache', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    edit(w, 'A3', number(4));
    ledger.observe(w.view()!);
    calculate(ledger, totals(9));
    const first = saveWorkbookCopy(w, ledger, plain);
    expect(cellOf(first, 1, 1)).toMatchObject({
      value: { kind: 'number', value: 9 },
      stale: false,
    });

    edit(w, 'A3', number(5));
    ledger.observe(w.view()!);
    const second = saveWorkbookCopy(w, ledger, stale);
    expect(saved(second)).toMatchObject({ caches: 'kept', incomplete: true, previous: 6 });
    // 9, not the imported 999, and stale.
    expect(cellOf(second, 1, 1)).toMatchObject({
      formula: true,
      value: { kind: 'number', value: 9 },
      stale: true,
    });
    expect(cellOf(second, 1, 4)).toMatchObject({ value: { kind: 'string', value: 'ab' } });
    expect(part(second, '/xl/worksheets/sheet2.xml')).toContain(
      '<sheetCalcPr fullCalcOnLoad="1"/>'
    );
    expect(part(second, '/xl/worksheets/sheet2.xml')).toContain('<f>SUM(Inputs!A1:A3)</f>');

    // A later run that cannot calculate B1: B1 keeps 9; C1 takes its current value 20.
    const later = totals(10);
    later[0] = { ...later[0]!, result: { kind: 'unsupported', reason: 'function-not-calculated' } };
    calculate(ledger, later);
    const third = saveWorkbookCopy(w, ledger, plain);
    expect(saved(third)).toMatchObject({ caches: 'current', incomplete: true, previous: 1 });
    expect(cellOf(third, 1, 1)).toMatchObject({ value: { kind: 'number', value: 9 }, stale: true });
    expect(cellOf(third, 1, 2)).toMatchObject({ value: { kind: 'number', value: 20 } });
    expect(part(third, '/xl/worksheets/sheet2.xml')).toContain('<sheetCalcPr fullCalcOnLoad="1"/>');
  });

  test('a newly added formula with no cache keeps its verified value', () => {
    const w = writerOf(inputs());
    const ledger = ledgerOf(w);
    edit(w, 'B1', { type: 'formula', text: 'A1*4' });
    ledger.observe(w.view()!);
    calculate(ledger, [supplied(1, 'A1*4', { kind: 'number', value: 8 })]);
    const first = saveWorkbookCopy(w, ledger, plain);
    expect(cellOf(first, 0, 1)).toMatchObject({
      value: { kind: 'number', value: 8 },
      stale: false,
    });

    edit(w, 'A1', number(3));
    ledger.observe(w.view()!);
    const second = saveWorkbookCopy(w, ledger, stale);
    expect(cellOf(second, 0, 1)).toMatchObject({
      value: { kind: 'number', value: 8 },
      stale: true,
    });

    calculate(ledger, [supplied(1, 'A1*4', unsupported)]);
    const third = saveWorkbookCopy(w, ledger, plain);
    expect(cellOf(third, 0, 1)).toMatchObject({ value: { kind: 'number', value: 8 }, stale: true });
    expect(saved(third).unresolved).toMatchObject({ count: 1 });
  });

  test('a replaced formula takes no previous value', () => {
    const w = writerOf(inputs('<c r="B1"><f>A1*3</f><v>6</v></c>'));
    const ledger = ledgerOf(w);
    edit(w, 'A1', number(4));
    ledger.observe(w.view()!);
    calculate(ledger, [supplied(1, 'A1*3', { kind: 'number', value: 12 })]);
    edit(w, 'B1', { type: 'formula', text: 'A1*4' });
    ledger.observe(w.view()!);
    const r = saveWorkbookCopy(w, ledger, stale);
    expect(saved(r)).toMatchObject({ previous: 0, written: 0 });
    expect(cellOf(r, 0, 1)).toMatchObject({ formula: true, stale: true, value: { kind: 'none' } });
  });

  test('calcOnSave="0" keeps the verified value and flags the formula worksheet', () => {
    const book = buildXlsx({
      calcPr: 'calcOnSave="0"',
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A1*2</f><v>4</v></c>']),
        },
        { name: 'Notes', rows: row(1, ['<c r="A1" t="str"><v>n</v></c>']) },
      ],
    });
    const w = writerOf(book);
    const ledger = ledgerOf(w);
    edit(w, 'A1', number(5));
    ledger.observe(w.view()!);
    calculate(ledger, [supplied(1, 'A1*2', { kind: 'number', value: 10 })]);
    edit(w, 'A1', number(6));
    ledger.observe(w.view()!);
    const r = saveWorkbookCopy(w, ledger, { kind: 'plain', unattended: true });
    expect(saved(r)).toMatchObject({ caches: 'kept', incomplete: true, previous: 1 });
    expect(cellOf(r, 0, 1)).toMatchObject({ value: { kind: 'number', value: 10 }, stale: true });
    expect(part(r, '/xl/worksheets/sheet1.xml')).toContain('<sheetCalcPr fullCalcOnLoad="1"/>');
    expect(part(r, '/xl/worksheets/sheet2.xml')).not.toContain('sheetCalcPr');
  });
});

describe('a closed ledger', () => {
  test('reports closure before any save decision', () => {
    for (const phase of ['queued', 'published', 'pending'] as const) {
      const w = writerOf();
      const ledger = ledgerOf(w);
      edit(w, 'A3', number(4));
      ledger.observe(w.view()!);
      if (phase === 'queued') ledger.request();
      else if (phase === 'published') calculate(ledger, totals(9));
      ledger.lease(2, false);
      for (const request of [
        plain,
        stale,
        { kind: 'calculate-and-save', unattended: false },
      ] as const)
        expect(saveWorkbookCopy(w, ledger, request)).toEqual({
          ok: false,
          stage: 'pin',
          code: 'closed',
        });
    }
  });
});

describe('a cell that core refuses', () => {
  /** `count` formula cells with value metadata (`@vm`), which core refuses to take a result. */
  function metadataBook(count: number) {
    const cells = ['<c r="A1"><v>2</v></c>'];
    for (let i = 0; i < count; i += 1)
      cells.push(`<c r="${String.fromCharCode(66 + i)}1" vm="1"><f>A1*${i + 2}</f><v>0</v></c>`);
    return buildXlsx({ sheets: [{ name: 'Inputs', rows: row(1, cells) }] });
  }
  const resultsOf = (count: number): CachedResults => ({
    sheets: [
      {
        sheet: 'Inputs',
        current: true,
        cells: Array.from({ length: count }, (_, i) => ({
          ref: `${String.fromCharCode(66 + i)}1`,
          formula: { type: 'normal' as const, text: `A1*${i + 2}` },
          result: { type: 'number' as const, value: 2 * (i + 2) },
        })),
      },
    ],
    workbookCurrent: true,
  });

  test('keeps its markup and cache; its sheet and the workbook become incomplete', () => {
    const pkg = readXlsx(metadataBook(2));
    if (!pkg.ok) throw new Error('unreadable');
    const store = createSaveCopyStore(pkg.pkg);
    const r = writeWithFallback(store, resultsOf(2));
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
    expect(r.refused.map((c) => [c.sheet, c.ref, c.code])).toEqual([
      ['Inputs', 'B1', 'bad-reference'],
      ['Inputs', 'C1', 'bad-reference'],
    ]);
    expect(r.results).toEqual({
      sheets: [{ sheet: 'Inputs', current: false, cells: [] }],
      workbookCurrent: false,
    });
    expect(store.revision).toBe(1);
  });

  test(`ends with the refusal after ${MAX_WRITE_FALLBACKS} fallbacks`, () => {
    const pkg = readXlsx(metadataBook(MAX_WRITE_FALLBACKS + 1));
    if (!pkg.ok) throw new Error('unreadable');
    const store = createSaveCopyStore(pkg.pkg);
    const r = writeWithFallback(store, resultsOf(MAX_WRITE_FALLBACKS + 1));
    expect(r).toMatchObject({ ok: false, rejection: { code: 'bad-reference' } });
    expect(store.revision).toBe(0);
  });

  test('a refusal that names nothing of the write ends the save', () => {
    const pkg = readXlsx(metadataBook(1));
    if (!pkg.ok) throw new Error('unreadable');
    const store = createSaveCopyStore(pkg.pkg);
    const r = writeWithFallback(store, {
      sheets: [{ sheet: 'Gone', current: false, cells: [] }],
      workbookCurrent: false,
    });
    expect(r).toMatchObject({ ok: false });
    expect(store.revision).toBe(0);
  });
});
