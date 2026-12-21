/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// More save cases of the save copy (server task 2.4; design section 5, "Save and recovery"), each
// with a control:
//
// - an explicit run on an unchanged revision of a workbook whose `x:definedNames` sit in a
//   wrapper (ECMA-376 Part 3, 7.3 and 9.2) and that has no `x:calcPr` (`CT_CalcPr`, Part 1,
//   18.2.2) saves its values and flags: core places the new `x:calcPr` after the wrapper;
// - a run that ends without publication while the save makes its image returns no bytes;
// - a sheet that is not a modeled worksheet but can hold formula cells leaves the unresolved
//   count unknown.
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { readXlsx, xmlPartOf } from '@xlsx-editor.dev/core/store';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import type { SuppliedResult } from '../../workbook-results/types';
import {
  calculate,
  edit,
  ledgerOf,
  totals,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import { readStoredPage } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import { calcPropertyAmbiguous } from '../calc-properties';
import { saveWorkbookCopy, type SaveCopyResult, type SaveSource } from '../save-copy';

const unattended = { kind: 'plain', unattended: true } as const;
const after = { kind: 'after-calculation', unattended: false } as const;
const number = (value: number) => ({ type: 'number', value }) as const;

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const mc = `xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u"`;
/** `inner` inside an element of an ignorable namespace whose content a reader processes. */
const processed = (inner: string) => `<u:keep ${mc} mc:ProcessContent="u:keep">${inner}</u:keep>`;
const BOOK = '/xl/workbook.xml';

function saved(r: SaveCopyResult) {
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r;
}

function text(bytes: Uint8Array, name: string): string {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  return new TextDecoder().decode(zip.entries.get(name) ?? new Uint8Array());
}

/** `bytes` with part `name` changed by `change`, which must change it. */
function modify(bytes: Uint8Array, name: string, change: (xml: string) => string): Uint8Array {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  const old = text(bytes, name);
  const next = change(old);
  if (next === old) throw new Error(`no change in ${name}`);
  const entries = new Map(zip.entries);
  entries.set(name, new TextEncoder().encode(next));
  return writeZip(entries);
}

/** The stored cell of a saved copy at row 0 of sheet ordinal `sheet`, column `col`. */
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

const flagsOf = (r: SaveCopyResult) => {
  const opened = openWorkbookSnapshot(saved(r).bytes);
  if (!opened.ok) throw new Error(opened.refusal);
  return opened.snapshot.calc;
};

/** A writer and a ledger with one edit of `Inputs!A3` observed. */
function edited(bytes?: Uint8Array) {
  const w = writerOf(bytes);
  const l = ledgerOf(w);
  edit(w, 'A3', number(4));
  expect(l.observe(w.view()!).ok).toBe(true);
  return { w, l };
}

describe('an explicit run on an unchanged workbook with no x:calcPr', () => {
  const DEFINED =
    '<definedNames><definedName name="Amount">Inputs!$A$1</definedName></definedNames>';
  /** `Inputs!A1 = 3`, `Totals!B1 = Inputs!A1+1` cached as 999, the defined names as `variant`. */
  const book = (variant: 'direct' | 'wrapped') =>
    modify(
      buildXlsx({
        definedNames: DEFINED.slice(14, -15),
        calcPr: 'calcCompleted="0" fullCalcOnLoad="1"',
        sheets: [
          { name: 'Inputs', rows: row(1, ['<c r="A1"><v>3</v></c>']) },
          { name: 'Totals', rows: row(1, ['<c r="B1"><f>Inputs!A1+1</f><v>999</v></c>']) },
        ],
      }),
      BOOK,
      (xml) => {
        const out = xml.replace(/<calcPr[^>]*\/>/, '');
        return variant === 'wrapped' ? out.replace(DEFINED, processed(DEFINED)) : out;
      }
    );
  const b1: SuppliedResult = {
    sheet: 'Totals',
    row: 0,
    col: 1,
    formula: 'Inputs!A1+1',
    result: { kind: 'number', value: 4 },
  };

  for (const variant of ['wrapped', 'direct'] as const) {
    test(`${variant} defined names: the current value saves`, () => {
      const w = writerOf(book(variant));
      const l = ledgerOf(w);
      expect(l.saveFacts().unchanged).toBe(true);
      calculate(l, [b1]);
      const r = saved(saveWorkbookCopy(w, l, after));
      expect(r).toMatchObject({ caches: 'current', incomplete: false, written: 1 });
      expect(cellOf(r, 1, 1)).toMatchObject({ stale: false, value: { kind: 'number', value: 4 } });
      // A current workbook needs no flag: no x:calcPr is added, and its defaults hold.
      const xml = text(r.bytes, BOOK);
      expect(xml).toContain(DEFINED);
      expect(xml).not.toContain('<calcPr');
    });

    test(`${variant} defined names: an unsupported value saves its diagnostic and flags`, () => {
      const w = writerOf(book(variant));
      const l = ledgerOf(w);
      calculate(l, [{ ...b1, result: { kind: 'unsupported', reason: 'function-not-calculated' } }]);
      const r = saved(saveWorkbookCopy(w, l, after));
      expect(r).toMatchObject({
        caches: 'current',
        incomplete: true,
        written: 0,
        unresolved: { count: 1, listed: [{ row: 0, col: 1, reason: 'function-not-calculated' }] },
      });
      expect(flagsOf(r)).toMatchObject({ fullCalcOnLoad: true, calcCompleted: false });
      expect(cellOf(r, 1, 1)).toMatchObject({ value: { kind: 'number', value: 999 } });
      // One new x:calcPr, after the defined names also when they sit in a wrapper.
      const xml = text(r.bytes, BOOK);
      expect(xml).toContain(DEFINED);
      expect(xml.match(/<calcPr[\s/>]/g)?.length).toBe(1);
      expect(xml.indexOf('<calcPr')).toBeGreaterThan(xml.lastIndexOf('</definedNames>'));
    });
  }
});

describe('a run that ends while the save makes its image', () => {
  for (const variant of ['during', 'before', 'control'] as const)
    test(`a retry that ends ${variant}`, () => {
      const { w, l } = edited();
      calculate(l, totals(9).slice(0, 1));
      l.request();
      const run = l.begin();
      if (!run.ok) throw new Error(run.code);
      const stop = () => expect(l.end(run.ticket, 'timeout')).toEqual({ ok: true });
      if (variant === 'before') stop();
      const source: SaveSource = {
        view: () => w.view(),
        checkpoint: () => {
          const image = w.checkpoint();
          if (variant === 'during') stop();
          return image;
        },
      };
      const r = saveWorkbookCopy(source, l, unattended);
      if (variant === 'control') {
        // The run still runs: the save of the partial generation stands.
        expect(r).toMatchObject({ ok: true, caches: 'current', incomplete: true });
        return;
      }
      expect(r).toEqual({
        ok: false,
        stage: 'decision',
        decision: {
          action: 'refused',
          reason: 'calculation-failed',
          lastEnd: 'timeout',
          offers: ['calculate-and-save'],
        },
      });
    });
});

describe('a sheet that is not a modeled worksheet', () => {
  /** A worksheet part in another namespace, which the snapshot does not model. */
  const opaque = (formula: boolean) =>
    new TextEncoder().encode(
      '<worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><sheetData>' +
        `<row r="1"><c r="A1">${formula ? '<f>Inputs!A3+1</f>' : ''}<v>1</v></c></row>` +
        '</sheetData></worksheet>'
    );
  const book = (other: Uint8Array | null) =>
    buildXlsx({
      sheets: [
        { name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A3+1</f></c>']) },
      ],
      ...(other
        ? {
            extraParts: [
              [
                '/xl/worksheets/other.xml',
                'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
                other,
                'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
              ] as const,
            ],
            extraSheets: '<sheet name="Other" sheetId="2" r:id="rIdX1"/>',
          }
        : {}),
    });
  const b1: SuppliedResult = {
    sheet: 'Inputs',
    row: 0,
    col: 1,
    formula: 'A3+1',
    result: { kind: 'number', value: 5 },
  };

  for (const formula of [true, false])
    test(`an opaque sheet ${formula ? 'with' : 'without'} a formula: the count is unknown`, () => {
      const { w, l } = edited(book(opaque(formula)));
      const g = calculate(l, [b1]);
      expect(g.complete).toBe(false);
      expect(g.counts).toMatchObject({ unsupported: 0, missing: 0 });
      const r = saved(saveWorkbookCopy(w, l, after));
      expect(r).toMatchObject({ caches: 'current', incomplete: true, unresolved: { count: null } });
      expect(flagsOf(r)).toMatchObject({ fullCalcOnLoad: true, calcCompleted: false });
    });

  test('control: with no such sheet, the count is known and the workbook is current', () => {
    const { w, l } = edited(book(null));
    expect(calculate(l, [b1]).complete).toBe(true);
    const r = saved(saveWorkbookCopy(w, l, after));
    expect(r).toMatchObject({ incomplete: false, unresolved: { count: 0 } });
  });
});

describe('the place of a new x:sheetCalcPr', () => {
  const root = (wrapData: boolean) => {
    const name = '/xl/worksheets/sheet1.xml';
    let bytes = buildXlsx({
      sheets: [{ name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>']) }],
    });
    if (wrapData)
      bytes = modify(bytes, name, (xml) =>
        xml.replace(/<sheetData>.*<\/sheetData>/s, (data) => processed(data))
      );
    const read = readXlsx(bytes);
    if (!read.ok) throw new Error('unreadable');
    return xmlPartOf(read.pkg, name)!.root;
  };

  test('a worksheet with no direct x:sheetData has no place for it', () => {
    expect(calcPropertyAmbiguous(root(true), 'sheetCalcPr')).toBe(true);
  });

  test('control: right after a direct x:sheetData', () => {
    expect(calcPropertyAmbiguous(root(false), 'sheetCalcPr')).toBe(false);
  });
});
