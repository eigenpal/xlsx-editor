/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// More save cases of the result ledger and the save copy (server task 2.4; design section 5,
// "Save and recovery"), each with a control:
//
// - after a partial publication, a retry that ends without publication aborts every save until an
//   attended caller asks for a stale save; a completed run with unsupported results still saves;
// - the checkpoint image of the save names its snapshot, so the image of another writer at the
//   same revision is refused;
// - a source that commits or closes while it makes the image, or before the bytes return, is
//   refused before the ledger observes the change;
// - a formula in a row that the sheet index does not read (`x:row/@r`, an `xsd:unsignedInt` of
//   `CT_Row`, ECMA-376 Part 1, 18.3.1.73, with leading zeros) is a formula that the source does
//   not give;
// - a new `x:calcPr` (`CT_CalcPr`, 18.2.2) or `x:sheetCalcPr` (`CT_SheetCalcPr`, 18.3.1.79) that a
//   wrapper puts out of the schema order after unwrapping (Part 3, 7.2, 7.3, 9.2) is not written.
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { readXlsx, xmlPartOf } from '@xlsx-editor.dev/core/store';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { decideSave, type SaveFacts } from '../../workbook-results/save-policy';
import type { ResultGeneration, SuppliedResult } from '../../workbook-results/types';
import { unseenFormulaSheets } from '../../workbook-results/unseen-formulas';
import {
  calculate,
  edit,
  ledgerOf,
  totals,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import { calcPropertyAmbiguous } from '../calc-properties';
import { saveWorkbookCopy, type SaveCopyResult, type SaveSource } from '../save-copy';

const plain = { kind: 'plain', unattended: false } as const;
const unattended = { kind: 'plain', unattended: true } as const;
const stale = { kind: 'stale-save', unattended: false } as const;
const staleUnattended = { kind: 'stale-save', unattended: true } as const;
const after = { kind: 'after-calculation', unattended: false } as const;
const afterUnattended = { kind: 'after-calculation', unattended: true } as const;
const explicit = { kind: 'calculate-and-save', unattended: false } as const;
const number = (value: number) => ({ type: 'number', value }) as const;

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const mc = `xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u"`;
/** `inner` inside an element of an ignorable namespace whose content a reader processes. */
const processed = (inner: string) => `<u:keep ${mc} mc:ProcessContent="u:keep">${inner}</u:keep>`;

const BOOK = '/xl/workbook.xml';
const TOTALS = '/xl/worksheets/sheet2.xml';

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

/** The root of the workbook part of `bytes`. */
function bookRoot(bytes: Uint8Array) {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('unreadable');
  return xmlPartOf(read.pkg, BOOK)!.root;
}

/** A writer and a ledger with one edit of `Inputs!A3` observed. */
function edited(bytes?: Uint8Array) {
  const w = writerOf(bytes);
  const l = ledgerOf(w);
  edit(w, 'A3', number(4));
  expect(l.observe(w.view()!).ok).toBe(true);
  return { w, l };
}

/** Two worksheets: `Inputs!A1 = 3`, and `Totals!B1 = Inputs!A1+1` with a cached 999. */
const twoSheets = (definedNames?: string) =>
  buildXlsx({
    ...(definedNames ? { definedNames } : {}),
    calcPr: 'calcCompleted="0" fullCalcOnLoad="1"',
    sheets: [
      { name: 'Inputs', rows: row(1, ['<c r="A1"><v>3</v></c>']) },
      { name: 'Totals', rows: row(1, ['<c r="B1"><f>Inputs!A1+1</f><v>999</v></c>']) },
    ],
  });
const totalsB1 = (value: number): SuppliedResult => ({
  sheet: 'Totals',
  row: 0,
  col: 1,
  formula: 'Inputs!A1+1',
  result: { kind: 'number', value },
});

describe('a failed retry after a partial publication', () => {
  for (const end of ['timeout', 'cancelled', 'worker-lost', 'rejected'] as const)
    test(`a retry that ended ${end} aborts every save but an attended stale save`, () => {
      const { w, l } = edited();
      calculate(l, totals(9).slice(0, 1));
      l.request();
      const run = l.begin();
      if (!run.ok) throw new Error(run.code);
      if (end === 'rejected')
        expect(l.stage(run.ticket, [totals(9)[0]!, totals(9)[0]!])).toMatchObject({ ok: false });
      else expect(l.end(run.ticket, end)).toEqual({ ok: true });
      const image = w.checkpoint()!.bytes;
      const refused = (
        offers: readonly ('calculate-and-save' | 'stale-save')[]
      ): SaveCopyResult => ({
        ok: false,
        stage: 'decision',
        decision: { action: 'refused', reason: 'calculation-failed', lastEnd: end, offers },
      });
      expect(saveWorkbookCopy(w, l, unattended)).toEqual(refused(['calculate-and-save']));
      expect(saveWorkbookCopy(w, l, plain)).toEqual(refused(['calculate-and-save', 'stale-save']));
      expect(saveWorkbookCopy(w, l, afterUnattended)).toEqual(refused(['calculate-and-save']));
      expect(saveWorkbookCopy(w, l, after)).toEqual(refused(['calculate-and-save', 'stale-save']));
      expect(saveWorkbookCopy(w, l, staleUnattended)).toEqual({
        ok: false,
        stage: 'decision',
        decision: { action: 'refused', reason: 'unattended-stale', lastEnd: end, offers: [] },
      });
      expect(saveWorkbookCopy(w, l, explicit)).toMatchObject({
        ok: false,
        decision: { action: 'calculate', activity: 'idle' },
      });
      expect(w.checkpoint()!.bytes).toEqual(image);
      // The explicit choice of an attended caller saves the partial generation, as incomplete.
      const r = saved(saveWorkbookCopy(w, l, stale));
      expect(r).toMatchObject({ caches: 'current', incomplete: true });
      expect(r.unresolved?.count).toBe(5);
      expect(openWorkbookSnapshot(r.bytes)).toMatchObject({
        ok: true,
        snapshot: { calc: { fullCalcOnLoad: true, calcCompleted: false } },
      });
    });

  test('control: a partial publication with no failed retry saves as incomplete', () => {
    const { w, l } = edited();
    calculate(l, totals(9).slice(0, 1));
    expect(saveWorkbookCopy(w, l, unattended)).toMatchObject({
      ok: true,
      caches: 'current',
      incomplete: true,
    });
  });

  test('control: a completed run with an unsupported result saves, also after a failed run', () => {
    const { w, l } = edited();
    const results = totals(9);
    results[2] = {
      ...results[2]!,
      result: { kind: 'unsupported', reason: 'function-not-calculated' },
    };
    const g = calculate(l, results);
    expect(g.counts).toMatchObject({ missing: 0, unsupported: 1 });
    const expected = { ok: true, caches: 'current', incomplete: true, written: 5 };
    expect(saveWorkbookCopy(w, l, unattended)).toMatchObject(expected);
    const facts: SaveFacts = { ...l.saveFacts(), lastEnd: 'timeout' };
    for (const request of [plain, unattended, after, afterUnattended, staleUnattended])
      expect(decideSave(facts, request)).toMatchObject({ action: 'save', caches: 'current' });
  });

  test('control: a policy fake with no counts and no failed run saves', () => {
    const partial = { complete: false } as ResultGeneration;
    const facts = { ...edited().l.saveFacts(), current: partial, pending: false };
    expect(decideSave(facts, unattended)).toMatchObject({ action: 'save', incomplete: true });
  });
});

describe('the checkpoint of the pinned snapshot', () => {
  test('the image names the snapshot of the committed view', () => {
    const { w } = edited();
    const image = w.checkpoint()!;
    expect(image.snapshot).not.toBeNull();
    expect(image.snapshot).toBe(w.view()!.snapshot);
    expect(image.revision).toBe(w.view()!.revision);
  });

  test('an image of another writer at the same revision is refused', () => {
    const { w, l } = edited();
    calculate(l, totals(9));
    const other = writerOf();
    edit(other, 'A3', number(9));
    expect(other.revision).toBe(w.revision);
    const mixed: SaveSource = { view: () => w.view(), checkpoint: () => other.checkpoint() };
    expect(saveWorkbookCopy(mixed, l, plain)).toEqual({
      ok: false,
      stage: 'pin',
      code: 'pin-mismatch',
    });
    expect(saved(saveWorkbookCopy(w, l, plain))).toMatchObject({ caches: 'current', written: 6 });
  });
});

describe('a source that moves during the save', () => {
  for (const move of ['commit', 'dispose'] as const)
    test(`a ${move} while the image is made returns no bytes`, () => {
      const { w, l } = edited();
      calculate(l, totals(9));
      const source: SaveSource = {
        view: () => w.view(),
        checkpoint: () => {
          const image = w.checkpoint();
          if (move === 'dispose') w.dispose();
          else edit(w, 'A3', number(9));
          return image;
        },
      };
      expect(saveWorkbookCopy(source, l, plain)).toEqual({
        ok: false,
        stage: 'pin',
        code: 'stale-revision',
      });
    });

  test('a view that moves after the write returns no bytes', () => {
    const { w, l } = edited();
    calculate(l, totals(9));
    let calls = 0;
    // The third read of the view is the last check, after the bytes are made.
    const source: SaveSource = {
      view: () => (++calls >= 3 ? null : w.view()),
      checkpoint: () => w.checkpoint(),
    };
    expect(saveWorkbookCopy(source, l, plain)).toEqual({
      ok: false,
      stage: 'pin',
      code: 'stale-revision',
    });
    expect(calls).toBe(3);
  });

  test('control: a source that stays saves', () => {
    const { w, l } = edited();
    calculate(l, totals(9));
    const source: SaveSource = { view: () => w.view(), checkpoint: () => w.checkpoint() };
    expect(saved(saveWorkbookCopy(source, l, plain))).toMatchObject({ written: 6 });
  });
});

describe('a formula in a row that the sheet index does not read', () => {
  const padded = (r: string) =>
    modify(twoSheets(), TOTALS, (xml) => xml.replace('<row r="1"', `<row r="${r}"`));

  test('eight digits: the formula is unseen, work stays pending, nothing claims completion', () => {
    const { w, l } = edited(padded('00000001'));
    expect([...unseenFormulaSheets(w.view()!.snapshot!)]).toEqual(['Totals']);
    expect(l.saveFacts().pending).toBe(true);
    expect(saveWorkbookCopy(w, l, unattended)).toMatchObject({
      ok: false,
      decision: { action: 'calculation-required' },
    });
    const g = calculate(l, []);
    expect(g.complete).toBe(false);
    expect(g.sheets.find((s) => s.id === 'Totals')?.complete).toBe(false);
    // Core refuses a write on that worksheet: the save is refused, never complete.
    for (const request of [plain, stale])
      expect(saveWorkbookCopy(w, l, request)).toMatchObject({
        ok: false,
        stage: 'write',
        code: 'invalid-sheet',
      });
  });

  test('control: seven digits are read, and a supplied result completes the workbook', () => {
    const { w, l } = edited(padded('0000001'));
    expect(unseenFormulaSheets(w.view()!.snapshot!).size).toBe(0);
    expect(l.saveFacts().pending).toBe(true);
    expect(calculate(l, [totalsB1(4)]).complete).toBe(true);
    expect(saved(saveWorkbookCopy(w, l, plain))).toMatchObject({ incomplete: false, written: 1 });
  });
});

describe('a new calculation property out of order after unwrapping', () => {
  const DEFINED =
    '<definedNames><definedName name="Amount">Inputs!$A$1</definedName></definedNames>';
  const noCalcPr = (wrap: boolean) =>
    modify(twoSheets(DEFINED.slice(14, -15)), BOOK, (xml) => {
      const out = xml.replace(/<calcPr[^>]*\/>/, '');
      return wrap ? out.replace(DEFINED, processed(DEFINED)) : out;
    });

  test('a workbook whose defined names sit in a wrapper saves no x:calcPr before them', () => {
    const bytes = noCalcPr(true);
    expect(text(bytes, BOOK)).not.toContain('<calcPr');
    const { w, l } = edited(bytes);
    // The edit places x:calcPr after the wrapper. Saving preserves that order.
    expect(calcPropertyAmbiguous(bookRoot(w.checkpoint()!.bytes), 'calcPr')).toBe(false);
    calculate(l, [totalsB1(4)]);
    const xml = text(saved(saveWorkbookCopy(w, l, plain)).bytes, BOOK);
    expect(xml).toContain(DEFINED);
    expect(xml.indexOf('<calcPr')).toBeGreaterThan(xml.indexOf('</definedNames>'));
  });

  test('control: direct defined names take the new x:calcPr after them', () => {
    expect(calcPropertyAmbiguous(bookRoot(noCalcPr(false)), 'calcPr')).toBe(false);
    const { w, l } = edited(noCalcPr(false));
    calculate(l, [totalsB1(4)]);
    const xml = text(saved(saveWorkbookCopy(w, l, plain)).bytes, BOOK);
    expect(xml.indexOf('<calcPr')).toBeGreaterThan(xml.indexOf('</definedNames>'));
  });

  test('a new x:calcPr goes after a wrapper of defined names: not ambiguous', () => {
    expect(calcPropertyAmbiguous(bookRoot(noCalcPr(true)), 'calcPr')).toBe(false);
  });

  test('a wrapper that holds defined names and a later element leaves no place', () => {
    const bytes = modify(noCalcPr(true), BOOK, (xml) =>
      xml.replace('</definedNames>', '</definedNames><oleSize ref="A1:B2"/>')
    );
    expect(calcPropertyAmbiguous(bookRoot(bytes), 'calcPr')).toBe(true);
  });

  const sheetRoot = (afterData: string) => {
    const bytes = buildXlsx({
      sheets: [
        { name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>']), beforeMerges: afterData },
      ],
    });
    const read = readXlsx(bytes);
    if (!read.ok) throw new Error('unreadable');
    return xmlPartOf(read.pkg, '/xl/worksheets/sheet1.xml')!.root;
  };

  test('a worksheet with an earlier element in a wrapper after x:sheetData is ambiguous', () => {
    const root = sheetRoot(processed('<cols><col min="1" max="1" width="9"/></cols>'));
    expect(calcPropertyAmbiguous(root, 'sheetCalcPr')).toBe(true);
  });

  test('control: a later element in that wrapper, or none, is not ambiguous', () => {
    expect(
      calcPropertyAmbiguous(sheetRoot(processed('<sheetProtection sheet="1"/>')), 'sheetCalcPr')
    ).toBe(false);
    expect(calcPropertyAmbiguous(sheetRoot(''), 'sheetCalcPr')).toBe(false);
  });
});
