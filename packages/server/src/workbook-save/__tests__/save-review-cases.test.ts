/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Save cases of the result ledger and the save copy (server task 2.4; design section 5; spec
// "Safe save and reopen"), each with a control:
//
// - a failed retry never saves the earlier partial generation as its result;
// - a formula inside an element that `mc:ProcessContent` names (ECMA-376 Part 3, 7.2, 7.3, 9.2)
//   keeps work pending, keeps its worksheet incomplete and flags it on a stale save;
// - a wrapped `x:sheetCalcPr` (`CT_SheetCalcPr`, Part 1, 18.3.1.79) or `x:calcPr` (`CT_CalcPr`,
//   18.2.2) is never duplicated and never reported as complete;
// - a scan that stops at its limit leaves an explicit run;
// - a current text longer than a cell holds keeps the last value that a cell can hold;
// - a publication during a save refuses the save, so one file never mixes two generations;
// - an iterable that throws rejects its run;
// - a sheet name that holds `!` does not hide a refused cell.
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { createResultLedger } from '../../workbook-results/ledger';
import type { ResultLedger } from '../../workbook-results/ledger';
import type { SuppliedResult } from '../../workbook-results/types';
import { snapshotCellSource } from '../../workbook-source/sheet-reader';
import { readStoredPage } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import {
  SESSION,
  calculate,
  edit,
  ledgerOf,
  totals,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import type { CachedResults, OpRejection, SaveCopyStore } from '@xlsx-editor.dev/core/store';
import { openWriter } from '../../workbook-writer/writer';
import { writeWithFallback } from '../cache-write-fallback';
import { saveWorkbookCopy, type SaveCopyResult, type SaveSource } from '../save-copy';

const plain = { kind: 'plain', unattended: false } as const;
const unattended = { kind: 'plain', unattended: true } as const;
const stale = { kind: 'stale-save', unattended: false } as const;
const after = { kind: 'after-calculation', unattended: false } as const;
const explicit = { kind: 'calculate-and-save', unattended: false } as const;
const number = (value: number) => ({ type: 'number', value }) as const;

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const mc = `xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u"`;
/** `inner` inside an element of an ignorable namespace whose content a reader processes. */
const processed = (inner: string) => `<u:keep ${mc} mc:ProcessContent="u:keep">${inner}</u:keep>`;
const B1 = '<c r="B1"><f>A3+1</f><v>1</v></c>';

/** One worksheet `Inputs`: `A1 = 2`, then `extra`. */
const inputs = (extra: string, calcPr?: string, beforeMerges?: string) =>
  buildXlsx({
    ...(calcPr ? { calcPr } : {}),
    sheets: [
      {
        name: 'Inputs',
        rows: row(1, ['<c r="A1"><v>2</v></c>', extra]),
        ...(beforeMerges ? { beforeMerges } : {}),
      },
    ],
  });

const supplied = (col: number, formula: string, result: SuppliedResult['result']) =>
  ({ sheet: 'Inputs', row: 0, col, formula, result }) as SuppliedResult;

function saved(r: SaveCopyResult) {
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r;
}

function part(r: SaveCopyResult, name: string): string {
  const zip = readZip(saved(r).bytes);
  if (!zip.ok) throw new Error(zip.reason);
  return new TextDecoder().decode(zip.entries.get(name) ?? new Uint8Array());
}

const count = (text: string, local: string) =>
  (text.match(new RegExp(`<${local}[\\s/>]`, 'g')) ?? []).length;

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

/** A writer and a ledger with one edit of `Inputs!A3` observed. */
function edited(bytes?: Uint8Array) {
  const w = writerOf(bytes);
  const l = ledgerOf(w);
  edit(w, 'A3', number(4));
  expect(l.observe(w.view()!).ok).toBe(true);
  return { w, l };
}

describe('a failed retry', () => {
  for (const end of ['timeout', 'cancelled', 'worker-lost', 'rejected'] as const)
    test(`a retry that ended ${end} never saves the earlier partial generation`, () => {
      const { w, l } = edited();
      calculate(l, totals(9).slice(0, 1));
      expect(saveWorkbookCopy(w, l, explicit)).toMatchObject({
        ok: false,
        decision: { action: 'calculate' },
      });
      l.request();
      const run = l.begin();
      if (!run.ok) throw new Error(run.code);
      // While the retry runs, the save after it waits.
      expect(saveWorkbookCopy(w, l, after)).toMatchObject({
        ok: false,
        decision: { action: 'calculate', activity: 'calculating' },
      });
      if (end === 'rejected')
        expect(l.stage(run.ticket, [totals(9)[0]!, totals(9)[0]!])).toEqual({
          ok: false,
          code: 'duplicate-result',
        });
      else expect(l.end(run.ticket, end)).toEqual({ ok: true });
      expect(saveWorkbookCopy(w, l, after)).toMatchObject({
        ok: false,
        stage: 'decision',
        decision: {
          action: 'refused',
          reason: 'calculation-failed',
          offers: ['calculate-and-save', 'stale-save'],
        },
      });
      // The explicit stale save still saves the earlier generation, as incomplete.
      expect(saveWorkbookCopy(w, l, stale)).toMatchObject({ ok: true, incomplete: true });
    });

  test('control: a retry that publishes saves all six values', () => {
    const { w, l } = edited();
    calculate(l, totals(9).slice(0, 1));
    calculate(l, totals(9));
    const r = saved(saveWorkbookCopy(w, l, after));
    expect(r).toMatchObject({ caches: 'current', incomplete: false, written: 6 });
    expect(Number(r.results?.runId)).toBe(2);
  });
});

describe('a formula that the source does not give', () => {
  for (const calcPr of [undefined, 'calcOnSave="0"'])
    test(`keeps work pending and its sheet incomplete (${calcPr ?? 'default'})`, () => {
      const { w, l } = edited(inputs(`<c r="B1">${processed('<f>A3+1</f>')}<v>1</v></c>`, calcPr));
      expect(l.saveFacts().pending).toBe(true);
      const kept = saveWorkbookCopy(w, l, calcPr ? plain : stale);
      expect(kept).toMatchObject({ ok: true, caches: 'kept', incomplete: true });
      expect(part(kept, '/xl/worksheets/sheet1.xml')).toContain(
        '<sheetCalcPr fullCalcOnLoad="1"/>'
      );
      const g = calculate(l, []);
      expect(g.complete).toBe(false);
      expect(g.sheets[0]!.complete).toBe(false);
      const r = saved(saveWorkbookCopy(w, l, plain));
      expect(r).toMatchObject({ caches: 'current', incomplete: true, unresolved: { count: null } });
      expect(openWorkbookSnapshot(r.bytes)).toMatchObject({
        ok: true,
        snapshot: { calc: { fullCalcOnLoad: true, calcCompleted: false } },
      });
    });

  test('an additional formula in a wrapper keeps the sheet incomplete', () => {
    const extra = processed('<f>A3+7</f>');
    const { w, l } = edited(inputs(B1.replace('</c>', extra + '</c>')));
    expect(l.saveFacts().pending).toBe(true);
    // The competing formula prevents the reader from proving either source.
    const g = calculate(l, []);
    expect(g.sheets[0]!.complete).toBe(false);
    const copy = saveWorkbookCopy(w, l, stale);
    expect(saved(copy)).toMatchObject({ incomplete: true });
    expect(part(copy, '/xl/worksheets/sheet1.xml')).toContain('<f>A3+7</f>');
  });

  test('a snapshot cannot pair a choice formula with the value of a processed fallback', () => {
    const choice = '<mc:Choice Requires="u"><f>40+2</f><v>42</v></mc:Choice>';
    const fallback = processed('<f>2+3</f><v>5</v>');
    const body = `<mc:AlternateContent ${mc}>${choice}<mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
    const { w, l } = edited(inputs(`<c r="B1">${body}</c>`));
    const s = w.view()!.snapshot!;
    expect(snapshotCellSource(s)!.cell('Inputs', 0, 1)?.kind).not.toBe('formula');
    expect(l.saveFacts().pending).toBe(true);
    const copy = saveWorkbookCopy(w, l, stale);
    expect(saved(copy)).toMatchObject({ incomplete: true });
    for (const result of ['<f>2+3</f><v>5</v>', '<f>40+2</f><v>42</v>'])
      expect(part(copy, '/xl/worksheets/sheet1.xml')).toContain(result);
  });

  test('an unattended plain save asks for a calculation', () => {
    const { w, l } = edited(inputs(`<c r="B1">${processed('<f>A3+1</f>')}<v>1</v></c>`));
    expect(saveWorkbookCopy(w, l, unattended)).toMatchObject({
      ok: false,
      decision: { action: 'calculation-required' },
    });
  });

  test('control: a direct formula with its result is complete', () => {
    const { w, l } = edited(inputs(B1));
    expect(calculate(l, [supplied(1, 'A3+1', { kind: 'number', value: 5 })]).complete).toBe(true);
    expect(saved(saveWorkbookCopy(w, l, plain))).toMatchObject({
      incomplete: false,
      unresolved: { count: 0 },
    });
  });
});

describe('calculation properties that the write cannot update without doubt', () => {
  const sheetFlag = processed('<sheetCalcPr fullCalcOnLoad="1"/>');
  const flagged = 'calcCompleted="0" fullCalcOnLoad="1"';

  test('a blocked result and its previous value identify one uncached cell', () => {
    const w = writerOf(
      inputs('<c r="B1" t="str"><f>REPT("a",A1)</f><v>old</v></c>', flagged, sheetFlag)
    );
    const l = ledgerOf(w);
    const result = (text: string) => supplied(1, 'REPT("a",A1)', { kind: 'string', text });
    calculate(l, [result('aaa')]);
    edit(w, 'A1', number(32768));
    l.observe(w.view()!);
    calculate(l, [result('a'.repeat(32768))]);
    expect(saved(saveWorkbookCopy(w, l, plain))).toMatchObject({
      incomplete: true,
      written: 0,
      previous: 0,
      uncachedCount: 1,
      uncached: [{ sheet: 'Inputs', row: 0, col: 1, reason: 'ambiguous-sheet-flag' }],
    });
  });

  test('a stale save keeps one wrapped worksheet property', () => {
    const { w, l } = edited(inputs(B1, flagged, sheetFlag));
    const r = saveWorkbookCopy(w, l, stale);
    expect(count(part(r, '/xl/worksheets/sheet1.xml'), 'sheetCalcPr')).toBe(1);
    expect(cellOf(r, 0, 1)?.stale).toBe(true);
  });

  test('a current value on that worksheet is not written and never reported complete', () => {
    const { w, l } = edited(inputs(B1, flagged, sheetFlag));
    calculate(l, [supplied(1, 'A3+1', { kind: 'number', value: 5 })]);
    const r = saved(saveWorkbookCopy(w, l, plain));
    expect(r).toMatchObject({
      incomplete: true,
      written: 0,
      uncached: [{ sheet: 'Inputs', row: 0, col: 1, reason: 'ambiguous-sheet-flag' }],
    });
    expect(count(part(r, '/xl/worksheets/sheet1.xml'), 'sheetCalcPr')).toBe(1);
    expect(cellOf(r, 0, 1)?.stale).toBe(true);
  });

  /** `bytes` with its `x:calcPr` wrapped. */
  const wrapCalc = (bytes: Uint8Array) => {
    const zip = readZip(bytes);
    if (!zip.ok) throw new Error(zip.reason);
    const entries = new Map(zip.entries);
    const text = new TextDecoder().decode(entries.get('/xl/workbook.xml')!);
    const next = text.replace(/<calcPr[^>]*>/, (m) => processed(m));
    expect(next).not.toBe(text);
    entries.set('/xl/workbook.xml', new TextEncoder().encode(next));
    return writeZip(entries);
  };

  test('an unchanged workbook with a wrapped calcPr saves its checkpoint as it is', () => {
    const w = writerOf(wrapCalc(inputs(B1, flagged)));
    const l = ledgerOf(w);
    const r = saved(saveWorkbookCopy(w, l, plain));
    expect(r).toMatchObject({ caches: 'none', results: null, incomplete: null, written: 0 });
    expect(r.bytes).toEqual(w.checkpoint()!.bytes);
    expect(count(part(r, '/xl/workbook.xml'), 'calcPr')).toBe(1);
  });

  test('an explicit run on that unchanged workbook is refused: its values have no place', () => {
    const w = writerOf(wrapCalc(inputs(B1, flagged)));
    const l = ledgerOf(w);
    calculate(l, [supplied(1, 'A3+1', { kind: 'number', value: 5 })]);
    for (const request of [plain, after, stale])
      expect(saveWorkbookCopy(w, l, request)).toEqual({
        ok: false,
        stage: 'write',
        code: 'ambiguous-calc-properties',
      });
  });

  test('a live edit refuses a wrapped calcPr before it can duplicate the properties', () => {
    const w = writerOf(wrapCalc(inputs(B1, flagged)));
    const image = w.checkpoint()!;
    expect(() => edit(w, 'A3', number(4))).toThrow('store-refused invalid-part');
    expect(Number(w.revision)).toBe(1);
    expect(w.checkpoint()!.bytes).toEqual(image.bytes);
  });

  test('a restored edit with a wrapped calcPr refuses the cache write', () => {
    const started = openWriter(wrapCalc(inputs(B1, flagged)), 2);
    if (!started.ok) throw new Error(started.refusal);
    const w = started.writer;
    const made = createResultLedger({
      generation: SESSION,
      writerToken: 1,
      view: w.view()!,
      baseline: 1,
    });
    if (!made.ok) throw new Error(made.code);
    const l = made.ledger;
    const image = w.checkpoint()!;
    calculate(l, [supplied(1, 'A3+1', { kind: 'number', value: 1 })]);
    for (const request of [plain, stale])
      expect(saveWorkbookCopy(w, l, request)).toEqual({
        ok: false,
        stage: 'write',
        code: 'ambiguous-calc-properties',
      });
    expect(w.checkpoint()!.bytes).toEqual(image.bytes);
  });

  test('control: a direct worksheet property is updated in place', () => {
    const { w, l } = edited(inputs(B1, flagged, '<sheetCalcPr fullCalcOnLoad="1"/>'));
    calculate(l, [supplied(1, 'A3+1', { kind: 'number', value: 5 })]);
    const r = saved(saveWorkbookCopy(w, l, plain));
    expect(r).toMatchObject({ incomplete: false, written: 1, uncached: [] });
    expect(cellOf(r, 0, 1)).toMatchObject({ stale: false, value: { kind: 'number', value: 5 } });
  });
});

describe('a scan that stops at its limit', () => {
  test('cannot prove that no result is missing: an explicit run stays available', () => {
    const w = writerOf();
    const made = createResultLedger({
      generation: SESSION,
      writerToken: 1,
      view: w.view()!,
      limits: { maxScan: 1 },
    });
    if (!made.ok) throw new Error(made.code);
    const l: ResultLedger = made.ledger;
    edit(w, 'A3', number(4));
    l.observe(w.view()!);
    const g = calculate(l, totals(9).slice(0, 1));
    expect(g).toMatchObject({ scanLimited: true, counts: { missing: 0 } });
    expect(saveWorkbookCopy(w, l, explicit)).toMatchObject({
      ok: false,
      decision: { action: 'calculate' },
    });
    expect(l.request()).toEqual({ ok: true, state: 'queued' });
  });

  test('control: a full scan with every result is settled', () => {
    const { l } = edited();
    calculate(l, totals(9));
    expect(l.request()).toEqual({ ok: true, state: 'current' });
  });
});

describe('a current text longer than a cell holds', () => {
  test('keeps the last value that a cell can hold, as a previous value', () => {
    const w = writerOf(inputs(''));
    const l = ledgerOf(w);
    edit(w, 'A1', number(3));
    edit(w, 'B1', { type: 'formula', text: 'REPT("a",A1)' });
    l.observe(w.view()!);
    const text = (t: string) => supplied(1, 'REPT("a",A1)', { kind: 'string', text: t });
    calculate(l, [text('aaa')]);
    const first = saveWorkbookCopy(w, l, plain);
    expect(cellOf(first, 0, 1)).toMatchObject({ stale: false, value: { value: 'aaa' } });

    edit(w, 'A1', number(32768));
    l.observe(w.view()!);
    calculate(l, [text('a'.repeat(32768))]);
    const long = saved(saveWorkbookCopy(w, l, plain));
    expect(long).toMatchObject({
      incomplete: true,
      written: 1,
      previous: 1,
      uncached: [{ sheet: 'Inputs', row: 0, col: 1, reason: 'text-too-long' }],
    });
    expect(cellOf(long, 0, 1)).toMatchObject({ stale: true, value: { value: 'aaa' } });

    edit(w, 'A1', number(2));
    l.observe(w.view()!);
    const later = saved(saveWorkbookCopy(w, l, stale));
    expect(later).toMatchObject({ previous: 1 });
    expect(cellOf(later, 0, 1)).toMatchObject({ stale: true, value: { value: 'aaa' } });
  });
});

describe('a publication during a save', () => {
  test('refuses the save, and the next save holds one generation', () => {
    const w = writerOf();
    const l = ledgerOf(w);
    calculate(l, totals(5));
    edit(w, 'A3', number(4));
    l.observe(w.view()!);
    calculate(l, totals(9).slice(0, 1));
    const pin = l.savePin()!;
    // A callback publishes run 3 while the save reads the checkpoint.
    const source: SaveSource = {
      view: () => w.view(),
      checkpoint: () => {
        calculate(l, totals(9));
        return w.checkpoint();
      },
    };
    expect(saveWorkbookCopy(source, l, plain)).toEqual({
      ok: false,
      stage: 'pin',
      code: 'republished',
    });
    expect(l.verifySave(pin)).toBe('republished');
    const r = saved(saveWorkbookCopy(w, l, plain));
    expect(r.results?.runId).toBe(l.published()?.identity.runId);
    expect(cellOf(r, 1, 2)).toMatchObject({ stale: false, value: { value: 18 } });
  });

  test('control: a save with no publication keeps the previous values of its generation', () => {
    const w = writerOf();
    const l = ledgerOf(w);
    calculate(l, totals(5));
    edit(w, 'A3', number(4));
    l.observe(w.view()!);
    calculate(l, totals(9).slice(0, 1));
    const r = saved(saveWorkbookCopy(w, l, plain));
    expect(r).toMatchObject({ previous: 5, incomplete: true });
    expect(cellOf(r, 1, 2)).toMatchObject({ stale: true, value: { value: 10 } });
  });
});

describe('an iterable that throws', () => {
  test('rejects its run and keeps the previous generation', () => {
    const { w, l } = edited();
    const before = calculate(l, totals(9).slice(0, 1));
    l.request();
    const run = l.begin();
    if (!run.ok) throw new Error(run.code);
    function* results() {
      yield totals(9)[0]!;
      throw new Error('delivery stopped');
    }
    expect(l.stage(run.ticket, results())).toEqual({ ok: false, code: 'source-failed' });
    expect(l.publish(run.ticket)).toEqual({ ok: false, code: 'run-ended' });
    expect(l.published()).toBe(before);
    expect(l.status().last).toMatchObject({ end: 'rejected' });
    expect(saveWorkbookCopy(w, l, after)).toMatchObject({
      ok: false,
      decision: { action: 'refused', reason: 'calculation-failed' },
    });
  });
});

describe('a sheet name that holds an exclamation mark', () => {
  const opaque = `<c r="B1"><f>A3+1</f><v>1<u:note ${mc}>sentinel</u:note></v></c>`;
  for (const second of [false, true])
    test(`the refused cell is named (${second ? 'with' : 'without'} a sheet "Inputs!B1")`, () => {
      const bytes = buildXlsx({
        sheets: [
          { name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>', opaque]) },
          ...(second ? [{ name: 'Inputs!B1', rows: row(1, ['<c r="A1"><v>7</v></c>']) }] : []),
        ],
      });
      const { w, l } = edited(bytes);
      calculate(l, [supplied(1, 'A3+1', { kind: 'number', value: 5 })]);
      const r = saved(saveWorkbookCopy(w, l, plain));
      expect(r).toMatchObject({
        incomplete: true,
        written: 0,
        refused: [{ sheet: 'Inputs', ref: 'B1', code: 'cell-alternate-content' }],
      });
      expect(part(r, '/xl/worksheets/sheet1.xml')).toContain('sentinel');
    });
});

describe('a refusal subject that names a sheet and a cell', () => {
  /** A store that refuses each write with the next subject, then takes the write. */
  const store = (subjects: string[], seen: CachedResults[]) =>
    ({
      transact(ops: readonly { results?: CachedResults }[]) {
        seen.push((ops[0] as unknown as { results: CachedResults }).results);
        const subject = subjects.shift();
        if (subject === undefined) return { ok: true, revision: 1 };
        const rejection: OpRejection = { code: 'cell-alternate-content', detail: 'x', subject };
        return { ok: false, rejection };
      },
    }) as unknown as SaveCopyStore;
  const cell = { ref: 'B1', formula: { type: 'normal' as const, text: 'A3+1' }, result: null };
  const results: CachedResults = {
    workbookCurrent: true,
    sheets: [
      { sheet: 'Inputs', current: true, cells: [cell] },
      { sheet: 'Inputs!B1', current: true, cells: [] },
    ],
  };

  test('the fallback applies to the sheet and to the cell together', () => {
    const seen: CachedResults[] = [];
    const r = writeWithFallback(store(['Inputs!B1'], seen), results);
    expect(r).toMatchObject({
      ok: true,
      refused: [{ sheet: 'Inputs', ref: 'B1', code: 'cell-alternate-content' }],
      results: {
        workbookCurrent: false,
        sheets: [
          { sheet: 'Inputs', current: false, cells: [] },
          { sheet: 'Inputs!B1', current: false, cells: [] },
        ],
      },
    });
    expect(seen).toHaveLength(2);
  });

  test('control: a plain sheet subject changes only that sheet', () => {
    const seen: CachedResults[] = [];
    const r = writeWithFallback(store(['Inputs'], seen), results);
    expect(r).toMatchObject({
      ok: true,
      refused: [],
      results: {
        workbookCurrent: false,
        sheets: [
          { sheet: 'Inputs', current: false, cells: [cell] },
          { sheet: 'Inputs!B1', current: true },
        ],
      },
    });
  });
});
