/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The save copy of server task 2.4 (design section 5; validation case 8; spec scenarios
// "Successful save", "Unsupported function on save", "Partial calculation on save" and "Verified
// save"). Each save is reopened: the cached `x:v` (ECMA-376 Part 1, 18.3.1.96) with its cell
// type (`ST_CellType`, 18.18.11), the flags of `x:calcPr` (`CT_CalcPr`, 18.2.2) and
// `x:sheetCalcPr` (`CT_SheetCalcPr`, 18.3.1.79), the formulas, and the parts that the write does
// not touch. Every result is supplied: no evaluator runs.
import { describe, expect, test } from 'bun:test';
import { DEFAULT_ZIP_LIMITS, readZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readStoredPage, type ReadCell } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot, type WorkbookSnapshot } from '../../workbook-source/snapshot';
import type { SuppliedResult } from '../../workbook-results/types';
import {
  calculate,
  edit,
  ledgerOf,
  quantityBook,
  totals,
  undo,
  valuesBook,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import { MAX_SAVE_BYTES, saveWorkbookCopy, type SaveCopyResult } from '../save-copy';

const plain = { kind: 'plain', unattended: false } as const;
const stale = { kind: 'stale-save', unattended: false } as const;
const four = { type: 'number', value: 4 } as const;

/** A writer and a ledger after one accepted edit of an input (revision 2). */
function edited(bytes?: Uint8Array) {
  const w = writerOf(bytes);
  const ledger = ledgerOf(w);
  edit(w, 'A3', four);
  ledger.observe(w.view()!);
  return { w, ledger };
}

function saved(r: SaveCopyResult) {
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r;
}

/** Reopen saved bytes: their snapshot and the stored cells of one row of a sheet. */
function reopen(bytes: Uint8Array) {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw new Error(opened.refusal);
  const snapshot: WorkbookSnapshot = opened.snapshot;
  const cells = (sheet: number, r: number, c0 = 0, c1 = 6): readonly ReadCell[] => {
    const page = readStoredPage(snapshot, null, {
      revision: snapshot.revision,
      generation: 0,
      sheet,
      r0: r,
      c0,
      r1: r,
      c1,
    });
    if (!page.ok) throw new Error(page.refusal);
    return page.page.cells;
  };
  return { snapshot, cells };
}

/** The text of one part of a package. */
function part(bytes: Uint8Array, name: string): string | undefined {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  const item = zip.entries.get(name);
  return item && new TextDecoder().decode(item);
}

const values = (cells: readonly ReadCell[]) => cells.map((c) => c.value);

describe('a current revision', () => {
  test('a complete generation saves typed caches and completed calculation', () => {
    const { w, ledger } = edited();
    const g = calculate(ledger, totals(9));
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'current', revision: 2, incomplete: false, written: 6 });
    expect(r.results).toBe(g.identity);
    const { snapshot, cells } = reopen(r.bytes);
    // An absent `calcCompleted` is true, the schema default: none is added.
    expect(snapshot.calc).toEqual({ fullCalcOnLoad: false, calcCompleted: null });
    expect(snapshot.sheets.map((s) => s.stale)).toEqual([false, false, false]);
    const row0 = cells(1, 0, 1, 6);
    expect(values(row0)).toEqual([
      { kind: 'number', value: 9 },
      { kind: 'number', value: 18 },
      { kind: 'number', value: 49 },
      { kind: 'string', value: 'ab' },
      { kind: 'boolean', value: true },
      { kind: 'error', value: '#DIV/0!' },
    ]);
    // Stored caches, with their formulas, not stale: no evaluation on reopen.
    expect(row0.every((c) => c.formula && c.origin === 'stored' && !c.stale)).toBe(true);
    // The input edit is in the file, and the other settings of `x:calcPr` stay.
    expect(values(cells(0, 2, 0, 0))).toEqual([{ kind: 'number', value: 4 }]);
    expect(part(r.bytes, '/xl/workbook.xml')).toContain('calcId="191029"');
  });

  test('stored incomplete flags become complete only for a complete generation', () => {
    const { w, ledger } = edited(
      quantityBook('calcId="191029" fullCalcOnLoad="1" calcCompleted="0"')
    );
    calculate(ledger, totals(9));
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(reopen(r.bytes).snapshot.calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
    expect(part(r.bytes, '/xl/workbook.xml')).toContain('calcId="191029"');
  });

  test('an unsupported or missing result keeps its prior cache and records incomplete work', () => {
    const { w, ledger } = edited();
    const results = totals(9).slice(0, 5);
    results[1] = {
      ...results[1]!,
      result: { kind: 'unsupported', reason: 'function-not-calculated', subject: 'FOO' },
    };
    calculate(ledger, results);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'current', incomplete: true, written: 4 });
    expect(r.unresolved).toEqual({
      count: 2,
      listed: [
        { sheet: 'Totals', row: 0, col: 2, reason: 'function-not-calculated', subject: 'FOO' },
      ],
    });
    const { snapshot, cells } = reopen(r.bytes);
    expect(snapshot.calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    // B1 is written; C1 keeps 1998 and G1 keeps #DIV/0!: nothing is made up.
    expect(values(cells(1, 0, 1, 6))).toEqual([
      { kind: 'number', value: 9 },
      { kind: 'number', value: 1998 },
      { kind: 'number', value: 49 },
      { kind: 'string', value: 'ab' },
      { kind: 'boolean', value: true },
      { kind: 'error', value: '#DIV/0!' },
    ]);
    // Only the incomplete sheet gets its own flag.
    expect(part(r.bytes, '/xl/worksheets/sheet2.xml')).toContain(
      '<sheetCalcPr fullCalcOnLoad="1"/>'
    );
    expect(part(r.bytes, '/xl/worksheets/sheet1.xml')).not.toContain('sheetCalcPr');
  });

  test('a shared formula child and an escaped sheet name take their caches', () => {
    // `Q_x0031_` is the sheet name `Q1` (`ST_Xstring`, 22.9.2.19). B2 shares the formula of B1.
    const bytes = buildXlsx({
      sheets: [
        { name: 'Inputs', rows: row(1, ['<c r="A1"><v>1</v></c>']) },
        {
          name: 'Q_x0031_',
          rows:
            row(1, [
              '<c r="A1"><v>2</v></c>',
              '<c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f><v>0</v></c>',
            ]) + row(2, ['<c r="A2"><v>3</v></c>', '<c r="B2"><f t="shared" si="0"/><v>0</v></c>']),
        },
      ],
    });
    const w = writerOf(bytes);
    const ledger = ledgerOf(w);
    edit(w, 'A3', four);
    ledger.observe(w.view()!);
    const results: SuppliedResult[] = [
      { sheet: 'Q1', row: 0, col: 1, formula: 'A1*2', result: { kind: 'number', value: 4 } },
      { sheet: 'Q1', row: 1, col: 1, formula: 'A2*2', result: { kind: 'number', value: 6 } },
    ];
    calculate(ledger, results);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ incomplete: false, written: 2 });
    const { cells } = reopen(r.bytes);
    expect(values(cells(1, 1, 1, 1))).toEqual([{ kind: 'number', value: 6 }]);
    expect(part(r.bytes, '/xl/worksheets/sheet2.xml')).toContain('<f t="shared" si="0"/>');
  });
});

describe('a save with no current generation', () => {
  test('an explicit stale save keeps every cache and flags each formula worksheet', () => {
    const { w, ledger } = edited();
    const before = w.checkpoint()!.bytes;
    const r = saved(saveWorkbookCopy(w, ledger, stale));
    expect(r).toMatchObject({ caches: 'kept', results: null, incomplete: true, written: 0 });
    const { snapshot, cells } = reopen(r.bytes);
    expect(snapshot.calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    // The imported cache 999 stays: it is stale, never current.
    expect(cells(1, 0, 1, 1)[0]).toMatchObject({
      value: { kind: 'number', value: 999 },
      stale: true,
    });
    // The formula worksheet gets its flag; the formula-free worksheets do not change.
    expect(part(r.bytes, '/xl/worksheets/sheet2.xml')).toContain(
      '<sheetCalcPr fullCalcOnLoad="1"/>'
    );
    for (const name of ['/xl/worksheets/sheet1.xml', '/xl/worksheets/sheet3.xml'])
      expect(part(r.bytes, name)).toBe(part(before, name));
  });

  test('calcOnSave="0" saves without a run, with the prior caches', () => {
    const { w, ledger } = edited(quantityBook('calcId="191029" calcMode="manual" calcOnSave="0"'));
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'kept', incomplete: true });
    expect(ledger.counters().runs).toBe(0);
    const workbook = part(r.bytes, '/xl/workbook.xml')!;
    expect(workbook).toContain('calcMode="manual"');
    expect(workbook).toContain('calcOnSave="0"');
    expect(reopen(r.bytes).snapshot.calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    expect(part(r.bytes, '/xl/worksheets/sheet2.xml')).toContain(
      '<sheetCalcPr fullCalcOnLoad="1"/>'
    );
    expect(part(r.bytes, '/xl/worksheets/sheet1.xml')).not.toContain('sheetCalcPr');
  });

  test('a decision that writes nothing reads no checkpoint and returns no bytes', () => {
    const { w, ledger } = edited();
    const checkpoints = w.counters().checkpoints;
    expect(saveWorkbookCopy(w, ledger, plain)).toMatchObject({
      ok: false,
      stage: 'decision',
      decision: { action: 'calculation-required', automatic: 'blocked' },
    });
    expect(saveWorkbookCopy(w, ledger, { kind: 'stale-save', unattended: true })).toMatchObject({
      ok: false,
      stage: 'decision',
      decision: { action: 'refused', reason: 'unattended-stale' },
    });
    expect(
      saveWorkbookCopy(w, ledger, { kind: 'calculate-and-save', unattended: false })
    ).toMatchObject({
      ok: false,
      stage: 'decision',
      decision: { action: 'calculate' },
    });
    expect(w.counters().checkpoints).toBe(checkpoints);
    expect(ledger.counters().runs).toBe(0);
  });
});

describe('unchanged and opaque content', () => {
  test('an unchanged round trip saves the checkpoint bytes as they are', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'none', incomplete: null, written: 0, unresolved: null });
    expect(r.bytes).toEqual(w.checkpoint()!.bytes);
    // An edit in a workbook with no formula needs no cache write either.
    const v = writerOf(valuesBook());
    const l = ledgerOf(v);
    edit(v, 'A1', four);
    l.observe(v.view()!);
    expect(saved(saveWorkbookCopy(v, l, plain)).caches).toBe('none');
  });

  test('an unknown part and the calculation chain pass through a cache write unchanged', () => {
    const unknown = new TextEncoder().encode(
      '<?xml version="1.0"?><item xmlns="urn:example:item">kept</item>'
    );
    const chain = new TextEncoder().encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<c r="B1" i="2"/><c r="C1"/></calcChain>'
    );
    const bytes = buildXlsx({
      sheets: [
        { name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>']) },
        { name: 'Totals', rows: row(1, ['<c r="B1"><f>Inputs!A1*2</f><v>999</v></c>']) },
      ],
      extraParts: [
        ['/customXml/item1.xml', 'application/xml', unknown],
        [
          '/xl/calcChain.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml',
          chain,
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain',
        ],
      ],
    });
    const w = writerOf(bytes);
    const ledger = ledgerOf(w);
    edit(w, 'A1', four);
    ledger.observe(w.view()!);
    calculate(ledger, [
      {
        sheet: 'Totals',
        row: 0,
        col: 1,
        formula: 'Inputs!A1*2',
        result: { kind: 'number', value: 8 },
      },
    ]);
    const before = w.checkpoint()!.bytes;
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'current', incomplete: false });
    expect(part(r.bytes, '/customXml/item1.xml')).toBe(part(before, '/customXml/item1.xml'));
    expect(part(r.bytes, '/xl/calcChain.xml')).toBe(part(before, '/xl/calcChain.xml'));
    expect(values(reopen(r.bytes).cells(1, 0, 1, 1))).toEqual([{ kind: 'number', value: 8 }]);
  });

  test('a chartsheet holds no cells: the workbook can still be complete', () => {
    const chart = new TextEncoder().encode(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>'
    );
    const bytes = buildXlsx({
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A1*2</f><v>4</v></c>']),
        },
      ],
      extraParts: [
        [
          '/xl/chartsheets/sheet1.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
          chart,
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet',
        ],
      ],
      extraSheets: '<sheet name="Chart1" sheetId="9" r:id="rIdX1"/>',
    });
    const w = writerOf(bytes);
    const ledger = ledgerOf(w);
    edit(w, 'A1', { type: 'number', value: 3 });
    ledger.observe(w.view()!);
    const g = calculate(ledger, [
      { sheet: 'Inputs', row: 0, col: 1, formula: 'A1*2', result: { kind: 'number', value: 6 } },
    ]);
    expect(g.complete).toBe(true);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'current', incomplete: false, written: 1 });
    expect(reopen(r.bytes).snapshot.calc.fullCalcOnLoad).toBe(false);
  });

  test('a worksheet part with a Strict root keeps the workbook incomplete', () => {
    // The snapshot does not read its cells; the save-copy store of core counts it as a part that
    // can hold formulas, so the workbook cannot be recorded complete.
    const strict = new TextEncoder().encode(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><sheetData>' +
        '<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>'
    );
    const bytes = buildXlsx({
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A1*2</f><v>4</v></c>']),
        },
      ],
      extraParts: [
        [
          '/xl/worksheets/strict1.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
          strict,
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
        ],
      ],
      extraSheets: '<sheet name="Strict" sheetId="9" r:id="rIdX1"/>',
    });
    const w = writerOf(bytes);
    const ledger = ledgerOf(w);
    edit(w, 'A1', { type: 'number', value: 3 });
    ledger.observe(w.view()!);
    const g = calculate(ledger, [
      { sheet: 'Inputs', row: 0, col: 1, formula: 'A1*2', result: { kind: 'number', value: 6 } },
    ]);
    expect(g.complete).toBe(false);
    expect(g.sheets.map((s) => [s.id, s.complete])).toEqual([
      ['Inputs', true],
      ['Strict', false],
    ]);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'current', incomplete: true, written: 1 });
    const { snapshot, cells } = reopen(r.bytes);
    expect(snapshot.calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    expect(values(cells(0, 0, 1, 1))).toEqual([{ kind: 'number', value: 6 }]);
    // The opaque part passes through unchanged.
    expect(part(r.bytes, '/xl/worksheets/strict1.xml')).toBe(
      part(w.checkpoint()!.bytes, '/xl/worksheets/strict1.xml')
    );
  });
});

describe('sizes', () => {
  test('a text longer than a cell holds is not cached; its sheet stays incomplete', () => {
    const { w, ledger } = edited();
    const results = totals(9);
    results[3] = { ...results[3]!, result: { kind: 'string', text: 'x'.repeat(32_768) } };
    calculate(ledger, results);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ incomplete: true, written: 5 });
    expect(r.uncached).toEqual([{ sheet: 'Totals', row: 0, col: 4, reason: 'text-too-long' }]);
    const { snapshot, cells } = reopen(r.bytes);
    expect(snapshot.calc.fullCalcOnLoad).toBe(true);
    expect(cells(1, 0, 4, 4)[0]!.value).toEqual({ kind: 'string', value: 'ab' });
    // The longest text that a cell holds is written.
    const { w: w2, ledger: l2 } = edited();
    const fits = totals(9);
    fits[3] = { ...fits[3]!, result: { kind: 'string', text: 'y'.repeat(32_767) } };
    calculate(l2, fits);
    const r2 = saved(saveWorkbookCopy(w2, l2, plain));
    expect(r2).toMatchObject({ incomplete: false, written: 6, uncached: [] });
  });

  test('an output above the limit returns no bytes, and a limit above 1 GiB is refused', () => {
    const { w, ledger } = edited();
    calculate(ledger);
    expect(saveWorkbookCopy(w, ledger, plain, { maxOutputBytes: 1024 })).toEqual({
      ok: false,
      stage: 'size',
      code: 'too-large',
    });
    for (const maxOutputBytes of [0, MAX_SAVE_BYTES + 1, 1.5])
      expect(saveWorkbookCopy(w, ledger, plain, { maxOutputBytes })).toEqual({
        ok: false,
        stage: 'size',
        code: 'bad-limit',
      });
    // The zip limits of the checkpoint read: a tiny entry budget refuses the read.
    expect(
      saveWorkbookCopy(w, ledger, plain, { zip: { ...DEFAULT_ZIP_LIMITS, maxEntries: 2 } })
    ).toEqual({
      ok: false,
      stage: 'read',
      code: 'unreadable-checkpoint',
    });
  });
});

describe('the pin and the live store', () => {
  test('the live store and its history do not change', () => {
    const { w, ledger } = edited();
    calculate(ledger);
    const view = w.view();
    const before = w.checkpoint()!.bytes;
    const history = w.history();
    saved(saveWorkbookCopy(w, ledger, plain));
    expect(w.view()).toBe(view);
    expect(w.revision).toBe(2 as typeof w.revision);
    expect(w.history()).toEqual(history);
    expect(w.checkpoint()!.bytes).toEqual(before);
  });

  test('a writer at another revision, a pending writer, or a moved lease returns no bytes', () => {
    const { w, ledger } = edited();
    calculate(ledger);
    // The ledger has not observed the next commit.
    const ahead = writerOf();
    edit(ahead, 'A3', four);
    expect(saveWorkbookCopy(ahead, ledger, plain)).toEqual({
      ok: false,
      stage: 'pin',
      code: 'stale-revision',
    });
    // A prepared command that is not durable: no checkpoint.
    const pending = { view: () => w.view(), checkpoint: () => null };
    expect(saveWorkbookCopy(pending, ledger, plain)).toEqual({
      ok: false,
      stage: 'pin',
      code: 'no-checkpoint',
    });
    // The lease moves while the copy is made: the bytes are not returned.
    const moving = {
      view: () => w.view(),
      checkpoint: () => {
        ledger.lease(9, true);
        return w.checkpoint();
      },
    };
    expect(saveWorkbookCopy(moving, ledger, plain)).toEqual({
      ok: false,
      stage: 'pin',
      code: 'wrong-lease',
    });
    ledger.lease(10, false);
    expect(saveWorkbookCopy(w, ledger, plain)).toMatchObject({ ok: false });
  });
});

describe('typed text that no cell names', () => {
  const MARKER = 'synthetic-marker-7f3a';
  const FORMULA = '<c r="B1"><f>A1*2</f><v>0</v></c>';
  /** `A5` holds the first of three shared strings, and no cell names the third. */
  const book = (cells: readonly string[] = []) =>
    buildXlsx({
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, [c('A1', 2), ...cells]) + row(5, [c('A5', 0, { t: 's' })]),
        },
      ],
      strings: ['previous', 'other'],
      rawStrings: ['<si><r><t>unused in the file</t></r></si>'],
    });
  const typed = (value: string) => ({ type: 'string', value }) as const;
  const strings = (bytes: Uint8Array) => part(bytes, '/xl/sharedStrings.xml')!;
  const count = (bytes: Uint8Array) => strings(bytes).match(/<si>/g)!.length;

  /** Text typed over `A5` and undone, text typed twice in `A6`, and an edit of a number. */
  function session(bytes: Uint8Array) {
    const w = writerOf(bytes);
    const ledger = ledgerOf(w);
    edit(w, 'A5', typed(MARKER));
    undo(w);
    edit(w, 'A6', typed(`${MARKER}-again`));
    edit(w, 'A6', typed('final'));
    edit(w, 'A3', four);
    ledger.observe(w.view()!);
    return { w, ledger };
  }

  function check(bytes: Uint8Array) {
    expect(strings(bytes)).not.toContain(MARKER);
    expect(strings(bytes)).toContain('unused in the file');
    expect(strings(bytes)).toContain(`uniqueCount="${count(bytes)}"`);
    const { cells } = reopen(bytes);
    expect(values(cells(0, 4, 0, 0))).toEqual([{ kind: 'string', value: 'previous' }]);
    expect(values(cells(0, 5, 0, 0))).toEqual([{ kind: 'string', value: 'final' }]);
  }

  test('is not in the checkpoint or in a save with no formula', () => {
    const { w, ledger } = session(book());
    check(w.checkpoint()!.bytes);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'none', revision: w.revision });
    check(r.bytes);
    // A save changes nothing in the session: the same revision gives the same file.
    expect(saved(saveWorkbookCopy(w, ledger, plain)).bytes).toEqual(r.bytes);
  });

  test('is not in a save with calculated or kept results', () => {
    const { w, ledger } = session(book([FORMULA]));
    check(saved(saveWorkbookCopy(w, ledger, stale)).bytes);
    calculate(ledger, [
      { sheet: 'Inputs', row: 0, col: 1, formula: 'A1*2', result: { kind: 'number', value: 4 } },
    ]);
    const r = saved(saveWorkbookCopy(w, ledger, plain));
    expect(r).toMatchObject({ caches: 'current', written: 1, revision: w.revision });
    check(r.bytes);
  });

  test('is not in the save of a writer that opens the checkpoint', () => {
    const { w } = session(book());
    const again = writerOf(w.checkpoint()!.bytes);
    edit(again, 'A7', typed(`${MARKER}-later`));
    undo(again);
    edit(again, 'A3', { type: 'number', value: 5 });
    check(again.checkpoint()!.bytes);
  });
});
