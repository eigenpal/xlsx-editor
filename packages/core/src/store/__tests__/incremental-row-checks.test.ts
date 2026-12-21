// The touched part check from a row delta, and the structure check that reuses the verdict of an
// unchanged worksheet (change `workbook-action-performance`, task 2.2). Each case compares the
// incremental answer with the exact one: the walk of every row (`touchedPartViolation` with no
// delta) or a structure check of a freshly read copy of the same workbook. The work probe shows
// which path ran, and that a stable edit does no work in proportion to the rows or the sheets.

import { describe, expect, test } from 'bun:test';
import { c, row, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { open, storeOf } from './structure-helpers.ts';
import { applyHistory } from './history-helpers.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { child } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { touchedPartViolation } from '../store/part-checks.ts';
import { changedParts } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { structureBlocker } from '../structure/structure.ts';
import { sheetMentions } from '../structure/blockers.ts';
import { sheetVerdict } from '../structure/sheet-verdicts.ts';
import { saveXlsx } from '../package-write/save.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { workProbeTestRecorder, type WorkCounter } from '../work-probe.ts';
import type { RowChange, RowDelta, RowDeltaMiss } from '../workbook/row-delta.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const IGNORE_ZZ = { ns: NS.mc, local: 'Ignorable', prefix: 'mc', value: 'zz' };
const probe = workProbeTestRecorder();

/** The counters that `run` adds, by name, for the names given. */
function work<T>(names: readonly WorkCounter[], run: () => T): [T, Record<string, number>] {
  probe.reset();
  const out = run();
  const snap = probe.snapshot();
  return [out, Object.fromEntries(names.map((n) => [n, snap[n]]))];
}

const TOUCHED: readonly WorkCounter[] = [
  'touchedSheetParts',
  'touchedSameRows',
  'touchedRowVisits',
  'touchedChangedRows',
  'touchedDeltaParts',
  'touchedDeltaMisses',
  'touchedDeltaUnproven',
];

/** No delta: the exact walk. */
const walk = (): { readonly miss: RowDeltaMiss } => ({ miss: 'no-record' });

/** A delta from `previous` to `next` only. */
const deltaFor =
  (previous: XmlPart, next: XmlPart, changes: readonly RowChange[]) =>
  (part: XmlPart): RowDelta | { readonly miss: RowDeltaMiss } =>
    part === next
      ? {
          previous,
          previousSheetData: child(previous.root, 'x:sheetData')!,
          sheetData: child(next.root, 'x:sheetData')!,
          changes,
        }
      : { miss: 'no-record' };

/** A sheet of `rows` rows with three numbers each, and two shared strings. */
const grid = (rows: number): FixtureWorkbook => ({
  strings: ['<si><t>a</t></si>', '<si><t>b</t></si>'],
  sheets: [
    {
      name: 'S',
      rows: Array.from({ length: rows }, (_, i) =>
        row(i + 1, [c(`A${i + 1}`, i), c(`B${i + 1}`, i * 2), c(`C${i + 1}`, i * 3)])
      ).join(''),
    },
  ],
});

const sheetPart = (pkg: XlsxPackage) => xmlPartOf(pkg, SHEET)!;
const sheetDataOf = (pkg: XlsxPackage) => child(sheetPart(pkg).root, 'x:sheetData')!;
/** The row element with number `r` of the first sheet; every row of the fixtures has `@r`. */
const rowEl = (pkg: XlsxPackage, r: number) =>
  sheetDataOf(pkg).children.find(
    (n) => n.type === 'element' && n.attrs.some((a) => a.local === 'r' && a.value === String(r))
  ) as Element;

/** The package with the first sheet's `x:sheetData` children replaced. */
function withRows(pkg: XlsxPackage, kids: readonly Node[]): XlsxPackage {
  const part = sheetPart(pkg);
  const sd = sheetDataOf(pkg);
  const root = {
    ...part.root,
    children: part.root.children.map((n) => (n === sd ? { ...sd, children: kids } : n)),
  };
  const xml: XmlPart = { ...part, root };
  return { parts: new Map(pkg.parts).set(SHEET, { kind: 'xml', partName: SHEET, xml }) };
}

/** The package with row `r` replaced by `next`, and the delta of that change. */
function replaced(pkg: XlsxPackage, r: number, next: Element) {
  const before = rowEl(pkg, r);
  const after = withRows(
    pkg,
    sheetDataOf(pkg).children.map((n) => (n === before ? next : n))
  );
  return {
    after,
    deltaOf: deltaFor(sheetPart(pkg), sheetPart(after), [{ row: r, before, after: next }]),
  };
}

/** `el` with attribute `local` set, or removed when `value` is undefined. */
function withAttr(el: Element, local: string, value: string | undefined): Element {
  const attrs = el.attrs.filter((a) => !(a.ns === '' && a.local === local));
  return { ...el, attrs: value === undefined ? attrs : [...attrs, { ns: '', local, value }] };
}

/** `rowEl` with its cell at `i` replaced by `f(cell)`. */
const withCell = (r: Element, i: number, f: (cell: Element) => Element): Element => ({
  ...r,
  children: r.children.map((n, k) => (k === i ? f(n as Element) : n)),
});

/** `cell` with the text of its `x:v` replaced. */
const withValueText = (cell: Element, text: string): Element => ({
  ...cell,
  children: cell.children.map((v) =>
    v.type === 'element' && v.local === 'v'
      ? { ...v, children: [{ ...(v.children[0] as Node & { type: 'text' }), value: text }] }
      : v
  ),
});

/** The verdict of the delta and of the walk, which must be equal, and the delta outcome. */
function compare(
  before: XlsxPackage,
  after: XlsxPackage,
  deltaOf: Parameters<typeof touchedPartViolation>[4],
  history = false
) {
  const parts = changedParts(before, after);
  const [incremental, counts] = work(TOUCHED, () =>
    touchedPartViolation(before, after, parts, history, deltaOf)
  );
  const exact = touchedPartViolation(before, after, parts, history, walk);
  expect(incremental).toBe(exact);
  const outcome = counts.touchedDeltaParts
    ? 'delta'
    : counts.touchedDeltaUnproven
      ? 'unproven'
      : 'miss';
  return { verdict: incremental, outcome, counts };
}

const set = (
  sheet: string,
  ref: string,
  value: Extract<WorkbookOp, { op: 'setCellValue' }>['value']
) => ({ op: 'setCellValue', sheet, ref, value }) as WorkbookOp;

describe('the touched part check takes the changed rows from a proven row delta', () => {
  test('a number, a text, undo and redo walk no row at 500 and 2000 rows', () => {
    const perSize: Record<string, number>[][] = [];
    for (const rows of [500, 2000]) {
      const store = storeOf(grid(rows));
      const middle = rows / 2;
      const steps: (() => unknown)[] = [
        () => store.transact([set('S', `B${middle}`, { type: 'number', value: 7 })]),
        () => store.transact([set('S', `C${middle}`, { type: 'string', value: 'new text' })]),
        () => store.undo(),
        () => store.redo(),
      ];
      const counts: Record<string, number>[] = [];
      for (const step of steps) {
        const before = store.package;
        const [r, n] = work(TOUCHED, step);
        expect(r).toMatchObject({ ok: true });
        counts.push(n);
        // The walk of the same transaction: the same verdict, three visits for each row.
        const parts = changedParts(before, store.package);
        const [exact, walked] = work(TOUCHED, () =>
          touchedPartViolation(before, store.package, parts, false, walk)
        );
        expect(exact).toBeUndefined();
        expect(walked.touchedRowVisits).toBe(3 * rows);
      }
      for (const n of counts)
        expect(n).toEqual({
          touchedSheetParts: 1,
          touchedSameRows: 0,
          touchedRowVisits: 0,
          touchedChangedRows: 1,
          touchedDeltaParts: 1,
          touchedDeltaMisses: 0,
          touchedDeltaUnproven: 0,
        });
      perSize.push(counts);
    }
    // The work does not grow with the rows.
    expect(perSize[0]).toEqual(perSize[1]!);
  });

  test('a refusal in a changed row is the same from the delta and from the walk', () => {
    const pkg = open(grid(20));
    const r5 = rowEl(pkg, 5);
    const cases: [string, Element, string | undefined, 'delta' | 'unproven'][] = [
      [
        'a format index past the cell formats',
        withCell(r5, 1, (cell) => withAttr(cell, 's', '999')),
        `${SHEET}: cell B5: format index 999 is past the cell formats`,
        'delta',
      ],
      [
        'a shared string index past the table',
        withCell(r5, 1, (cell) => withValueText(withAttr(cell, 't', 's'), '50')),
        `${SHEET}: cell B5: shared string index is past the table`,
        'delta',
      ],
      [
        'a character that XML cannot hold',
        withCell(r5, 1, (cell) => withValueText(cell, '1\u0001')),
        `${SHEET}: row 5: a value holds a character that XML cannot hold`,
        'delta',
      ],
      [
        'an undeclared prefix',
        { ...r5, attrs: [...r5.attrs, IGNORE_ZZ] },
        `${SHEET}: row/@mc:Ignorable: the prefix zz is not declared`,
        'delta',
      ],
      ['a valid row', withCell(r5, 1, (cell) => withValueText(cell, '42')), undefined, 'delta'],
      // The sheet index of the result has a problem, so the walk gives the refusal.
      [
        'a cell in the wrong row',
        withCell(r5, 1, (cell) => withAttr(cell, 'r', 'B6')),
        `${SHEET}: row 5: cell B6 is in the wrong row`,
        'unproven',
      ],
      [
        'cells out of order',
        withCell(r5, 2, (cell) => withAttr(cell, 'r', 'A5')),
        `${SHEET}: row 5: cell A5 is out of order`,
        'unproven',
      ],
      [
        'a row number that goes back',
        withAttr(r5, 'r', '3'),
        `${SHEET}: row 3 is out of order`,
        'unproven',
      ],
      // A row without `@r` takes its number from its place; only the walk can tell.
      ['a row without @r', withAttr(r5, 'r', undefined), undefined, 'unproven'],
    ];
    for (const [label, next, verdict, outcome] of cases) {
      const { after, deltaOf } = replaced(pkg, 5, next);
      const r = compare(pkg, after, deltaOf);
      expect({ label, verdict: r.verdict, outcome: r.outcome }).toEqual({
        label,
        verdict,
        outcome,
      });
      if (outcome === 'delta') expect(r.counts.touchedRowVisits).toBe(0);
    }
  });

  test('an inserted row out of order, and a new child that is not a row, refuse as the walk does', () => {
    const pkg = open(grid(10));
    const kids = sheetDataOf(pkg).children;
    // Row 4 inserted after row 8.
    const late = withAttr(rowEl(pkg, 2), 'r', '4');
    const lateRows = withRows(pkg, [...kids.slice(0, 8), late, ...kids.slice(8)]);
    const insertion = deltaFor(sheetPart(pkg), sheetPart(lateRows), [{ row: 4, after: late }]);
    expect(compare(pkg, lateRows, insertion)).toMatchObject({
      verdict: `${SHEET}: row 4 is out of order`,
      outcome: 'unproven',
    });
    // An element that is not a row, listed by a delta as a row.
    const foreign: Element = { ...rowEl(pkg, 2), ns: 'urn:example', local: 'row', kind: 'generic' };
    const withForeign = withRows(pkg, [...kids, foreign]);
    const listed = deltaFor(sheetPart(pkg), sheetPart(withForeign), [{ row: 11, after: foreign }]);
    expect(compare(pkg, withForeign, listed)).toMatchObject({
      verdict: `${SHEET}: a new child of sheetData is not a row element`,
      outcome: 'unproven',
    });
  });

  test('a malformed base row that the edit does not touch refuses nothing on either path', () => {
    const pkg = open({
      sheets: [
        {
          name: 'S',
          rows: [
            row(1, [c('A1', 1)]),
            row(2, [c('A2', 2)]),
            '<row r="x"><c r="A9"><v>9</v></c></row>',
            row(10, [c('A10', 10)]),
          ].join(''),
        },
      ],
    });
    const next = withCell(rowEl(pkg, 2), 0, (cell) => withValueText(cell, '5'));
    const { after, deltaOf } = replaced(pkg, 2, next);
    // The base index has a problem, so the delta proves nothing: the walk runs.
    expect(compare(pkg, after, deltaOf)).toMatchObject({ verdict: undefined, outcome: 'unproven' });
  });

  test('an index that the base already held past its list does not refuse the delta either', () => {
    const pkg = open({
      strings: ['<si><t>a</t></si>'],
      sheets: [
        {
          name: 'S',
          rows: [
            row(1, [c('A1', 1, { s: 99 })]),
            row(2, [c('A2', 7, { t: 's' })]),
            row(3, [c('A3', 3)]),
          ].join(''),
        },
      ],
    });
    // Row 3 now holds the format index and the string index that rows 1 and 2 held.
    const next = withCell(rowEl(pkg, 3), 0, (cell) =>
      withAttr(withValueText(withAttr(cell, 't', 's'), '7'), 's', '99')
    );
    const { after, deltaOf } = replaced(pkg, 3, next);
    expect(compare(pkg, after, deltaOf)).toMatchObject({ verdict: undefined, outcome: 'delta' });
  });

  test('a longer or shorter shared string table moves the bound of a changed row', () => {
    const pkg = open(grid(6));
    const sstName = workbookIndex(pkg)!.sharedStringsPart!;
    const sst = xmlPartOf(pkg, sstName)!;
    const withItems = (base: XlsxPackage, count: number): XlsxPackage => {
      const items = sst.root.children.filter((n) => n.type === 'element');
      const kept = Array.from({ length: count }, (_, i) => items[i % items.length]!);
      const xml: XmlPart = { ...sst, root: { ...sst.root, children: kept } };
      return { parts: new Map(base.parts).set(sstName, { kind: 'xml', partName: sstName, xml }) };
    };
    // Index 2 is past the two items of the base.
    const next = withCell(rowEl(pkg, 4), 1, (cell) => withValueText(withAttr(cell, 't', 's'), '2'));
    const { after, deltaOf } = replaced(pkg, 4, next);
    expect(compare(pkg, after, deltaOf)).toMatchObject({
      verdict: `${SHEET}: cell B4: shared string index is past the table`,
      outcome: 'delta',
    });
    // With a third item, the same row is valid.
    expect(compare(pkg, withItems(after, 3), deltaOf)).toMatchObject({
      verdict: undefined,
      outcome: 'delta',
    });
    // With one item, index 1 is past the table too.
    const one = withCell(rowEl(pkg, 4), 1, (cell) => withValueText(withAttr(cell, 't', 's'), '1'));
    const shorter = replaced(pkg, 4, one);
    expect(compare(pkg, withItems(shorter.after, 1), shorter.deltaOf)).toMatchObject({
      verdict: `${SHEET}: cell B4: shared string index is past the table`,
      outcome: 'delta',
    });
  });

  test('a row that a delta lists as the same element is not a changed row', () => {
    const pkg = open(grid(10));
    const next = withCell(rowEl(pkg, 5), 0, (cell) => withValueText(cell, '8'));
    const { after } = replaced(pkg, 5, next);
    const r2 = rowEl(pkg, 2);
    const deltaOf = deltaFor(sheetPart(pkg), sheetPart(after), [
      { row: 2, before: r2, after: r2 },
      { row: 5, before: rowEl(pkg, 5), after: next },
    ]);
    expect(compare(pkg, after, deltaOf)).toMatchObject({
      verdict: undefined,
      outcome: 'delta',
      counts: { touchedChangedRows: 1, touchedRowVisits: 0 },
    });
  });

  test('a delta that the indexes do not prove falls back to the walk', () => {
    const pkg = open(grid(10));
    const prev = sheetPart(pkg);
    const r5 = rowEl(pkg, 5);
    const next = withCell(r5, 0, (cell) => withValueText(cell, '1\u0001'));
    const { after } = replaced(pkg, 5, next);
    const part = sheetPart(after);
    const refusal = `${SHEET}: row 5: a value holds a character that XML cannot hold`;
    const kids = sheetDataOf(pkg).children;
    const extra = withAttr(rowEl(pkg, 1), 'r', '30');
    const grown = withRows(after, [...sheetDataOf(after).children, extra]);
    const cases: [string, XlsxPackage, Parameters<typeof touchedPartViolation>[4], string][] = [
      ['no record', after, walk, 'miss'],
      ['a delta from another part', after, deltaFor(sheetPart(open(grid(10))), part, []), 'miss'],
      [
        'a stale before',
        after,
        deltaFor(prev, part, [{ row: 5, before: next, after: next }]),
        'unproven',
      ],
      [
        'a wrong row number',
        after,
        deltaFor(prev, part, [{ row: 6, before: rowEl(pkg, 6), after: next }]),
        'unproven',
      ],
      [
        'rows not in order',
        after,
        deltaFor(prev, part, [
          { row: 5, before: r5, after: next },
          { row: 5, before: r5, after: next },
        ]),
        'unproven',
      ],
      ['a change with no row', after, deltaFor(prev, part, [{ row: 5 }]), 'unproven'],
      [
        'an inserted row that the delta leaves out',
        grown,
        deltaFor(prev, sheetPart(grown), [{ row: 5, before: r5, after: next }]),
        'unproven',
      ],
    ];
    for (const [label, result, deltaOf, outcome] of cases) {
      const r = compare(pkg, result, deltaOf);
      expect({ label, verdict: r.verdict, outcome: r.outcome }).toEqual({
        label,
        verdict: refusal,
        outcome,
      });
      expect(r.counts.touchedRowVisits).toBeGreaterThanOrEqual(2 * kids.length);
    }
  });

  test('a child that is not a row, added or replaced by a row that the delta leaves out, falls back', () => {
    const pkg = open(grid(6));
    const kids = sheetDataOf(pkg).children;
    const text = { type: 'text', id: 'nText', value: ' ' } as Node;
    const prev = sheetPart(pkg);
    // A text child the delta does not list: the count of children differs.
    const withText = withRows(pkg, [...kids, text]);
    expect(compare(pkg, withText, deltaFor(prev, sheetPart(withText), []))).toMatchObject({
      verdict: `${SHEET}: a new child of sheetData is not a row element`,
      outcome: 'unproven',
    });
    // A base with a text child, which the result replaces by a row the delta does not list:
    // the count of children is the same, the count of rows is not.
    const base = withRows(pkg, [...kids, text]);
    const one = rowEl(pkg, 1);
    const bad = withCell(
      { ...withAttr(one, 'r', '9'), children: one.children.slice(0, 1) },
      0,
      (cell) => withValueText(withAttr(cell, 'r', 'A9'), '1\u0001')
    );
    const swapped = withRows(base, [...kids, bad]);
    expect(compare(base, swapped, deltaFor(sheetPart(base), sheetPart(swapped), []))).toMatchObject(
      {
        verdict: `${SHEET}: row 9: a value holds a character that XML cannot hold`,
        outcome: 'unproven',
      }
    );
  });

  test('an edit that keeps x:sheetData walks no row, and gives the verdict of the walk', () => {
    const store = storeOf(grid(500));
    const before = store.package;
    const [r, n] = work(TOUCHED, () =>
      store.transact([{ op: 'setColumnWidth', sheet: 'S', first: 2, last: 2, width: 20 }])
    );
    expect(r).toMatchObject({ ok: true });
    expect(n).toMatchObject({ touchedSameRows: 1, touchedRowVisits: 0, touchedChangedRows: 0 });
    expect(sheetDataOf(store.package)).toBe(sheetDataOf(before));
    // A copy of `x:sheetData` with the same children takes the walk, which finds no new row.
    const copy = withRows(store.package, sheetDataOf(store.package).children);
    const parts = changedParts(before, store.package);
    expect(touchedPartViolation(before, copy, parts)).toBeUndefined();
    // A new child of the worksheet root that names an undeclared prefix refuses on both paths.
    const part = sheetPart(store.package);
    const bad = { ...(part.root.children[0] as Element), attrs: [IGNORE_ZZ] };
    const withBad = (pkg: XlsxPackage): XlsxPackage => {
      const p = sheetPart(pkg);
      const root = { ...p.root, children: [bad, ...p.root.children.slice(1)] };
      return {
        parts: new Map(pkg.parts).set(SHEET, { kind: 'xml', partName: SHEET, xml: { ...p, root } }),
      };
    };
    const [same, m] = work(TOUCHED, () =>
      touchedPartViolation(before, withBad(store.package), parts)
    );
    expect(m).toMatchObject({ touchedSameRows: 1, touchedRowVisits: 0 });
    expect(same).toBe(touchedPartViolation(before, withBad(copy), parts));
    expect(same).toContain('the prefix zz is not declared');
  });

  test('two edits of one sheet share one delta; a row insertion, with no delta, walks', () => {
    const store = storeOf(grid(40));
    const [r, n] = work(TOUCHED, () =>
      store.transact([
        set('S', 'B2', { type: 'number', value: 1 }),
        set('S', 'B3', { type: 'number', value: 2 }),
      ])
    );
    expect(r).toMatchObject({ ok: true });
    expect(n).toMatchObject({ touchedDeltaParts: 1, touchedChangedRows: 2, touchedRowVisits: 0 });
    expect(work(TOUCHED, () => store.undo())[1]).toMatchObject({
      touchedDeltaParts: 1,
      touchedChangedRows: 2,
      touchedRowVisits: 0,
    });
    // A structural edit rewrites the part without a delta: the walk runs, with its reason.
    const [inserted, m] = work(TOUCHED, () =>
      store.transact([{ op: 'insertRows', sheet: 'S', start: 5, count: 1 }])
    );
    expect(inserted).toMatchObject({ ok: true });
    expect(m).toMatchObject({ touchedDeltaMisses: 1, touchedDeltaParts: 0 });
    expect(m.touchedRowVisits).toBeGreaterThanOrEqual(3 * 40);
  });

  test('an undo step with a bad row is refused from the delta, and nothing commits', () => {
    const store = storeOf(grid(8));
    const base = store.package;
    const next = withCell(rowEl(base, 3), 0, (cell) => withValueText(cell, '1\u0001'));
    const [r, n] = work(TOUCHED, () =>
      applyHistory(base, [{ op: 'restoreRow', sheet: 'S', row: 3, node: next }])
    );
    expect(r.ok ? null : r.rejection).toEqual({
      code: 'invalid-part',
      detail: `${SHEET}: row 3: a value holds a character that XML cannot hold`,
    });
    expect(n.touchedRowVisits).toBe(0);
    expect(n.touchedDeltaParts).toBe(1);
    expect(store.package).toBe(base);
  });

  test('a refused transaction changes nothing, and the next edit proves its rows from the same base', () => {
    const store = storeOf(grid(50));
    const base = store.package;
    const refused = store.transact([
      set('S', 'B10', { type: 'number', value: 1 }),
      set('S', 'XFE1', { type: 'number', value: 1 }),
    ]);
    expect(refused.ok).toBe(false);
    expect(store.package).toBe(base);
    expect(store.revision).toBe(0);
    const [ok, n] = work(TOUCHED, () =>
      store.transact([set('S', 'B10', { type: 'number', value: 2 })])
    );
    expect(ok).toEqual({ ok: true, revision: 1 });
    expect(n).toMatchObject({ touchedDeltaParts: 1, touchedRowVisits: 0, touchedChangedRows: 1 });
  });
});

const STRUCTURE: readonly WorkCounter[] = [
  'structureChecks',
  'structureSheetVisits',
  'structureSheetReuses',
];

/** Four worksheets of `rows` rows; `extra` adds content to the sheets by name. */
function sheets(rows: number, extra: Record<string, string> = {}): FixtureWorkbook {
  return {
    sheets: ['A', 'B', 'C', 'D'].map((name) => ({
      name,
      rows: Array.from({ length: rows }, (_, i) =>
        row(i + 1, [c(`A${i + 1}`, i), c(`B${i + 1}`, i + 1)])
      ).join(''),
      ...(extra[name] ? { afterMerges: extra[name] } : {}),
    })),
  };
}

/** The workbook saved and read again: new parts, so no verdict can be reused. */
function fresh(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error('reopen failed');
  return read.pkg;
}

/** A conditional format whose rule names the sheet `name`. */
const ruleNaming = (name: string) =>
  `<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1"><formula>${name}!A1&gt;0</formula></cfRule></conditionalFormatting>`;

describe('the structure check reuses the verdict of an unchanged worksheet', () => {
  test('a value edit checks only the edited sheet again, and a fresh read agrees', () => {
    const store = storeOf(sheets(200));
    expect(work(STRUCTURE, () => structureBlocker(store.package, 'A'))).toEqual([
      undefined,
      { structureChecks: 1, structureSheetVisits: 4, structureSheetReuses: 0 },
    ]);
    for (const value of [1, 2, 3]) {
      store.transact([set('A', 'B7', { type: 'number', value })]);
      expect(work(STRUCTURE, () => structureBlocker(store.package, 'A'))).toEqual([
        undefined,
        { structureChecks: 1, structureSheetVisits: 1, structureSheetReuses: 3 },
      ]);
    }
    store.undo();
    expect(work(STRUCTURE, () => structureBlocker(store.package, 'A'))[1]).toEqual({
      structureChecks: 1,
      structureSheetVisits: 1,
      structureSheetReuses: 3,
    });
    expect(work(STRUCTURE, () => structureBlocker(fresh(store.package), 'A'))).toEqual([
      undefined,
      { structureChecks: 1, structureSheetVisits: 4, structureSheetReuses: 0 },
    ]);
  });

  test('a reused refusal keeps the order of the sheets, and equals the refusal of a fresh read', () => {
    const store = storeOf(sheets(20, { B: ruleNaming('A'), C: ruleNaming('A') }));
    const first = structureBlocker(store.package, 'A');
    expect(first).toMatchObject({ code: 'structure-blocked' });
    expect(first!.detail).toContain('/xl/worksheets/sheet2.xml');
    expect(Object.isFrozen(first)).toBe(true);
    store.transact([set('A', 'B2', { type: 'number', value: 5 })]);
    const [again, n] = work(STRUCTURE, () => structureBlocker(store.package, 'A'));
    // Sheet A is checked again, and sheet B, the first refusal in tab order, is reused.
    expect(n).toEqual({ structureChecks: 1, structureSheetVisits: 1, structureSheetReuses: 1 });
    expect(again).toEqual(structureBlocker(fresh(store.package), 'A'));
    // An edit of sheet B checks it again; its rule still refuses.
    store.transact([set('B', 'B2', { type: 'number', value: 5 })]);
    const [third, m] = work(STRUCTURE, () => structureBlocker(store.package, 'A'));
    expect(m).toEqual({ structureChecks: 1, structureSheetVisits: 1, structureSheetReuses: 1 });
    expect(third).toEqual(first);
    // The unknown rule stays in the saved workbook.
    expect(structureBlocker(fresh(store.package), 'A')).toEqual(first);
  });

  test('the sheet index problem of a malformed other sheet is reused, and a fresh read agrees', () => {
    const store = storeOf({
      sheets: [
        { name: 'A', rows: row(1, [c('A1', 1)]) },
        { name: 'B', rows: row(2, [c('A2', 2)]) + row(1, [c('A1', 1)]) },
      ],
    });
    const refusal: OpRejection = { code: 'invalid-sheet', detail: 'B: row-out-of-order at 1' };
    expect(structureBlocker(store.package, 'A')).toEqual(refusal);
    store.transact([set('A', 'A1', { type: 'number', value: 9 })]);
    expect(work(STRUCTURE, () => structureBlocker(store.package, 'A'))).toEqual([
      refusal,
      { structureChecks: 1, structureSheetVisits: 1, structureSheetReuses: 1 },
    ]);
    expect(structureBlocker(fresh(store.package), 'A')).toEqual(refusal);
  });

  test('another edited sheet, a rename, and a changed relationship part check the sheets again', () => {
    const store = storeOf(sheets(20));
    structureBlocker(store.package, 'A');
    // Another edited sheet: other needles, so every sheet is checked.
    expect(work(STRUCTURE, () => structureBlocker(store.package, 'C'))[1]).toEqual({
      structureChecks: 1,
      structureSheetVisits: 4,
      structureSheetReuses: 0,
    });
    // Both verdicts of each part stay.
    expect(work(STRUCTURE, () => structureBlocker(store.package, 'A'))[1]).toMatchObject({
      structureSheetVisits: 0,
      structureSheetReuses: 4,
    });
    // A rename changes the needles.
    store.transact([{ op: 'renameSheet', sheet: 'D', name: 'E' }]);
    expect(work(STRUCTURE, () => structureBlocker(store.package, 'A'))[1]).toMatchObject({
      structureSheetVisits: 4,
      structureSheetReuses: 0,
    });
    // A new relationship part of sheet B, with the same parts otherwise.
    const pkg = store.package;
    structureBlocker(pkg, 'A');
    const relsName = '/xl/worksheets/_rels/sheet2.xml.rels';
    const rels = open({
      sheets: [
        { name: 'S', rows: '', rels: [['rId9', `${NS.r}/hyperlink`, 'https://example.com', true]] },
      ],
    }).parts.get('/xl/worksheets/_rels/sheet1.xml.rels')!;
    const changed: XlsxPackage = {
      parts: new Map(pkg.parts).set(relsName, { ...rels, partName: relsName } as never),
    };
    const [verdict, n] = work(STRUCTURE, () => structureBlocker(changed, 'A'));
    expect(n).toMatchObject({ structureSheetVisits: 1, structureSheetReuses: 3 });
    expect(verdict).toEqual(structureBlocker(fresh(changed), 'A'));
  });

  test('a new relationship of the edited sheet checks it again, with the same sheet part', () => {
    const pkg = open(sheets(5));
    expect(structureBlocker(pkg, 'A')).toBeUndefined();
    // A table relationship of sheet A: the relationship rule of the edited sheet refuses.
    const relsName = '/xl/worksheets/_rels/sheet1.xml.rels';
    const rels = open({
      sheets: [{ name: 'S', rows: '', rels: [['rId9', `${NS.r}/table`, '../tables/table1.xml']] }],
    }).parts.get(relsName)!;
    const changed: XlsxPackage = { parts: new Map(pkg.parts).set(relsName, rels) };
    const [verdict, n] = work(STRUCTURE, () => structureBlocker(changed, 'A'));
    // Sheet A comes first in tab order, so its refusal ends the check.
    expect(n).toMatchObject({ structureSheetVisits: 1, structureSheetReuses: 0 });
    expect(verdict).toMatchObject({ code: 'structure-blocked' });
    expect(verdict).toEqual(structureBlocker(fresh(changed), 'A'));
  });

  test('a changed drawing that another sheet links checks that sheet again', () => {
    const anchor =
      '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:clientData/></xdr:absoluteAnchor>';
    const wb = sheets(5);
    const pkg = open({
      sheets: wb.sheets.map((s) => (s.name === 'B' ? { ...s, drawing: { anchors: anchor } } : s)),
    });
    expect(structureBlocker(pkg, 'A')).toBeUndefined();
    const name = [...pkg.parts.keys()].find((n) => n.includes('/drawings/drawing'))!;
    const part = xmlPartOf(pkg, name)!;
    // The same relationships, and a drawing that now names sheet A.
    const root = {
      ...part.root,
      attrs: [...part.root.attrs, { ns: '', local: 'x', value: 'A!A1' }],
    };
    const changed: XlsxPackage = {
      parts: new Map(pkg.parts).set(name, { kind: 'xml', partName: name, xml: { ...part, root } }),
    };
    // The workbook rule reads linked drawings first, so it refuses before the sheets.
    const verdict = structureBlocker(changed, 'A');
    expect(verdict).toMatchObject({ code: 'structure-blocked' });
    expect(verdict).toEqual(structureBlocker(fresh(changed), 'A'));
    // The verdict of sheet B alone depends on the drawing too.
    const names = ['A', 'B', 'C', 'D'];
    const check = () => ({ needles: sheetMentions('A', names), key: JSON.stringify(['A', names]) });
    const partB = xmlPartOf(pkg, '/xl/worksheets/sheet2.xml')!;
    expect(sheetVerdict(pkg, partB, sheetIndex(partB), 'B', false, check())).toBeUndefined();
    const [again, n] = work(STRUCTURE, () =>
      sheetVerdict(changed, partB, sheetIndex(partB), 'B', false, check())
    );
    expect(n).toMatchObject({ structureSheetVisits: 1, structureSheetReuses: 0 });
    expect(again).toMatchObject({ code: 'structure-blocked' });
    expect(again!.detail).toContain(name);
    expect(
      work(STRUCTURE, () => sheetVerdict(pkg, partB, sheetIndex(partB), 'B', false, check()))[1]
    ).toMatchObject({
      structureSheetVisits: 0,
      structureSheetReuses: 1,
    });
  });

  test('a linked part that is removed and released is a miss, never an absent part', async () => {
    // A drawing of sheet B names sheet A, so the verdict of B refuses a structural edit of A.
    const anchor =
      '<xdr:absoluteAnchor x="A!A1"><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:clientData/></xdr:absoluteAnchor>';
    const names = ['A', 'B'];
    const check = () => ({ needles: sheetMentions('A', names), key: JSON.stringify(['A', names]) });
    const sheetB = '/xl/worksheets/sheet2.xml';
    // In its own scope, so that only the weak reference holds the removed drawing.
    const prepare = () => {
      const pkg = open({
        sheets: [
          { name: 'A', rows: '' },
          { name: 'B', rows: '', drawing: { anchors: anchor } },
        ],
      });
      const name = [...pkg.parts.keys()].find((n) => n.includes('/drawings/drawing'))!;
      const partB = xmlPartOf(pkg, sheetB)!;
      expect(sheetVerdict(pkg, partB, sheetIndex(partB), 'B', false, check())).toMatchObject({
        code: 'structure-blocked',
      });
      // The same sheet part and relationships, and no drawing part: a dangling relationship.
      const parts = new Map(pkg.parts);
      parts.delete(name);
      return { changed: { parts } as XlsxPackage, partB, old: new WeakRef(pkg.parts.get(name)!) };
    };
    const { changed, partB, old } = prepare();
    for (let i = 0; i < 20 && old.deref(); i += 1) {
      await new Promise((resolve) => setTimeout(resolve, 1));
      Bun.gc(true);
    }
    expect(old.deref()).toBeUndefined();
    // The kept verdict read a part that is gone: the check reads the sheet again, as a cold one.
    const coldB = { ...partB };
    const cold = sheetVerdict(changed, coldB, sheetIndex(coldB), 'B', false, check());
    expect(cold).toBeUndefined();
    expect(sheetVerdict(changed, partB, sheetIndex(partB), 'B', false, check())).toEqual(cold);
    const coldPkg: XlsxPackage = {
      parts: new Map(changed.parts).set(sheetB, {
        kind: 'xml',
        partName: sheetB,
        xml: { ...partB },
      }),
    };
    expect(structureBlocker(changed, 'A')).toEqual(structureBlocker(coldPkg, 'A'));
  });

  test('a part keeps four verdicts; a fifth edited sheet checks the oldest one again', () => {
    const pkg = open({
      sheets: ['A', 'B', 'C', 'D', 'E'].map((name) => ({ name, rows: row(1, [c('A1', 1)]) })),
    });
    for (const name of ['A', 'B', 'C', 'D', 'E']) structureBlocker(pkg, name);
    const [verdict, n] = work(STRUCTURE, () => structureBlocker(pkg, 'A'));
    expect(n.structureSheetVisits).toBeGreaterThan(0);
    expect(verdict).toEqual(structureBlocker(fresh(pkg), 'A'));
  });
});
