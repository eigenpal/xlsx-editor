// The sheet list and the property order of the cached results write (server task 2.4) and of
// the stale flag of the live store:
// - A current workbook (`x:calcPr`, ECMA-376 Part 1, 18.2.2) needs a clear sheet list: one
//   direct `x:sheets` (18.2.20) with direct `x:sheet` children (18.2.19) that each name a part.
//   A list or an entry inside an element that a reader can unwrap (Part 3, 7.3, 7.5 and 9.2)
//   hides a sheet from the workbook index, so the write cannot record completion. Every sheet
//   relationship of the workbook whose part can hold a formula must name a current named sheet.
// - A new `x:calcPr` goes after every element that comes before it in `CT_Workbook`
//   (18.2.27), also one inside such an element; a property with no certain place in its
//   sequence (`CT_Workbook`, `CT_Worksheet` 18.3.1.99) refuses the transaction.
// Each workbook is a small synthetic fixture; each result is supplied by the test.

import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import {
  buildXlsx,
  c,
  NS_X,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { Element } from '../package/tree.ts';
import { saveXlsx } from '../package-write/save.ts';
import {
  BEFORE_SHEET_CALC_PR,
  BEFORE_WORKBOOK_CALC_PR,
  propertyOutOfOrder,
} from '../store/calc.ts';
import { createSaveCopyStore, WorkbookDocumentStore } from '../store/document-store.ts';
import { cachedResultsWrite, type CachedResults } from '../store/cached-results.ts';

const BOOK = '/xl/workbook.xml';
const S1 = '/xl/worksheets/sheet1.xml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const DECL = `xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u"`;
const unwrap = (body: string) => `<u:keep ${DECL} mc:ProcessContent="u:keep">${body}</u:keep>`;
const fallback = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${body}</mc:Fallback></mc:AlternateContent>`;
const INCOMPLETE = 'fullCalcOnLoad="1" calcCompleted="0"';
const WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const WORKSHEET_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';

/** Inputs holds a value; Totals holds the only formula, with an old cached value. */
const TWO: FixtureWorkbook = {
  calcPr: INCOMPLETE,
  sheets: [
    { name: 'Inputs', rows: row(1, [c('A1', 3)]) },
    { name: 'Totals', rows: row(1, [c('B1', 999, { f: 'Inputs!A1+1' })]) },
  ],
};

/** The package of `wb` with `change` applied to the text of its workbook part. */
function withBook(wb: FixtureWorkbook, change: (xml: string) => string): XlsxPackage {
  const zip = readZip(buildXlsx(wb));
  if (!zip.ok) throw new Error(zip.reason);
  const entries = new Map(zip.entries);
  const old = new TextDecoder().decode(entries.get('/xl/workbook.xml'));
  const next = change(old);
  if (next === old) throw new Error('the change did not apply');
  entries.set('/xl/workbook.xml', new TextEncoder().encode(next));
  const read = readXlsx(writeZip(entries));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const write = (pkg: XlsxPackage, r: CachedResults) => {
  const store = createSaveCopyStore(pkg);
  return { store, result: store.transact([cachedResultsWrite(r)]) };
};
const complete = (sheets: CachedResults['sheets'] = []): CachedResults => ({
  workbookCurrent: true,
  sheets,
});
const TOTALS_CURRENT = [
  {
    sheet: 'Totals',
    current: true,
    cells: [
      {
        ref: 'B1',
        formula: { type: 'normal' as const, text: 'Inputs!A1+1' },
        result: { type: 'number' as const, value: 4 },
      },
    ],
  },
];
const UNCLEAR = {
  code: 'bad-value' as const,
  detail:
    'the workbook is not current: its sheet list is inside markup compatibility content, repeated, or names a sheet with no part',
  subject: BOOK,
};

describe('a current workbook needs a clear sheet list', () => {
  test('control: a direct formula sheet that the write leaves out is refused', () => {
    const pkg = open(TWO);
    const { store, result } = write(pkg, complete());
    expect(result).toMatchObject({
      ok: false,
      rejection: { code: 'bad-value', subject: 'Totals' },
    });
    expect(store.package).toBe(pkg);
  });

  test('control: every formula sheet named and current records completion', () => {
    const { result } = write(open(TWO), complete(TOTALS_CURRENT));
    expect(result).toEqual({ ok: true, revision: 1 });
  });

  const totals = /<sheet name="Totals"[^>]*\/>/;
  const CASES: readonly (readonly [string, (xml: string) => string])[] = [
    ['an x:sheet that mc:ProcessContent unwraps', (x) => x.replace(totals, unwrap)],
    ['an x:sheet in a Fallback', (x) => x.replace(totals, fallback)],
    [
      'an x:sheets that mc:ProcessContent unwraps',
      (x) => x.replace(/<sheets>.*?<\/sheets>/, unwrap),
    ],
    ['an x:sheets in a Fallback', (x) => x.replace(/<sheets>.*?<\/sheets>/, fallback)],
    [
      'a second x:sheets',
      (x) =>
        x.replace(
          /<sheets>(.*?)(<sheet name="Totals"[^>]*\/>)<\/sheets>/,
          '<sheets>$1</sheets><sheets>$2</sheets>'
        ),
    ],
    [
      'an x:sheet with no r:id',
      (x) => x.replace(/(<sheet name="Totals"[^>]*?) r:id="[^"]*"/, '$1'),
    ],
    [
      'an x:sheet whose r:id names no part',
      (x) => x.replace(/(<sheet name="Totals"[^>]*?r:id=")[^"]*"/, '$1rIdNone"'),
    ],
  ];
  for (const [name, change] of CASES) {
    test(`${name}: no completion, and nothing changes`, () => {
      const pkg = withBook(TWO, change);
      for (const r of [
        complete(),
        complete(TOTALS_CURRENT.map((s) => ({ ...s, sheet: 'Inputs', cells: [] }))),
      ]) {
        const { store, result } = write(pkg, r);
        expect(result.ok).toBe(false);
        expect(store.package).toBe(pkg);
      }
      expect(write(pkg, complete()).result).toEqual({ ok: false, rejection: UNCLEAR });
    });

    test(`${name}: an incomplete write still records the incomplete state`, () => {
      const { store, result } = write(withBook(TWO, change), {
        workbookCurrent: false,
        sheets: [],
      });
      expect(result.ok).toBe(true);
      const calcPr = (xmlPartOf(store.package, BOOK)!.root.children as Element[]).find(
        (n) => n.type === 'element' && n.local === 'calcPr'
      );
      expect(Object.fromEntries(calcPr!.attrs.map((a) => [a.local, a.value]))).toEqual({
        fullCalcOnLoad: '1',
        calcCompleted: '0',
      });
    });
  }

  test('a worksheet relationship that no x:sheet names keeps a part with formulas incomplete', () => {
    const orphan = (f: string) =>
      new TextEncoder().encode(
        `<worksheet xmlns="${NS_X}"><sheetData><row r="1"><c r="A1">${f}</c></row></sheetData></worksheet>`
      );
    const wb = (f: string): FixtureWorkbook => ({
      calcPr: INCOMPLETE,
      sheets: [{ name: 'Inputs', rows: row(1, [c('A1', 3)]) }],
      extraParts: [['xl/worksheets/hidden.xml', WORKSHEET_TYPE, orphan(f), WORKSHEET_REL]],
    });
    expect(write(open(wb('<f>1+1</f><v>2</v>')), complete()).result).toEqual({
      ok: false,
      rejection: {
        code: 'bad-value',
        detail:
          'the workbook is not current: a sheet part with formulas is not a current named sheet',
        subject: '/xl/worksheets/hidden.xml',
      },
    });
    // Control: the same part with a value only holds no formula.
    expect(write(open(wb('<v>2</v>')), complete()).result).toEqual({ ok: true, revision: 1 });
  });
});

describe('the place of a new x:calcPr', () => {
  const defined =
    '<definedNames><definedName name="Amount">Inputs!$A$1</definedName></definedNames>';
  /** TWO with no `x:calcPr` and `holder(definedNames)` where it was. */
  const noCalcPr = (holder: (x: string) => string, extra = '') =>
    withBook(TWO, (x) => x.replace(/<calcPr[^>]*\/>/, holder(defined) + extra));
  const order = (pkg: XlsxPackage) =>
    propertyOutOfOrder(xmlPartOf(pkg, BOOK)!.root, 'calcPr', BEFORE_WORKBOOK_CALC_PR);
  const localsOf = (pkg: XlsxPackage) =>
    (xmlPartOf(pkg, BOOK)!.root.children as Element[]).flatMap((n) =>
      n.type === 'element' ? [n.local] : []
    );

  test('an incomplete write puts it after a wrapped x:definedNames', () => {
    const { store, result } = write(noCalcPr(unwrap), { workbookCurrent: false, sheets: [] });
    expect(result.ok).toBe(true);
    expect(localsOf(store.package).slice(-2)).toEqual(['keep', 'calcPr']);
    expect(order(store.package)).toBe(false);
    expect(readXlsx(saveXlsx(store.package)).ok).toBe(true);
  });

  test('control: a direct x:definedNames', () => {
    const { store } = write(
      noCalcPr((x) => x),
      { workbookCurrent: false, sheets: [] }
    );
    expect(localsOf(store.package).slice(-2)).toEqual(['definedNames', 'calcPr']);
  });

  test('a live input edit puts the stale flag after a wrapped x:definedNames', () => {
    const store = new WorkbookDocumentStore(noCalcPr(unwrap));
    expect(
      store.transact([
        { op: 'setCellValue', sheet: 'Inputs', ref: 'A1', value: { type: 'number', value: 4 } },
      ]).ok
    ).toBe(true);
    expect(localsOf(store.package).slice(-2)).toEqual(['keep', 'calcPr']);
    expect(order(store.package)).toBe(false);
  });

  test('the undo of a structural edit puts the kept stale flag after a wrapped x:definedNames', () => {
    // `restoreParts` puts back the workbook part from before the added sheet, which has no flag,
    // and sets the flag again with the same helper. (A rename is refused here: the wrapped
    // defined name refers to the sheet.)
    const store = new WorkbookDocumentStore(noCalcPr(unwrap));
    expect(store.transact([{ op: 'addSheet', name: 'Extra', index: 2 }])).toMatchObject({
      ok: true,
    });
    expect(localsOf(store.package)).not.toContain('calcPr');
    expect(
      store.transact([
        { op: 'setCellValue', sheet: 'Inputs', ref: 'A1', value: { type: 'number', value: 4 } },
      ]).ok
    ).toBe(true);
    expect(store.undo().ok).toBe(true);
    expect(store.undo().ok).toBe(true);
    expect(localsOf(store.package).slice(-2)).toEqual(['keep', 'calcPr']);
    expect(order(store.package)).toBe(false);
  });

  test('a holder of an earlier and a later element gives no certain place: refused', () => {
    // `x:pivotCaches` comes after `x:calcPr` (`CT_Workbook`), `x:definedNames` before it.
    const mixed = (x: string) => unwrap(x + '<pivotCaches/>');
    const pkg = noCalcPr(mixed);
    const { store, result } = write(pkg, { workbookCurrent: false, sheets: [] });
    expect(result).toMatchObject({ ok: false, rejection: { code: 'invalid-part' } });
    expect(store.package).toBe(pkg);
    const live = new WorkbookDocumentStore(pkg);
    expect(
      live.transact([
        { op: 'setCellValue', sheet: 'Inputs', ref: 'A1', value: { type: 'number', value: 4 } },
      ])
    ).toMatchObject({ ok: false, rejection: { code: 'invalid-part' } });
    expect(live.package).toBe(pkg);
  });

  test('a holder of a later element before an earlier one gives no certain place: refused', () => {
    const pkg = withBook(TWO, (x) =>
      x.replace(/<calcPr[^>]*\/>/, '').replace('<sheets>', unwrap('<extLst/>') + '<sheets>')
    );
    const { store, result } = write(pkg, { workbookCurrent: false, sheets: [] });
    expect(result).toMatchObject({ ok: false, rejection: { code: 'invalid-part' } });
    expect(store.package).toBe(pkg);
  });

  test('a holder of a later element only stays after the new x:calcPr', () => {
    const { store, result } = write(
      noCalcPr((x) => x, unwrap('<extLst/>')),
      {
        workbookCurrent: false,
        sheets: [],
      }
    );
    expect(result.ok).toBe(true);
    expect(localsOf(store.package).slice(-3)).toEqual(['definedNames', 'calcPr', 'keep']);
  });

  test('a part that was out of order before does not refuse an edit that adds no disorder', () => {
    const pkg = withBook(TWO, (x) => x.replace(/(<calcPr[^>]*\/>)/, '$1' + unwrap(defined)));
    expect(order(pkg)).toBe(true);
    const live = new WorkbookDocumentStore(pkg);
    expect(
      live.transact([
        { op: 'setCellValue', sheet: 'Inputs', ref: 'A1', value: { type: 'number', value: 4 } },
      ]).ok
    ).toBe(true);
  });

  test('a new x:sheetCalcPr before a wrapped earlier element is refused', () => {
    // `x:cols` comes before `x:sheetCalcPr` (`CT_Worksheet`); here a holder puts it after.
    const pkg = open({
      ...TWO,
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, [c('A1', 3), c('B1', 4, { f: 'A1+1' })]),
          beforeMerges: unwrap('<cols><col min="1" max="1" width="9"/></cols>'),
        },
      ],
    });
    const { store, result } = write(pkg, {
      workbookCurrent: false,
      sheets: [{ sheet: 'Inputs', current: false, cells: [] }],
    });
    expect(result).toMatchObject({ ok: false, rejection: { code: 'invalid-part' } });
    expect(store.package).toBe(pkg);
    expect(propertyOutOfOrder(xmlPartOf(pkg, S1)!.root, 'sheetCalcPr', BEFORE_SHEET_CALC_PR)).toBe(
      false
    );
  });
});
