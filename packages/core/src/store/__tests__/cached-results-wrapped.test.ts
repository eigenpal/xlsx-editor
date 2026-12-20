// Formulas and calculation properties inside elements that a reader can unwrap or ignore
// (ECMA-376 Part 3, 7.2, 7.3, 7.5 and 9.2 to 9.4), for the stale flag of the live store and the
// cached results write of a save copy (server task 2.4):
// - A cell whose `x:f` (`CT_Cell`, Part 1, 18.3.1.4; `CT_CellFormula`, 18.3.1.40) is inside an
//   element of another namespace counts as a formula cell for the calculation state, so an input
//   edit sets `x:calcPr/@fullCalcOnLoad` (18.2.2) and a save copy cannot report it current.
// - A calculation property (`x:calcPr`, 18.2.2; `x:sheetCalcPr`, 18.3.1.79) is at most once in
//   `CT_Workbook` and `CT_Worksheet` (sml.xsd). One inside such an element has no one place, so a
//   write that would set it is refused and the part stays as it was.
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
import { parseXmlPart } from '../package/tree.ts';
import { attr, child } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { cellHasFormula } from '../workbook/cell-formula.ts';
import {
  cellOrNestedHasFormula,
  partHasFormula,
  propertyPlaces,
  rowHasFormula,
} from '../store/calc.ts';
import { createSaveCopyStore, WorkbookDocumentStore } from '../store/document-store.ts';
import { cachedResultsWrite, type CachedResults } from '../store/cached-results.ts';

const S1 = '/xl/worksheets/sheet1.xml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const DECL = `xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u"`;
/** An ignorable element that a reader unwraps (Part 3, 7.3 and 9.2). */
const unwrap = (body: string) => `<u:keep ${DECL} mc:ProcessContent="u:keep">${body}</u:keep>`;
/** An ignorable element that a reader ignores, with its content (Part 3, 9.2). */
const ignored = (body: string) => `<u:note ${DECL}>${body}</u:note>`;
const alternate = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${body}</mc:Fallback></mc:AlternateContent>`;
const INCOMPLETE = 'fullCalcOnLoad="1" calcCompleted="0"';

function open(wb: FixtureWorkbook | Uint8Array): XlsxPackage {
  const read = readXlsx(wb instanceof Uint8Array ? wb : buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** Inputs: A1 an input, B1 the only formula, inside `wrap`. */
const onlyWrappedFormula = (wrap: (f: string) => string, calcPr?: string, extra = {}) =>
  open({
    calcPr,
    sheets: [
      {
        name: 'Inputs',
        rows: row(1, [c('A1', 2), `<c r="B1">${wrap('<f>A1+1</f>')}<v>3</v></c>`]),
        ...extra,
      },
    ],
  });

/** The workbook of `wb` with its `x:calcPr` put inside `wrap`. */
function withWrappedCalcPr(wb: FixtureWorkbook, wrap: (x: string) => string): XlsxPackage {
  const zip = readZip(buildXlsx(wb));
  if (!zip.ok) throw new Error(zip.reason);
  const entries = new Map(zip.entries);
  const text = new TextDecoder().decode(entries.get('/xl/workbook.xml'));
  entries.set('/xl/workbook.xml', new TextEncoder().encode(text.replace(/<calcPr[^>]*\/>/, wrap)));
  return open(writeZip(entries));
}

const calcPr = (pkg: XlsxPackage) => {
  const el = child(xmlPartOf(pkg, workbookIndex(pkg)!.mainPart)!.root, 'x:calcPr');
  return el ? Object.fromEntries(el.attrs.map((a) => [a.local, a.value])) : null;
};
const write = (pkg: XlsxPackage, r: CachedResults) => {
  const store = createSaveCopyStore(pkg);
  return { store, result: store.transact([cachedResultsWrite(r)]) };
};
const setA1 = {
  op: 'setCellValue',
  sheet: 'Inputs',
  ref: 'A1',
  value: { type: 'number', value: 4 },
} as const;

describe('the formula scan of the calculation state', () => {
  const CASES: readonly (readonly [string, string, boolean, boolean])[] = [
    // [name, cell content, readable formula (cellHasFormula), counted by the scan]
    ['an x:f that mc:ProcessContent unwraps', unwrap('<f>1+1</f>') + '<v>2</v>', false, true],
    ['an x:f in an ignored element', ignored('<f>1+1</f>') + '<v>2</v>', false, true],
    ['an unwrapped element inside a Fallback', alternate(unwrap('<f>1+1</f>')), false, true],
    ['a Fallback inside an unwrapped element', unwrap(alternate('<f>1+1</f>')), false, true],
    ['a Fallback, as before', alternate('<f>1+1</f>'), true, true],
    ['an x:f under x:extLst in a wrapper', unwrap('<extLst><f>1</f></extLst>'), false, false],
    ['a value in a wrapper', unwrap('<v>2</v>'), false, false],
  ];
  for (const [name, inner, readable, counted] of CASES)
    test(`${name}: ${counted ? 'counts' : 'does not count'}`, () => {
      const xml = `<worksheet xmlns="${NS_X}"><sheetData><row r="1"><c r="A1">${inner}</c></row></sheetData></worksheet>`;
      const read = parseXmlPart(S1, xml);
      if (!read.ok) throw new Error(read.reason);
      const rowEl = child(child(read.part.root, 'x:sheetData')!, 'x:row')!;
      const cell = child(rowEl, 'x:c')!;
      expect([
        cellHasFormula(cell),
        cellOrNestedHasFormula(cell),
        rowHasFormula(rowEl),
        partHasFormula(read.part),
      ]).toEqual([readable, counted, counted, counted]);
    });

  test('an input edit marks the workbook stale when its only formula is wrapped', () => {
    const store = new WorkbookDocumentStore(onlyWrappedFormula(unwrap));
    expect(store.transact([setA1])).toMatchObject({ ok: true });
    expect(calcPr(store.package)).toMatchObject({ fullCalcOnLoad: '1' });
  });
});

describe('a save copy with a wrapped formula on a sheet that the write does not name', () => {
  test('cannot record a current workbook', () => {
    const pinned = onlyWrappedFormula(unwrap, INCOMPLETE);
    const { store, result } = write(pinned, { workbookCurrent: true, sheets: [] });
    expect(result).toEqual({
      ok: false,
      rejection: {
        code: 'bad-value',
        detail: 'the workbook is not current: a sheet with formulas is not',
        subject: 'Inputs',
      },
    });
    expect(store.package).toBe(pinned);
  });

  test('records an incomplete workbook', () => {
    const { store, result } = write(onlyWrappedFormula(unwrap, INCOMPLETE), {
      workbookCurrent: false,
      sheets: [{ sheet: 'Inputs', current: false, cells: [] }],
    });
    expect(result.ok).toBe(true);
    expect(calcPr(store.package)).toEqual({ fullCalcOnLoad: '1', calcCompleted: '0' });
  });
});

describe('a wrapped x:sheetCalcPr', () => {
  const pinned = (props: string) =>
    open({
      calcPr: INCOMPLETE,
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, [c('A1', 2), c('B1', 3, { f: 'A1+1' })]),
          beforeMerges: props,
        },
        { name: 'Other', rows: row(1, [c('A1', 1)]) },
      ],
    });
  const b1 = [
    {
      ref: 'B1',
      formula: { type: 'normal' as const, text: 'A1+1' },
      result: { type: 'number' as const, value: 3 },
    },
  ];

  for (const [name, props] of [
    ['unwrapped', unwrap('<sheetCalcPr fullCalcOnLoad="1"/>')],
    ['in a Fallback', alternate('<sheetCalcPr fullCalcOnLoad="1"/>')],
    ['repeated', '<sheetCalcPr fullCalcOnLoad="1"/><sheetCalcPr/>'],
  ] as const)
    for (const current of [true, false])
      test(`${name}: a ${current ? 'current' : 'stale'} sheet is refused, and nothing changes`, () => {
        const pkg = pinned(props);
        const { store, result } = write(pkg, {
          workbookCurrent: current,
          sheets: [{ sheet: 'Inputs', current, cells: b1 }],
        });
        expect(result).toMatchObject({
          ok: false,
          rejection: { code: 'invalid-part', subject: 'Inputs' },
        });
        expect(store.package).toBe(pkg);
      });

  test('a sheet that the write does not name keeps it as it is', () => {
    const pkg = pinned(unwrap('<sheetCalcPr fullCalcOnLoad="1"/>'));
    const { store, result } = write(pkg, {
      workbookCurrent: false,
      sheets: [{ sheet: 'Other', current: true, cells: [] }],
    });
    expect(result.ok).toBe(true);
    expect(store.package.parts.get(S1)).toBe(pkg.parts.get(S1));
  });

  test('the places are read outside x:sheetData only', () => {
    const pkg = pinned(unwrap('<sheetCalcPr fullCalcOnLoad="1"/>'));
    expect(propertyPlaces(xmlPartOf(pkg, S1)!.root, 'sheetCalcPr')).toMatchObject({
      direct: [],
      wrapped: 1,
    });
  });
});

describe('a wrapped x:calcPr', () => {
  const wb: FixtureWorkbook = {
    calcPr: INCOMPLETE,
    sheets: [{ name: 'Inputs', rows: row(1, [c('A1', 2), c('B1', 3, { f: 'A1+1' })]) }],
  };
  const b1 = [
    {
      ref: 'B1',
      formula: { type: 'normal' as const, text: 'A1+1' },
      result: { type: 'number' as const, value: 3 },
    },
  ];

  for (const [name, wrap] of [
    ['unwrapped', unwrap],
    ['in a Fallback', alternate],
  ] as const) {
    for (const current of [true, false])
      test(`${name}: ${current ? 'a complete' : 'an incomplete'} save is refused, and nothing changes`, () => {
        const pkg = withWrappedCalcPr(wb, wrap);
        const { store, result } = write(pkg, {
          workbookCurrent: current,
          sheets: [{ sheet: 'Inputs', current, cells: b1 }],
        });
        expect(result).toEqual({
          ok: false,
          rejection: {
            code: 'invalid-part',
            detail:
              'x:calcPr is inside markup compatibility content or repeated: its flags have no one place',
            subject: '/xl/workbook.xml',
          },
        });
        expect(store.package).toBe(pkg);
      });

    test(`${name}: an input edit that would add a second x:calcPr is refused`, () => {
      const pkg = withWrappedCalcPr({ ...wb, calcPr: 'calcId="1"' }, wrap);
      const store = new WorkbookDocumentStore(pkg);
      expect(store.transact([setA1])).toMatchObject({
        ok: false,
        rejection: { code: 'invalid-part' },
      });
      expect(store.package).toBe(pkg);
    });
  }

  test('a workbook with no formula takes the same edit: it needs no flag', () => {
    const pkg = withWrappedCalcPr(
      { ...wb, sheets: [{ name: 'Inputs', rows: row(1, [c('A1', 2)]) }] },
      unwrap
    );
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact([setA1]).ok).toBe(true);
    expect(
      attr(child(xmlPartOf(store.package, '/xl/workbook.xml')!.root, 'x:calcPr'), 'fullCalcOnLoad')
    ).toBeUndefined();
    expect(readXlsx(saveXlsx(store.package)).ok).toBe(true);
  });
});
