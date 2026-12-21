// References and names inside Markup Compatibility content (change `workbook-table-editing`,
// task 2.1), with the checks of this build. `mc:AlternateContent` (ECMA-376 Part 3, 7.5) can
// wrap a defined name (`x:definedName`, Part 1, 18.2.5), conditional formatting (18.3.1.10), a
// data validation (18.3.1.32) or a hyperlink (18.3.1.47) in each branch, and an element of an
// ignorable namespace with `mc:ProcessContent` (7.3) can hold one. A consumer can read any
// branch, so a table edit that would change what a wrapped formula names is refused, and a
// wrapped defined name takes its name. A wrapper that names nothing of the table refuses nothing.

import { describe, expect, test } from 'bun:test';
import { c, row, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { TABLE_REL, fruitWorkbook, open, tablesOn } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const OPT = 'urn:example:optional';
/** The forms of a wrapper: both branches, one branch, and an `mc:ProcessContent` element. */
const WRAPS: Readonly<Record<string, (x: string) => string>> = {
  plain: (x) => x,
  'both branches': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="${OPT}"><mc:Choice Requires="fo">${x}</mc:Choice><mc:Fallback>${x}</mc:Fallback></mc:AlternateContent>`,
  'mc:Choice only': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="${OPT}"><mc:Choice Requires="fo">${x}</mc:Choice><mc:Fallback/></mc:AlternateContent>`,
  'mc:Fallback only': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt"><mc:Choice Requires="fo"/><mc:Fallback>${x}</mc:Fallback></mc:AlternateContent>`,
};

/** `wb` with the defined names `names`, or with `content` after the merges of `Plain`. */
function withExtra(extra: { names?: string; plain?: string }): FixtureWorkbook {
  const wb = fruitWorkbook();
  return {
    ...wb,
    ...(extra.names ? { definedNames: extra.names } : {}),
    sheets: wb.sheets.map((s) =>
      s.name === 'Plain' && extra.plain
        ? { ...s, rows: row(1, [c('A1', 8)]), afterMerges: extra.plain }
        : s
    ),
  };
}

function outcome(wb: FixtureWorkbook, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(open(wb));
  const before = store.package;
  const r = store.transact([op]);
  if (!r.ok) expect(store.package).toBe(before);
  return r.ok ? 'ok' : r.rejection.code;
}
const rename = (name = 'Food'): WorkbookOp => ({
  op: 'renameTable',
  sheet: 'S',
  table: 'Fruit',
  name,
});

/** Each carrier of formula text, with a formula that names the table. */
const carriersOf = (
  formula: string
): Readonly<Record<string, { names?: string; plain?: string }>> => ({
  'defined name': { names: `<definedName name="Top">${formula}</definedName>` },
  'conditional formatting': {
    plain: `<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`,
  },
  'data validation': {
    plain: `<dataValidations count="1"><dataValidation type="custom" sqref="A1"><formula1>${formula}</formula1></dataValidation></dataValidations>`,
  },
  hyperlink: { plain: `<hyperlinks><hyperlink ref="A1" location="${formula}"/></hyperlinks>` },
});

describe('a wrapped formula that names the table', () => {
  for (const [carrier, parts] of Object.entries(carriersOf('SUM(Fruit[Qty])')))
    for (const [wrap, w] of Object.entries(WRAPS))
      test(`${carrier}, ${wrap}: rename, column rename and removal are refused`, () => {
        const wb = withExtra({
          ...(parts.names ? { names: w(parts.names) } : {}),
          ...(parts.plain ? { plain: w(parts.plain) } : {}),
        });
        expect(outcome(wb, rename())).toBe('table-reference');
        expect(
          outcome(wb, {
            op: 'renameTableColumn',
            sheet: 'S',
            table: 'Fruit',
            column: 5,
            name: 'Count',
          })
        ).toBe('table-reference');
        expect(outcome(wb, { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' })).toBe(
          'table-reference'
        );
      });

  test('a wrapper of an ignorable namespace with mc:ProcessContent is read too', () => {
    const wb = withExtra({
      plain: `<fo:wrap xmlns:fo="${OPT}"><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Fruit[Qty]&gt;1</formula></cfRule></conditionalFormatting></fo:wrap>`,
    });
    // The worksheet root declares no `mc:Ignorable`; the reader keeps the element as written.
    expect(outcome(wb, rename())).toBe('table-reference');
  });
});

describe('a wrapped formula that names nothing of the table refuses nothing', () => {
  for (const [carrier, parts] of Object.entries(carriersOf('SUM(Plain!$A$1:$A$2)')))
    for (const [wrap, w] of Object.entries(WRAPS))
      test(`${carrier}, ${wrap}`, () => {
        const wb = withExtra({
          ...(parts.names ? { names: w(parts.names) } : {}),
          ...(parts.plain ? { plain: w(parts.plain) } : {}),
        });
        expect(outcome(wb, rename())).toBe('ok');
        expect(
          outcome(wb, {
            op: 'renameTableColumn',
            sheet: 'S',
            table: 'Fruit',
            column: 5,
            name: 'Count',
          })
        ).toBe('ok');
      });
});

describe('a wrapped defined name takes its name', () => {
  for (const [wrap, w] of Object.entries(WRAPS))
    test(wrap, () => {
      const wb = withExtra({ names: w('<definedName name="Food">S!$A$1</definedName>') });
      expect(outcome(wb, rename('Food'))).toBe('table-name-taken');
      expect(outcome(wb, rename('FOOD'))).toBe('table-name-taken');
      expect(
        outcome(wb, {
          op: 'createTable',
          sheet: 'Other',
          ref: 'A1:B2',
          name: 'food',
          hasHeaders: true,
        })
      ).toBe('table-name-taken');
      // Another name stays free.
      expect(outcome(wb, rename('Produce'))).toBe('ok');
    });
});

describe('the formulas of a table that the index does not list', () => {
  // The table `Log` on `Plain` is named by a list inside `mc:Fallback`, which the index does not
  // read; its stored column formula still names `Fruit`.
  const enc = new TextEncoder();
  const logWorkbook = (formula: string, columnsWrapped = false): FixtureWorkbook => {
    const wb = fruitWorkbook();
    const column = `<tableColumn id="1" name="Day"><calculatedColumnFormula>${formula}</calculatedColumnFormula></tableColumn>`;
    const log =
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="${MC}" xmlns:fo="${OPT}" id="7" name="Log" displayName="Log" ref="A1:A2">` +
      `<tableColumns count="1">${
        columnsWrapped
          ? `<mc:AlternateContent><mc:Choice Requires="fo">${column}</mc:Choice><mc:Fallback><tableColumn id="1" name="Day"/></mc:Fallback></mc:AlternateContent>`
          : column
      }</tableColumns></table>`;
    const list = '<tableParts count="1"><tablePart r:id="rIdL1"/></tableParts>';
    return {
      ...wb,
      sheets: wb.sheets.map((s) =>
        s.name === 'Plain'
          ? {
              ...s,
              rows: row(1, [c('A1', 'Day')]) + row(2, [c('A2', 1)]),
              // A table whose columns are wrapped keeps a plain list, so the index lists it.
              afterPageSetup: columnsWrapped ? list : WRAPS['mc:Fallback only']!(list),
              rels: [['rIdL1', TABLE_REL, '../tables/table9.xml']],
            }
          : s
      ),
      extraParts: [
        ...(wb.extraParts ?? []),
        ['xl/tables/table9.xml', TABLE_CONTENT_TYPE, enc.encode(log)],
      ],
    };
  };
  test('a formula that names the table refuses; another formula does not', () => {
    expect(outcome(logWorkbook('SUM(Fruit[Qty])'), rename())).toBe('table-reference');
    expect(outcome(logWorkbook('Log[[#This Row],[Day]]+1'), rename())).toBe('ok');
  });
  test('a listed table whose columns are wrapped is read in full', () => {
    const wb = logWorkbook('SUM(Fruit[Qty])', true);
    expect(tablesOn(open(wb), 'Plain').map((t) => t.displayName)).toEqual(['Log']);
    expect(outcome(wb, rename())).toBe('table-reference');
    expect(outcome(logWorkbook('Log[[#This Row],[Day]]+1', true), rename())).toBe('ok');
  });
  test('the refusal names the table part', () => {
    const store = new WorkbookDocumentStore(open(logWorkbook('SUM(Fruit[Qty])')));
    const r = store.transact([rename()]);
    const rejection = (r as { rejection: OpRejection }).rejection;
    expect(rejection.subject).toBe('table part /xl/tables/table9.xml');
  });
});
