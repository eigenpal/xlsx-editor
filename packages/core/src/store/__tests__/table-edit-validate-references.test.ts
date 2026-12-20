// The references that a table edit would change (change `workbook-table-editing`, task 2.1;
// ECMA-376 Part 1, 18.17.2.5, 18.5.1.1, 18.5.1.6, 18.2.5, 18.3.1.43, 18.3.1.44, 18.3.1.47,
// 21.2.2.65 and 18.10.1.95). The edits of 2.1 rewrite no reference, so each hit refuses.

import { describe, expect, test } from 'bun:test';
import { tablePreviewWorkbook } from '../../../../../scripts/fixtures/table-cases.ts';
import { PIVOT_CONTENT_TYPES } from '../pivot/pivot-parts.ts';
import { tableReferenceRejection } from '../table-edit/references.ts';
import { resolveTable } from '../table-edit/resolve.ts';
import { structuredItems } from '../table-edit/structured-spec.ts';
import type { ResolvedTable, TableChange } from '../table-edit/table-op-types.ts';
import type { XlsxPackage } from '../package/package.ts';
import { bookWith, c, measure, NS_X, open, row, tableXml } from './table-edit-validate-helpers.ts';

const enc = new TextEncoder();
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const table = (pkg: XlsxPackage, sheet: string, name: string) =>
  resolveTable(pkg, sheet, name) as ResolvedTable;
const hit = (pkg: XlsxPackage, t: ResolvedTable, change: TableChange) => {
  const r = tableReferenceRejection(pkg, t, change);
  return r ? [r.code, r.subject, r.detail] : undefined;
};

describe('structuredItems', () => {
  test('the forms of a structured reference after its table name', () => {
    expect(structuredItems('[]')).toEqual([]);
    expect(structuredItems('[Qty]')).toEqual([{ kind: 'column', name: 'Qty' }]);
    expect(structuredItems('[#All]')).toEqual([{ kind: 'special', name: '#ALL' }]);
    expect(structuredItems('[@Qty]')).toEqual([
      { kind: 'special', name: '#THIS ROW' },
      { kind: 'column', name: 'Qty' },
    ]);
    expect(structuredItems('[@[Unit price]]')?.[1]).toEqual({ kind: 'column', name: 'Unit price' });
    expect(structuredItems('[[#This Row], [Qty] : [Price]]')).toEqual([
      { kind: 'special', name: '#THIS ROW' },
      { kind: 'range', from: 'Qty', to: 'Price' },
    ]);
    expect(structuredItems("[Sales 'Q1']")).toEqual([{ kind: 'column', name: "Sales Q1'" }]);
    expect(structuredItems("[It''s]")).toEqual([{ kind: 'column', name: "It's" }]);
  });

  test('a form that it does not know is undefined', () => {
    for (const bad of [
      'Qty',
      '[[A]:[B]:[C]]',
      '[[A],]',
      '[[#All]:[B]]',
      '[[A] [B]]',
      '[@#All]',
      '[[A]',
    ])
      expect(structuredItems(bad)).toBeUndefined();
  });
});

describe('tableReferenceRejection on the preview fixture', () => {
  const pkg = open(tablePreviewWorkbook());
  const items = table(pkg, 'Items', 'Items');
  const rates = table(pkg, 'Items', 'Rates');

  test('a table that no formula names: the work is the formulas that exist', () => {
    const { result, work } = measure(() =>
      tableReferenceRejection(pkg, rates, { kind: 'rename', to: 'Prices' })
    );
    expect(result).toBeUndefined();
    expect(work).toEqual({
      // One defined name, three table formulas, six cell formulas.
      referenceFormulas: 10,
      // Each formula with a `[`: the table formulas and the cells that use them.
      referenceTokenized: 9,
      // `Items` holds the 29 cells; `Log` holds no formula.
      referenceCellsVisited: 29,
      referenceSheetsSkipped: 1,
      // Each element under the workbook root, under each worksheet root outside its cells, and
      // under the root of each listed table part (25), read once to find the carriers in any
      // Markup Compatibility branch, and each element of `Log` (38), read once to find an `x:f`
      // that only a wrapper holds.
      referenceElements: 94,
    });
    expect(tableReferenceRejection(pkg, rates, { kind: 'remove' })).toBeUndefined();
    expect(tableReferenceRejection(pkg, rates, { kind: 'columns', removed: [2] })).toBeUndefined();
    expect(
      tableReferenceRejection(pkg, rates, { kind: 'column-name', column: 1, to: 'Key' })
    ).toBeUndefined();
  });

  test('a rename, a removal or a column change of a table that formulas name', () => {
    expect(hit(pkg, items, { kind: 'rename', to: 'Orders' })).toEqual([
      'table-reference',
      'table Items column Qty',
      '/xl/tables/table1.xml: the formula names Items[Qty]',
    ]);
    expect(hit(pkg, items, { kind: 'remove' })?.[0]).toBe('table-reference');
    // `Total` (id 4) is named by its own totals formula.
    expect(hit(pkg, items, { kind: 'columns', removed: [4] })?.[2]).toContain('Items[Total]');
    expect(hit(pkg, items, { kind: 'column-name', column: 3, to: 'Cost' })?.[1]).toBe(
      'table Items column Total'
    );
    // No formula names `Item` (id 1) or the new name `Name`.
    expect(hit(pkg, items, { kind: 'column-name', column: 1, to: 'Name' })).toBeUndefined();
  });
});

describe('tableReferenceRejection on each source', () => {
  const T = tableXml(1, 'Sales', 'A1:B3', ['Region', 'Amount']);
  const ROWS =
    row(1, [c('A1', 'Region'), c('B1', 'Amount')]) +
    row(2, [c('A2', 'N'), c('B2', 1)]) +
    row(3, [c('A3', 'S'), c('B3', 2)]);
  const book = (extra: Parameters<typeof bookWith>[2] = {}, rows = ROWS) =>
    open(bookWith(rows, [T], extra));
  const sales = (pkg: XlsxPackage) => table(pkg, 'S', 'Sales');
  const subjectOf = (pkg: XlsxPackage, change: TableChange) =>
    tableReferenceRejection(pkg, sales(pkg), change)?.subject;

  test('a cell formula, with and without the table name', () => {
    const outside = book({}, ROWS + row(5, [c('D5', 3, { f: 'SUM(Sales[Amount])' })]));
    expect(subjectOf(outside, { kind: 'rename', to: 'Revenue' })).toBe('S!D5');
    expect(subjectOf(outside, { kind: 'columns', removed: [1] })).toBeUndefined();
    const inside = book({}, ROWS.replace(c('B3', 2), c('B3', 2, { f: '[@Amount]*2' })));
    expect(subjectOf(inside, { kind: 'remove' })).toBe('S!B3');
    expect(subjectOf(inside, { kind: 'rename', to: 'Revenue' })).toBeUndefined();
    const elsewhere = book({}, ROWS + row(5, [c('D5', 3, { f: 'SUM(Other[Amount])' })]));
    expect(subjectOf(elsewhere, { kind: 'remove' })).toBeUndefined();
    // The new name of a rename: a reference that names nothing now would name the table.
    expect(subjectOf(elsewhere, { kind: 'rename', to: 'other' })).toBe('S!D5');
    const bare = book({}, ROWS + row(5, [c('D5', 3, { f: 'ROWS(Sales)' })]));
    expect(subjectOf(bare, { kind: 'remove' })).toBe('S!D5');
  });

  test('INDIRECT, unreadable text, and an unreadable column part', () => {
    const indirect = book({}, ROWS + row(5, [c('D5', 3, { f: 'INDIRECT("A1")' })]));
    expect(
      tableReferenceRejection(indirect, sales(indirect), {
        kind: 'column-name',
        column: 1,
        to: 'Area',
      })?.detail
    ).toBe('an INDIRECT call can name the table in its text');
    const broken = book({}, ROWS + row(5, [`<c r="D5"><f>Sales[Amount</f><v>0</v></c>`]));
    expect(
      tableReferenceRejection(broken, sales(broken), { kind: 'rename', to: 'X2' })?.detail
    ).toContain('does not read');
    const chained = book(
      {},
      ROWS + row(5, [`<c r="D5"><f>SUM(Sales[[Region]:[Amount]:[Region]])</f><v>0</v></c>`])
    );
    expect(
      tableReferenceRejection(chained, sales(chained), { kind: 'columns', removed: [2] })?.detail
    ).toContain('does not read');
    // Text without the name, a `[` or INDIRECT is not tokenized, even when it does not read.
    const other = book({}, ROWS + row(5, [`<c r="D5"><f>1+</f><v>0</v></c>`]));
    expect(tableReferenceRejection(other, sales(other), { kind: 'remove' })).toBeUndefined();
  });

  test('defined names, rules, validations, hyperlinks and sheet extensions', () => {
    const named = book({
      definedNames: '<definedName name="Top">MAX(Sales[Amount])</definedName>',
    });
    expect(subjectOf(named, { kind: 'column-name', column: 2, to: 'Total' })).toBe(
      'defined name Top'
    );
    const rule = book({
      afterMerges: `<conditionalFormatting sqref="B2:B3"><cfRule type="expression" priority="1"><formula>B2&gt;AVERAGE(Sales[Amount])</formula></cfRule></conditionalFormatting>`,
    });
    expect(subjectOf(rule, { kind: 'rename', to: 'Revenue' })).toBe('S!B2:B3');
    const dv = book({
      afterMerges: `<dataValidations count="1"><dataValidation type="list" sqref="D2"><formula1>INDEX(Sales[Region],1)</formula1></dataValidation></dataValidations>`,
    });
    expect(subjectOf(dv, { kind: 'remove' })).toBe('S!D2');
    const link = book({
      afterMerges: '<hyperlinks><hyperlink ref="D2" location="Sales[Amount]"/></hyperlinks>',
    });
    expect(subjectOf(link, { kind: 'rename', to: 'Revenue' })).toBe('S!D2');
    const ext = book({
      ext: `<extLst><ext uri="{00000000-0000-0000-0000-000000000001}" xmlns:xm="urn:example:xm"><xm:f>Sales[Amount]</xm:f></ext></extLst>`,
    });
    expect(tableReferenceRejection(ext, sales(ext), { kind: 'remove' })?.detail).toContain(
      'an extension of the sheet'
    );
  });

  test('chart formulas, pivot cache sources and slicer caches', () => {
    const chart = (xml: string) =>
      book({ extraParts: [['xl/charts/chart1.xml', CHART_TYPE, enc.encode(xml)]] });
    const named = chart(
      `<c:chartSpace xmlns:c="${NS_C}"><c:chart><c:f>Sales[Amount]</c:f></c:chart></c:chartSpace>`
    );
    const work = measure(() =>
      tableReferenceRejection(named, sales(named), { kind: 'rename', to: 'Revenue' })
    );
    expect(work.result?.subject).toBe('a chart');
    expect(work.work.referenceParts).toBe(1);
    // The chart part is read once for each part object.
    expect(
      measure(() => tableReferenceRejection(named, sales(named), { kind: 'remove' })).work
        .referenceParts
    ).toBeUndefined();
    const unread = chart('<c:chartSpace');
    expect(tableReferenceRejection(unread, sales(unread), { kind: 'remove' })?.detail).toContain(
      'does not read'
    );

    const cache = (source: string) =>
      book({
        extraParts: [
          [
            'xl/pivotCache/pivotCacheDefinition1.xml',
            PIVOT_CONTENT_TYPES.cache,
            enc.encode(
              `<pivotCacheDefinition xmlns="${NS_X}" saveData="0"><cacheSource type="worksheet">${source}</cacheSource><cacheFields count="0"/></pivotCacheDefinition>`
            ),
          ],
        ],
      });
    const byName = cache('<worksheetSource name="Sales"/>');
    expect(
      tableReferenceRejection(byName, sales(byName), { kind: 'rename', to: 'Revenue' })?.detail
    ).toContain('the source is the table Sales');
    const byRange = cache('<worksheetSource ref="A1:B3" sheet="S"/>');
    expect(subjectOf(byRange, { kind: 'column-name', column: 1, to: 'Area' })).toBe(
      'a pivot table cache'
    );
    expect(subjectOf(byRange, { kind: 'rename', to: 'Revenue' })).toBeUndefined();

    const slicer = book({
      extraParts: [
        [
          'xl/slicerCaches/slicerCache1.xml',
          'application/vnd.example.slicerCache+xml',
          enc.encode('<x/>'),
        ],
      ],
    });
    expect(subjectOf(slicer, { kind: 'remove' })).toBe('a slicer');
    expect(subjectOf(slicer, { kind: 'rename', to: 'Revenue' })).toBeUndefined();
  });

  test('the stored formulas of another table, and a column range across a removed column', () => {
    const other = tableXml(2, 'Totals', 'D1:D3', [
      ['Sum', '<calculatedColumnFormula>SUM(Sales[[Region]:[Amount]])</calculatedColumnFormula>'],
    ]);
    const pkg = open(bookWith(ROWS + row(1, []), [T, other]));
    const t = sales(pkg);
    expect(tableReferenceRejection(pkg, t, { kind: 'columns', removed: [2] })?.subject).toBe(
      'table Totals column Sum'
    );
    expect(
      tableReferenceRejection(pkg, t, { kind: 'column-name', column: 1, to: 'Area' })?.subject
    ).toBe('table Totals column Sum');
  });
});
