// The reason of a refused `sortTable` (change `workbook-table-editing`, task 2.2): what the user can
// check, in words of the catalog (`OpRejection.about`), and the filter of the table as the last
// reason, so that a clear of the filter is never wrong advice. The workbook is in
// `table-edit-filter-helpers.ts`.

import { describe, expect, test } from 'bun:test';
import { englishText } from '../../editor/english.ts';
import { refusalText } from '../../editor/cell-input.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import {
  NAME,
  PEAR,
  clear,
  done,
  items,
  refusal,
  type Op,
  type Options,
} from './table-edit-filter-helpers.ts';

const SORT: Op = { op: 'sortTable', sheet: 'Data', table: 'Items', keys: [{ column: NAME }] };
const after = (xml: string) => (sheet: string) =>
  sheet.replace('</sheetData>', `</sheetData>${xml}`);
/** A rule (`CT_ConditionalFormatting`, ECMA-376 Part 1, 18.3.1.18) with a formula. */
const rule = (sqref: string, formula: string) =>
  after(
    `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1">` +
      `<formula>${formula}</formula></cfRule></conditionalFormatting>`
  );
const refused = (o: Options) => {
  const r = refusal(new WorkbookDocumentStore(items(o)), SORT);
  if (!r) throw new Error('the sort was not refused');
  return { r, text: refusalText({ ...r, command: 'sort' } as never, englishText) };
};

describe('the reason of a refused sort', () => {
  test('names the rule and its range, not the element', () => {
    const { r, text } = refused({ sheetXml: rule('F1:F9', 'COUNTIF($B$2:$B$5,F1)&gt;1') });
    expect(r).toMatchObject({
      code: 'table-reference',
      about: { kind: 'conditional-formatting', name: 'Data', range: 'F1:F9' },
    });
    expect(text).toBe(
      'The records were not sorted: the editor cannot prove that every reference to the records ' +
        'keeps its meaning. Check conditional formatting on sheet Data, range F1:F9.'
    );
  });

  test('names a rule over some of the records', () => {
    const { r, text } = refused({ sheetXml: rule('B2:B4', 'TRUE') });
    expect(r.about).toEqual({ kind: 'conditional-formatting', name: 'Data', range: 'B2:B4' });
    expect(text).toEndWith('Check conditional formatting on sheet Data, range B2:B4.');
  });

  test('names a formula cell', () => {
    const { r } = refused({ afterRows: '<row r="9"><c r="A9"><f>B3</f><v>0</v></c></row>' });
    expect(r.about).toEqual({ kind: 'cell', name: 'Data!A9' });
  });

  test('gives the filter only when nothing else refuses the sort', () => {
    const sheetXml = rule('F1:F9', 'COUNTIF($B$2:$B$5,F1)&gt;1');
    expect(refused({ filter: PEAR, sheetXml }).r.about?.kind).toBe('conditional-formatting');
    const { r, text } = refused({ filter: PEAR });
    expect(r.about).toEqual({ kind: 'table-filter', name: 'Items' });
    expect(text).toBe(
      'The records were not sorted: the filter of the table Items is active. Clear all filters ' +
        'of that table, then sort again.'
    );
    const store = done(new WorkbookDocumentStore(items({ filter: PEAR })), clear());
    expect(store.transact([SORT]).ok).toBe(true);
  });

  test('an order that moves nothing is refused too while the filter has criteria', () => {
    const store = done(new WorkbookDocumentStore(items()), SORT);
    done(store, {
      op: 'setTableFilter',
      sheet: 'Data',
      table: 'Items',
      column: NAME,
      values: ['Fig'],
    });
    expect(refusal(store, SORT)?.about?.kind).toBe('table-filter');
  });
});
