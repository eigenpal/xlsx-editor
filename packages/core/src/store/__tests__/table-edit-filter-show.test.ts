// `showTableRows` and the `available` counts of the distinct list (change
// `workbook-table-editing`, task 2.3). `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73)
// does not say why a row is hidden: only the confirmed op shows a row that was hidden at open. The
// workbook is in `table-edit-filter-helpers.ts`, where the file hides row 4.

import { describe, expect, test } from 'bun:test';
import { row } from '../../../../../scripts/fixtures/builder.ts';
import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { hiddenRowsBetween, sheetIndex } from '../workbook/sheet-index.ts';
import {
  NAME,
  PEAR,
  QTY,
  clear,
  done,
  filterXml,
  hidden,
  items,
  reasons,
  refusal,
  reload,
  set,
  sheet,
  show,
  type Op,
  type Options,
} from './table-edit-filter-helpers.ts';
import { sheetPart } from './table-edit-helpers.ts';

const open = (o: Options = {}) => new WorkbookDocumentStore(items(o));
/** Filter by `pear`, save, and open the saved file in a new store. */
const reopened = (o: Options = {}) =>
  new WorkbookDocumentStore(reload(done(open(o), set(NAME, ['pear'])).package));
const available = (store: WorkbookDocumentStore, column = NAME) => {
  const r = store.tableFilterItems({ sheet: 'Data', table: 'Items', column });
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  const { items: list, blank } = r.value;
  return Object.fromEntries([
    ...list.map((i) => [i.text, i.available] as const),
    ['', blank.available] as const,
  ]);
};
const group = (o: Options = {}): Options => ({
  ...o,
  sheetXml: (xml) => xml.replace(' hidden="1"', ' hidden="1" outlineLevel="1"'),
});

describe('showTableRows', () => {
  test('after a reopen, shows every hidden record and removes the criterion, in one step', () => {
    const store = reopened();
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    done(store, show);
    expect(hidden(store.package)).toEqual([]);
    expect(filterXml(store.package)).toBe('<autoFilter ref="A1:C7"/>');
    expect(store.undo().ok).toBe(true);
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    expect(filterXml(store.package)).toContain('<filter val="pear"/>');
    expect(store.redo().ok).toBe(true);
    const again = new WorkbookDocumentStore(reload(store.package));
    expect(hidden(again.package)).toEqual([]);
  });

  test('shows the rows that a clear kept, also without a criterion', () => {
    const store = done(reopened(), clear());
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    done(store, show);
    expect(hidden(store.package)).toEqual([]);
    // Nothing is left to change.
    const { revision } = store;
    done(store, show);
    expect(store.revision).toBe(revision);
  });

  test('keeps the other settings of a row, and the rows outside the data rows', () => {
    const store = open({
      sheetXml: (xml) =>
        xml
          .replace(' hidden="1"', ' hidden="1" ht="22" customHeight="1"')
          .replace('<row r="1"', '<row hidden="1" r="1"'),
      afterRows: row(9, [], 'hidden="1"'),
    });
    done(store, show);
    expect(hidden(store.package)).toEqual([1, 9]);
    expect(sheet(store.package)).toMatch(/<row r="4"[^>]*ht="22"[^>]*customHeight="1"/);
  });

  test('needs its confirmation', () => {
    const { confirm: _, ...bare } = show as Extract<Op, { op: 'showTableRows' }>;
    for (const op of [bare, { ...bare, confirm: true }])
      expect(refusal(open(), op as unknown as Op)?.code).toBe('table-destructive');
  });

  test('refuses a row that another filter can hide, a protected sheet, and unknown content', () => {
    const side = '<filterColumn colId="0"><filters><filter val="even"/></filters></filterColumn>';
    expect(refusal(open({ side }), show)).toMatchObject({
      code: 'table-unverified',
      subject: 'Side',
    });
    expect(refusal(open({ protection: '<sheetProtection sheet="1"/>' }), show)?.code).toBe(
      'locked'
    );
    const unknown =
      '<filterColumn colId="1"><filters><filter val="pear" note="1"/></filters></filterColumn>';
    expect(refusal(open({ filter: unknown }), show)?.code).toBe('table-unverified');
    const flag = (xml: string) => xml.replace(' hidden="1"', ' hidden="maybe"');
    expect(refusal(open({ sheetXml: flag }), show)?.code).toBe('table-unverified');
  });

  test('refuses all rows when one is in an outline group (x:row/@outlineLevel)', () => {
    const store = done(open(group()), set(NAME, ['pear']));
    expect(refusal(store, show)).toMatchObject({
      code: 'table-unverified',
      about: { kind: 'outline-group', name: 'Data!4:4' },
    });
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
  });
});

describe('the records that a filter can show', () => {
  test('a filter of the session hides no choice, and a reopen does', () => {
    const store = done(open(), set(NAME, ['pear']));
    expect(available(store)).toEqual({ Apple: 1, Fig: 1, pear: 1, plum: 1, '': 1 });
    expect(available(reopened())).toEqual({ Apple: 0, Fig: 0, pear: 1, plum: 0, '': 0 });
    // The marks of the store follow an undo and a redo.
    store.undo();
    store.redo();
    expect(available(store).plum).toBe(1);
  });

  test('the criteria of the other columns count, and one that does not evaluate gives no count', () => {
    const store = done(open({ textQty: true }), set(QTY, ['odd']));
    // Rows 2 and 6 are `odd` and visible. Row 5 has no `Qty`. Row 4 is hidden in the file.
    expect(available(store)).toEqual({ Apple: 1, Fig: 0, pear: 1, plum: 0, '': 1 });
    expect(available(store, QTY)).toMatchObject({ odd: 3, even: 1 });
    const custom =
      '<filterColumn colId="2"><customFilters><customFilter val="o*"/></customFilters></filterColumn>';
    expect(available(open({ textQty: true, filter: custom }))).toEqual({
      Apple: undefined,
      Fig: undefined,
      pear: undefined,
      plum: undefined,
      '': undefined,
    });
  });

  test('a record with no stored row is a blank record that can show', () => {
    expect(available(open({ extraRows: 40 }))['']).toBe(41);
    const other = open({ extraRows: 40, textQty: true, filter: PEAR.replace('"1"', '"2"') });
    expect(available(other)['']).toBe(0);
  });
});

// `x:row/@ht` is the "Row height measured in point size" (18.3.1.73). A row without it takes a
// custom `x:sheetFormatPr/@defaultRowHeight` (18.3.1.81).
describe('a record with a row height of 0', () => {
  /** Row 3 (`Apple`) has no height. Row 4 (`apple`) is hidden in the file. */
  const flat = (more = ''): Options => ({
    sheetXml: (xml) => xml.replace('<row r="3"', `<row r="3" ht="0" customHeight="1"${more}`),
  });
  const usual = (o: Options = {}): Options => ({
    ...o,
    sheetXml: (xml) =>
      xml
        .replace(/<sheetFormatPr[^>]*\/>/, '')
        .replace('<sheetData>', '<sheetFormatPr defaultRowHeight="0" customHeight="1"/><sheetData>')
        .replace('<row r="2"', '<row r="2" ht="15" customHeight="1"'),
  });

  test('does not show, whatever the filter: it has its own reason and no filter can show it', () => {
    const store = open(flat());
    expect(reasons(store)).toEqual([
      [3, 'height', []],
      [4, 'stored', []],
    ]);
    expect(available(store)).toEqual({ Apple: 0, Fig: 1, pear: 1, plum: 1, '': 1 });
    // A filter of the session hides the row too. It can show the other rows again, not this one.
    done(store, set(NAME, ['pear']));
    expect(reasons(store).find(([r]) => r === 3)).toEqual([3, 'filter', [NAME]]);
    expect(available(store)).toMatchObject({ Apple: 0, Fig: 1, plum: 1 });
    done(store, clear());
    expect(reasons(store).map(([r, kind]) => [r, kind])).toEqual([
      [3, 'height'],
      [4, 'stored'],
    ]);
  });

  test('keeps its height through a filter from the file, a show, a save, undo and redo', () => {
    const file = done(open(flat()), set(NAME, ['pear'])).package;
    const store = new WorkbookDocumentStore(reload(file));
    expect(reasons(store).find(([r]) => r === 3)).toEqual([3, 'stored', [NAME]]);
    done(store, show);
    const height = /<row r="3" ht="0" customHeight="1">/;
    for (const step of [() => undefined, () => store.undo(), () => store.redo()]) {
      step();
      expect(sheet(store.package)).toMatch(/<row r="3" ht="0" customHeight="1"/);
    }
    expect(hidden(store.package)).toEqual([]);
    expect(sheet(store.package)).toMatch(height);
    expect(reasons(new WorkbookDocumentStore(reload(store.package)))).toEqual([[3, 'height', []]]);
  });

  test('moves with its record in a sort, and keeps its reason', () => {
    const store = open(flat());
    const keys = [{ column: NAME, descending: true }];
    done(store, { op: 'sortTable', sheet: 'Data', table: 'Items', keys });
    // plum, pear, Fig, Apple, apple, (blank): the two records keep their height and their flag.
    expect(reasons(store).map(([r, kind]) => [r, kind])).toEqual([
      [5, 'height'],
      [6, 'stored'],
    ]);
    expect(available(store)).toMatchObject({ Apple: 0, pear: 1 });
  });

  test('takes a custom default height of 0, also with no stored row', () => {
    const store = open(usual({ extraRows: 40 }));
    expect(reasons(store).map(([r, kind]) => [r, kind])).toEqual([
      [3, 'height'],
      [4, 'stored'],
      [5, 'height'],
      [6, 'height'],
      [7, 'height'],
    ]);
    expect(available(store)).toEqual({ Apple: 0, Fig: 0, pear: 1, plum: 0, '': 0 });
  });
});

test('the row index counts hidden rows in a range after each edit', () => {
  const store = open({ extraRows: 5000, afterRows: row(4000, [], 'hidden="true"') });
  const count = (pkg: XlsxPackage, top: number, bottom: number) =>
    hiddenRowsBetween(sheetIndex(xmlPartOf(pkg, sheetPart(pkg, 'Data'))!), top, bottom);
  expect(count(store.package, 0, 1_048_575)).toBe(2);
  expect(count(store.package, 4, 3998)).toBe(0);
  expect(count(store.package, 3, 3999)).toBe(2);
  done(store, set(NAME, ['pear'], true));
  expect(count(store.package, 1, 6)).toBe(hidden(store.package).filter((r) => r < 8).length);
  done(store, show);
  expect(count(store.package, 0, 1_048_575)).toBe(0);
});
