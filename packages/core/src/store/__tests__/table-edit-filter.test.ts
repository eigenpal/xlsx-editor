// The table filter (change `workbook-table-editing`, task 2.3): `setTableFilter`,
// `clearTableFilter` and `reapplyTableFilter`, the distinct list and the visibility reasons.
// The workbook is in `table-edit-filter-helpers.ts`.

import { beforeEach, describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync, zipSync } from 'fflate';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { applyOps } from '../store/ops.ts';
import { tableFilterItems } from '../table-edit/filter.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import {
  ID,
  NAME,
  QTY,
  items,
  set,
  clear,
  reapply,
  hidden,
  saved,
  sheet,
  filterXml,
  reload,
  done,
  refusal,
  reasons,
  PEAR,
  type Options,
  type Op,
} from './table-edit-filter-helpers.ts';

const enc = new TextEncoder();
const work = tableEditWorkTestRecorder();
beforeEach(() => work.reset());

describe('setTableFilter', () => {
  test('saves the values and hides the records that fail them; a row hidden at open stays', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear', 'PLUM']));
    expect(filterXml(store.package)).toBe(
      '<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="pear"/>' +
        '<filter val="PLUM"/></filters></filterColumn></autoFilter>'
    );
    expect(hidden(store.package)).toEqual([3, 4, 5, 6]);
    expect(work.snapshot()).toMatchObject({
      filterRows: 6,
      filterKeyCells: 6,
      filterRowsChanged: 3,
    });
  });

  test('compares text without case, and a blank only with the blank flag', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['APPLE', 'apple'], true));
    expect(filterXml(store.package)).toContain(
      '<filters blank="1"><filter val="APPLE"/></filters>'
    );
    expect(hidden(store.package)).toEqual([2, 4, 5, 7]);
  });

  test('replaces the criterion of the column, and adds a column in colId order', () => {
    const store = done(
      new WorkbookDocumentStore(items({ filter: '<filterColumn colId="2" showButton="0"/>' })),
      set(NAME, ['pear']),
      set(NAME, ['plum', 'pear'])
    );
    expect(filterXml(store.package)).toBe(
      '<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="plum"/>' +
        '<filter val="pear"/></filters></filterColumn><filterColumn colId="2" showButton="0"/>' +
        '</autoFilter>'
    );
    expect(hidden(store.package)).toEqual([3, 4, 5, 6]);
  });

  test('a filter column keeps its button flags when its criterion changes or clears', () => {
    const store = new WorkbookDocumentStore(
      items({ filter: '<filterColumn colId="1" hiddenButton="1"/>' })
    );
    done(store, set(NAME, ['pear']));
    expect(filterXml(store.package)).toContain(
      '<filterColumn colId="1" hiddenButton="1"><filters><filter val="pear"/></filters>'
    );
    done(store, clear(NAME));
    expect(filterXml(store.package)).toBe(
      '<autoFilter ref="A1:C7"><filterColumn colId="1" hiddenButton="1"/></autoFilter>'
    );
  });

  test('escapes a value as an ST_Xstring and matches the decoded text', () => {
    // The text of `B2` is `_x0041_`: its `x:t` escapes the underscore (22.9.2.19).
    const literal = c('B2', '', { is: '_x005F_x0041_' });
    const store = new WorkbookDocumentStore(
      items({ name: (r) => (r === 2 ? literal : undefined) })
    );
    done(store, set(NAME, ['_x0041_']));
    expect(filterXml(store.package)).toContain('<filter val="_x005F_x0041_"/>');
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    done(store, reapply);
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
  });

  test('creates a hidden row for an empty record that fails, and a clear drops it again', () => {
    const store = done(new WorkbookDocumentStore(items({ extraRows: 2 })), set(NAME, ['pear']));
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7, 8, 9]);
    expect(sheet(store.package)).toContain('<row r="8" hidden="1"/><row r="9" hidden="1"/>');
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
    expect(sheet(store.package)).not.toContain('<row r="8"');
  });

  test('keeps the sort state of the filter in place', () => {
    const state = '<sortState ref="A2:C7"><sortCondition descending="1" ref="B2:B7"/></sortState>';
    const store = done(new WorkbookDocumentStore(items({ filter: state })), set(NAME, ['pear']));
    expect(filterXml(store.package)).toBe(
      '<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="pear"/></filters>' +
        `</filterColumn>${state}</autoFilter>`
    );
    done(store, clear());
    expect(filterXml(store.package)).toBe(`<autoFilter ref="A1:C7">${state}</autoFilter>`);
  });
});

describe('clear and reapply', () => {
  test('a clear shows only the rows that the filter hid', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear']), clear(NAME));
    expect(hidden(store.package)).toEqual([4]);
    expect(filterXml(store.package)).toBe('<autoFilter ref="A1:C7"/>');
  });

  test('clearing one column keeps the rows that another column hides', () => {
    const store = done(
      new WorkbookDocumentStore(items({ textQty: true })),
      set(NAME, ['pear', 'plum', 'fig']),
      set(QTY, ['odd'])
    );
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    done(store, clear(NAME));
    expect(hidden(store.package)).toEqual([4, 5, 7]);
    done(store, clear(QTY));
    expect(hidden(store.package)).toEqual([4]);
  });

  test('a reapply follows the stored values after an edit', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear', 'apple']));
    expect(hidden(store.package)).toEqual([4, 5, 6, 7]);
    done(
      store,
      { op: 'setCellValue', sheet: 'Data', ref: 'B7', value: { type: 'string', value: 'Pear' } },
      { op: 'setCellValue', sheet: 'Data', ref: 'B2', value: { type: 'string', value: 'kiwi' } }
    );
    expect(hidden(store.package)).toEqual([4, 5, 6, 7]);
    done(store, reapply);
    expect(hidden(store.package)).toEqual([2, 4, 5, 6]);
  });

  test('undo and redo restore the criterion and the rows together', () => {
    const opened = items();
    const store = new WorkbookDocumentStore(opened);
    const before = canonicalPackageFingerprint(store.package);
    done(store, set(NAME, ['pear']));
    const after = canonicalPackageFingerprint(store.package);
    expect(store.undo().ok).toBe(true);
    expect(canonicalPackageFingerprint(store.package)).toBe(before);
    expect(store.redo().ok).toBe(true);
    expect(canonicalPackageFingerprint(store.package)).toBe(after);
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
  });

  test('a filter op marks a workbook with formulas for a full calculation on load', () => {
    const store = done(
      new WorkbookDocumentStore(
        items({ afterRows: row(9, [c('A9', 5, { f: 'SUBTOTAL(103,A2:A7)' })]) })
      ),
      set(NAME, ['pear'])
    );
    expect(saved(store.package, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
  });
});

describe('visibility reasons and reopen', () => {
  test('pages visit each stored row once and return independent reasons', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear', 'plum']));
    const page = (offset: number, limit: number) => {
      const r = store.tableRowVisibility({ sheet: 'Data', table: 'Items', offset, limit });
      if (!r.ok) throw new Error(JSON.stringify(r.rejection));
      return r.value;
    };
    expect(page(0, 0)).toMatchObject({ total: 4, rows: [] });
    expect(page(2, 3).rows.map((r) => r.row)).toEqual([4, 5]);
    const first = page(0, 2);
    expect(first.rows.map((r) => r.reason.kind)).toEqual(['filter', 'stored']);
    (first.rows[0]!.failing as number[]).pop();
    expect(page(0, 1).rows[0]!.failing).toEqual([NAME]);
    expect(page(4, 10)).toMatchObject({ total: 4, rows: [] });
    expect(work.snapshot().visibilityRows).toBe(6);

    done(store, clear());
    expect(page(0, 10)).toMatchObject({ total: 1, rows: [{ row: 3, reason: { kind: 'stored' } }] });
    expect(store.undo().ok).toBe(true);
    expect(page(0, 1)).toMatchObject({ total: 4, rows: [{ row: 2, reason: { kind: 'filter' } }] });
    expect(store.redo().ok).toBe(true);
    expect(page(1, 1)).toMatchObject({ total: 1, rows: [] });
  });

  test('a page uses the data range of its table and the ownership of its store', () => {
    const store = new WorkbookDocumentStore(
      items({ side: '', extraRows: 1, afterRows: row(8, [c('A8', 7)], 'hidden="1"') })
    );
    expect(reasons(store).map(([r]) => r)).toEqual([4, 8]);
    const side = store.tableRowVisibility({ sheet: 'Data', table: 'Side' });
    expect(side).toMatchObject({ ok: true, value: { total: 1, rows: [{ row: 3 }] } });
    expect(reasons(store).map(([r]) => r)).toEqual([4, 8]);

    done(store, set(NAME, ['pear']));
    const other = new WorkbookDocumentStore(store.package);
    expect(reasons(store)[0]).toEqual([3, 'filter', [NAME]]);
    expect(reasons(other)[0]).toEqual([3, 'stored', [NAME]]);
  });

  test('the reasons separate the rows of the filter from the row hidden at open', () => {
    const opened = items();
    const store = done(new WorkbookDocumentStore(opened), set(NAME, ['pear', 'plum']));
    expect(reasons(store)).toEqual([
      [3, 'filter', [NAME]],
      [4, 'stored', [NAME]],
      [5, 'filter', [NAME]],
      [6, 'filter', [NAME]],
    ]);
  });

  test('after save and reopen, a clear shows no row and the reasons say why', () => {
    const first = done(new WorkbookDocumentStore(items()), set(NAME, ['pear', 'plum']));
    const reopened = reload(first.package);
    const store = done(new WorkbookDocumentStore(reopened), clear());
    expect(hidden(store.package)).toEqual([3, 4, 5, 6]);
    expect(reasons(store).map(([r, k]) => [r, k])).toEqual([
      [3, 'stored'],
      [4, 'stored'],
      [5, 'stored'],
      [6, 'stored'],
    ]);
  });

  test('a sort keeps the stored hidden flag when a filter is applied and cleared', () => {
    const opened = items();
    const store = done(new WorkbookDocumentStore(opened), {
      op: 'sortTable',
      sheet: 'Data',
      table: 'Items',
      keys: [{ column: ID, descending: true }],
    });
    // Record 3 (hidden) moves from row 4 to row 5.
    expect(hidden(store.package)).toEqual([5]);
    expect(reasons(store)).toEqual([[5, 'stored', []]]);
    done(store, set(NAME, ['pear']));
    done(store, clear(), reapply);
    expect(hidden(store.package)).toEqual([5]);
  });

  test('without a baseline every hidden row is a stored row', () => {
    const pkg = items();
    const r = applyOps(pkg, [set(NAME, ['pear'])]);
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
    const back = applyOps(r.pkg, [clear()]);
    if (!back.ok) throw new Error(JSON.stringify(back.rejection));
    expect(hidden(back.pkg)).toEqual([3, 4, 5, 6, 7]);
  });
});

describe('distinct list', () => {
  const list = (pkg: XlsxPackage, column: number, offset?: number, limit?: number) => {
    const r = tableFilterItems(pkg, {
      sheet: 'Data',
      table: 'Items',
      column,
      ...(offset === undefined ? {} : { offset }),
      ...(limit === undefined ? {} : { limit }),
    });
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
    return r.value;
  };

  test('folds case, counts blanks without a visit, and pages in order', () => {
    const all = list(items(), NAME);
    expect(all).toMatchObject({
      criterion: 'none',
      records: 6,
      total: 4,
      blank: { count: 1, shown: true },
      other: { count: 0 },
      stale: { count: 0 },
    });
    expect(all.items).toEqual([
      // Row 4 is hidden in the file, so a filter can show one of the two records.
      { text: 'Apple', count: 2, shown: true, available: 1 },
      { text: 'Fig', count: 1, shown: true, available: 1 },
      { text: 'pear', count: 1, shown: true, available: 1 },
      { text: 'plum', count: 1, shown: true, available: 1 },
    ]);
    expect(work.snapshot().filterItemCells).toBe(5);
    expect(list(items(), NAME, 1, 2).items.map((i) => i.text)).toEqual(['Fig', 'pear']);
  });

  test('shows the criterion of the column, and counts values that a filter cannot match', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['fig']));
    const names = list(store.package, NAME);
    expect(names.criterion).toBe('values');
    expect(names.items.map((i) => i.shown)).toEqual([false, true, false, false]);
    expect(list(store.package, QTY)).toMatchObject({
      total: 0,
      other: { count: 5, first: 'Data!C2' },
      blank: { count: 1 },
    });
  });

  test('counts a formula cell as stale', () => {
    const pkg = items({
      name: (r) => (r === 3 ? c('B3', 'Apple', { f: 'LOWER("APPLE")', t: 'str' }) : undefined),
    });
    expect(list(pkg, NAME).stale).toEqual({ count: 1, first: 'Data!B3' });
  });

  test('refuses a page larger than the bound', () => {
    const r = tableFilterItems(items(), {
      sheet: 'Data',
      table: 'Items',
      column: NAME,
      limit: 5000,
    });
    expect(r.ok ? 'ok' : r.rejection.code).toBe('bad-value');
  });
});

type Table = 'Items' | 'Side';
const clearAll = (name: Table): Op => ({ op: 'clearTableFilter', sheet: 'Data', table: name });
const REMOVALS: readonly ((name: Table) => Op)[] = [
  (name) => ({ op: 'convertTableToRange', sheet: 'Data', table: name }),
  (name) => ({ op: 'deleteTable', sheet: 'Data', table: name, confirm: 'delete-values' }),
];
const EVEN = '<filterColumn colId="0"><filters><filter val="even"/></filters></filterColumn>';
/** `x:sheetPr` (`CT_SheetPr`, 18.3.1.82) comes first in the worksheet. */
const withProps = (props: string) => (xml: string) =>
  xml.replace(/<sheetPr[^>]*\/>/, '').replace(/(<worksheet[^>]*>)/, `$1${props}`);
const propsOf = (pkg: XlsxPackage) => sheet(pkg).match(/<sheetPr[^>]*>/)?.[0];
/** Markup Compatibility content (Part 3, 7.5) of the worksheet with no filter in it. */
const alternate = (xml: string) =>
  xml.replace(
    '<tableParts',
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<mc:Choice xmlns:d="urn:demo" Requires="d"><d:item/></mc:Choice></mc:AlternateContent>' +
      '<tableParts'
  );
const worksheetFilter = (xml: string) =>
  xml.replace(
    '</sheetData>',
    '</sheetData><autoFilter ref="G1:G7"><filterColumn colId="0"><filters><filter val="x"/>' +
      '</filters></filterColumn></autoFilter>'
  );

describe('a table with criteria in the file', () => {
  const shared: readonly (readonly [string, Options, readonly Table[]])[] = [
    ['two tables on the same rows', { filter: PEAR, side: EVEN }, ['Items', 'Side']],
    ['a worksheet filter on the same rows', { filter: PEAR, sheetXml: worksheetFilter }, ['Items']],
    ['alternate content in the worksheet', { filter: PEAR, sheetXml: alternate }, ['Items']],
  ];
  for (const [name, options, tables] of shared)
    test(`${name}: clear, convert and delete apply and show no stored row`, () => {
      for (const which of tables) {
        for (const op of [clearAll, ...REMOVALS]) {
          const pkg = items(options);
          const store = done(new WorkbookDocumentStore(pkg), op(which));
          expect(hidden(reload(store.package))).toEqual([4]);
          expect(store.undo().ok).toBe(true);
          expect(canonicalPackageFingerprint(store.package)).toBe(canonicalPackageFingerprint(pkg));
        }
        const both = done(new WorkbookDocumentStore(items(options)), clearAll(which));
        for (const op of REMOVALS) expect(both.dryRun([op(which)]).ok).toBe(true);
      }
    });

  test('both tables clear in one transaction, and the other criterion stays by itself', () => {
    const open = () => new WorkbookDocumentStore(items({ filter: PEAR, side: EVEN }));
    expect(open().transact([clearAll('Items'), clearAll('Side')]).ok).toBe(true);
    const store = done(open(), clearAll('Items'));
    expect(filterXml(store.package)).toBe('<autoFilter ref="A1:C7"/>');
    expect(saved(store.package, 'xl/tables/table2.xml')).toContain(EVEN);
  });

  test('a clear that leaves a criterion on shared rows is refused, and a full clear applies', () => {
    const two = '<filterColumn colId="0"><filters blank="1"/></filterColumn>' + PEAR;
    const store = new WorkbookDocumentStore(items({ filter: two, side: EVEN }));
    expect(refusal(store, clear(NAME))?.subject).toBe('Side');
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
  });

  test('unknown criterion content refuses a clear and leaves with the table', () => {
    const entry = PEAR.replace('<filters>', '<filters xmlns:d="urn:demo" d:other="x">');
    for (const op of REMOVALS) {
      const store = new WorkbookDocumentStore(items({ filter: entry }));
      expect(refusal(store, clear())?.code).toBe('table-unverified');
      expect(filterXml(store.package)).toContain('d:other="x"');
      done(store, op('Items'));
      expect(hidden(store.package)).toEqual([4]);
    }
  });

  test('conversion after reopen keeps the hidden rows of the file', () => {
    const first = done(new WorkbookDocumentStore(items()), set(NAME, ['pear']));
    const store = done(new WorkbookDocumentStore(reload(first.package)), REMOVALS[0]!('Items'));
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    expect(sheet(store.package)).toContain('filterMode="1"');
  });

  test('after reopen a changed filter keeps a matching row hidden', () => {
    const first = done(new WorkbookDocumentStore(items()), set(NAME, ['pear']));
    const store = done(new WorkbookDocumentStore(reload(first.package)), set(NAME, ['plum']));
    expect(hidden(store.package)).toEqual([2, 3, 4, 5, 6, 7]);
    expect(reasons(store).find(([r]) => r === 7)).toEqual([7, 'stored', []]);
  });
});

describe('the filter flag of the worksheet', () => {
  test('a flag that no criterion of the file explains survives set, clear, conversion and undo', () => {
    const open = items({ sheetXml: withProps('<sheetPr filterMode="1"/>') });
    const store = done(new WorkbookDocumentStore(open), set(NAME, ['plum']), clear());
    expect(propsOf(reload(store.package))).toBe('<sheetPr filterMode="1"/>');
    expect(store.undo().ok && store.undo().ok && store.redo().ok && store.redo().ok).toBe(true);
    done(store, REMOVALS[0]!('Items'));
    expect(propsOf(reload(store.package))).toBe('<sheetPr filterMode="1"/>');
  });

  test('a clear restores what the filter replaced', () => {
    for (const [props, active] of [
      [undefined, '<sheetPr filterMode="1"/>'],
      ['<sheetPr codeName="One"/>', '<sheetPr codeName="One" filterMode="1"/>'],
      ['<sheetPr filterMode="0"/>', '<sheetPr filterMode="1"/>'],
      ['<sheetPr filterMode="false" codeName="One"/>', '<sheetPr filterMode="1" codeName="One"/>'],
    ] as const) {
      const open = items(props ? { sheetXml: withProps(props) } : { sheetXml: withProps('') });
      const store = done(new WorkbookDocumentStore(open), set(NAME, ['pear']));
      expect(propsOf(store.package)).toBe(active);
      done(store, set(NAME, ['plum']), clear());
      expect(propsOf(store.package)).toBe(props);
      expect(store.undo().ok).toBe(true);
      expect(propsOf(store.package)).toBe(active);
      done(store, clear());
      expect(propsOf(store.package)).toBe(props);
    }
  });

  test('a filter that hides nothing leaves no flag when its table goes', () => {
    const store = done(
      new WorkbookDocumentStore(items({ sheetXml: withProps('') })),
      set(NAME, ['pear', 'apple', 'fig', 'plum'], true)
    );
    expect(propsOf(store.package)).toBe('<sheetPr filterMode="1"/>');
    done(store, REMOVALS[0]!('Items'));
    expect(propsOf(store.package)).toBeUndefined();
    expect(store.undo().ok).toBe(true);
    done(store, clear());
    expect(propsOf(store.package)).toBeUndefined();
  });

  test('the flag stays while another table has criteria', () => {
    const below = (xml: string) => xml.replace(/E1:E7/g, 'E11:E12');
    // `Side` moves below `Items`, so the two filters share no row.
    const rows = row(11, [c('E11', 'Tag')]) + row(12, [c('E12', 'even')]);
    const open = items({ side: '', afterRows: rows, sheetXml: withProps('') });
    const zip = unzipSync(saveXlsx(open));
    zip['xl/tables/table2.xml'] = enc.encode(below(strFromU8(zip['xl/tables/table2.xml']!)));
    const read = readXlsx(zipSync(zip));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    const store = done(
      new WorkbookDocumentStore(read.pkg),
      { op: 'setTableFilter', sheet: 'Data', table: 'Side', column: 1, values: ['even'] },
      set(NAME, ['pear']),
      clear()
    );
    expect(propsOf(store.package)).toBe('<sheetPr filterMode="1"/>');
    done(store, clearAll('Side'));
    expect(propsOf(store.package)).toBeUndefined();
  });
});

describe('forms of the stored rows and tables', () => {
  test('a totals row stays visible and out of the filter', () => {
    const open = items({
      extraRows: 1,
      afterRows: row(8, [c('A8', 'Total')]),
      tableXml: (xml) =>
        xml
          .replace('ref="A1:C8">', 'ref="A1:C8" totalsRowCount="1">')
          .replace('<autoFilter ref="A1:C8"', '<autoFilter ref="A1:C7"'),
    });
    const store = done(new WorkbookDocumentStore(open), set(NAME, ['plum']));
    expect(hidden(store.package)).toEqual([2, 3, 4, 5, 6]);
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
  });

  test('the boolean forms `true` and `false` of a hidden flag read', () => {
    const forms = (xml: string) =>
      xml.replace('hidden="1"', 'hidden="true"').replace('<row r="2"', '<row r="2" hidden="false"');
    const store = done(new WorkbookDocumentStore(items({ sheetXml: forms })), set(NAME, ['plum']));
    expect(reasons(store).map(([r, k]) => [r, k])).toEqual([
      [2, 'filter'],
      [3, 'filter'],
      [4, 'stored'],
      [5, 'filter'],
      [6, 'filter'],
    ]);
    done(store, clear());
    expect(reasons(store)).toEqual([[4, 'stored', []]]);
    expect(sheet(store.package)).toContain('<row r="4" hidden="true"');
  });

  test('rows without a row number keep their positions', () => {
    const open = items({
      extraRows: 3,
      afterRows: '<row/><row hidden="1"/><row ht="20"/>',
      sheetXml: (xml) => xml.replace(/<row r="\d"/g, '<row'),
    });
    const store = done(new WorkbookDocumentStore(open), set(NAME, ['pear']));
    const rows = () => reasons(new WorkbookDocumentStore(reload(store.package))).map(([r]) => r);
    expect(rows()).toEqual([3, 4, 5, 6, 7, 8, 9, 10]);
    done(store, clear());
    expect(rows()).toEqual([4, 9]);
    expect(store.undo().ok && store.undo().ok).toBe(true);
    expect(canonicalPackageFingerprint(store.package)).toBe(canonicalPackageFingerprint(open));
  });

  test('new content keeps the namespace of parts with a prefix', () => {
    const prefixed = (xml: string) =>
      xml.replace(/<(\/?)([a-zA-Z]+)(?=[\s>/])/g, '<$1q:$2').replace('xmlns="', 'xmlns:q="');
    const open = items({
      extraRows: 1,
      sheetXml: (xml) => prefixed(withProps('')(xml)),
      tableXml: prefixed,
    });
    const store = done(new WorkbookDocumentStore(open), set(NAME, ['pear']));
    const again = new WorkbookDocumentStore(reload(store.package));
    expect(reasons(again).map(([r, , failing]) => [r, failing])).toEqual(
      [3, 4, 5, 6, 7, 8].map((r) => [r, [NAME]])
    );
    done(store, clear());
    expect(hidden(reload(store.package))).toEqual([4]);
    expect(sheet(store.package)).not.toContain('sheetPr');
  });

  test('an empty list without the blank flag hides every record', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, []));
    expect(filterXml(store.package)).toContain('<filterColumn colId="1"><filters/></filterColumn>');
    expect(hidden(store.package)).toEqual([2, 3, 4, 5, 6, 7]);
    done(store, set(NAME, [], true));
    expect(hidden(store.package)).toEqual([2, 3, 4, 5, 7]);
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
  });
});

describe('session filter ownership', () => {
  test('dry runs, edits, undo and redo keep the original hiding reason', () => {
    const store = new WorkbookDocumentStore(items());
    expect(store.dryRun([set(NAME, ['fig'])]).ok).toBe(true);
    expect(reasons(store)).toEqual([[4, 'stored', []]]);
    done(store, set(NAME, ['pear']));
    expect(sheet(reload(store.package))).toContain('<sheetPr filterMode="1"');
    done(store, {
      op: 'setCellValue',
      sheet: 'Data',
      ref: 'B3',
      value: { type: 'string', value: 'pear' },
    });
    expect(reasons(store).find(([r]) => r === 3)).toEqual([3, 'filter', []]);
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
    expect(sheet(reload(store.package))).not.toContain('filterMode="1"');
    expect(store.undo().ok).toBe(true);
    expect(reasons(store).find(([r]) => r === 3)).toEqual([3, 'filter', []]);
    expect(store.redo().ok).toBe(true);
    expect(hidden(store.package)).toEqual([4]);
  });

  test('a filter that hides rows must be cleared before conversion or deletion', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear']));
    const owner = { sheet: 'Data', table: 'Items' };
    for (const op of REMOVALS)
      expect(refusal(store, op('Items'))).toMatchObject({
        code: 'table-unverified',
        subject: 'Items',
      });
    done(store, clear(), { op: 'convertTableToRange', ...owner });
    expect(hidden(reload(store.package))).toEqual([4]);
  });

  test('paging uses a single summary and an edit invalidates it', () => {
    const store = new WorkbookDocumentStore(items());
    const page = (offset: number) =>
      store.tableFilterItems({ sheet: 'Data', table: 'Items', column: NAME, limit: 1, offset });
    const first = page(0);
    if (!first.ok) throw new Error(JSON.stringify(first.rejection));
    expect(first.value.total).toBe(4);
    expect(page(1).ok).toBe(true);
    const warm = page(0);
    expect(warm).toEqual(first);
    expect(work.snapshot()).toMatchObject({
      filterSummaryBuilds: 1,
      filterSummaryHits: 2,
      filterItemCells: 5,
    });
    done(store, {
      op: 'setCellValue',
      sheet: 'Data',
      ref: 'B2',
      value: { type: 'string', value: 'Apple' },
    });
    const changed = page(0);
    expect(changed.ok && changed.value.total).toBe(3);
    expect(work.snapshot()).toMatchObject({ filterSummaryBuilds: 2, filterSummaryHits: 2 });
  });

  test('a second criterion cannot conceal a stale or numeric key', () => {
    const formula = (r: number) =>
      r === 3 ? c('B3', 'Apple', { f: 'LOWER("APPLE")', t: 'str' }) : undefined;
    const store = done(
      new WorkbookDocumentStore(items({ textQty: true, name: formula })),
      set(QTY, ['even'])
    );
    expect(refusal(store, set(NAME, ['pear']))?.subject).toBe('Data!B3');
    done(store, clear(QTY));
    const numbers = done(new WorkbookDocumentStore(items()), set(NAME, ['missing']));
    expect(refusal(numbers, set(QTY, ['odd']))?.subject).toBe('Data!C2');
    done(numbers, clear(NAME));
  });

  test('the filter visits existing records and separately limits new hidden rows', () => {
    const store = done(new WorkbookDocumentStore(items({ extraRows: 1000 })), set(NAME, ['pear']));
    expect(work.snapshot()).toMatchObject({
      filterRows: 6,
      filterOutputRows: 1000,
      filterKeyCells: 6,
    });
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
    const big = new WorkbookDocumentStore(items({ extraRows: 90000 }));
    expect(refusal(big, set(NAME, ['pear']))?.code).toBe('range-too-large');
    done(big, set(NAME, ['pear'], true));
    expect(hidden(big.package)).toEqual([3, 4, 5, 7]);
  });

  test('unknown content inside a value or criterion survives a refused replacement', () => {
    for (const entry of [
      '<filters xmlns:d="urn:demo" d:other="x"><filter val="apple"/></filters>',
      '<filters><filter val="apple"><extra/></filter></filters>',
      '<top10 val="2" xmlns:d="urn:demo" d:setting="keep"/>',
    ]) {
      const store = new WorkbookDocumentStore(
        items({ filter: `<filterColumn colId="1">${entry}</filterColumn>` })
      );
      expect(refusal(store, set(NAME, ['pear']))?.code).toBe('table-unverified');
      expect(refusal(store, clear())?.code).toBe('table-unverified');
    }
  });
});

describe('refusals', () => {
  test('a number column, a stale key, an unknown column and bad values', () => {
    const store = new WorkbookDocumentStore(items());
    expect(refusal(store, set(QTY, ['5']))).toMatchObject({
      code: 'table-unverified',
      subject: 'Data!C2',
    });
    expect(refusal(store, set(9, ['x']))?.code).toBe('table-unknown');
    expect(refusal(store, set(NAME, [''] as string[]))?.code).toBe('bad-value');
    expect(
      refusal(store, { ...set(NAME, []), values: [1] as unknown as string[] } as Op)?.code
    ).toBe('bad-value');
    const stale = new WorkbookDocumentStore(
      items({
        name: (r) => (r === 3 ? c('B3', 'Apple', { f: 'LOWER("APPLE")', t: 'str' }) : undefined),
      })
    );
    expect(refusal(stale, set(NAME, ['pear']))).toMatchObject({
      code: 'table-unverified',
      subject: 'Data!B3',
    });
  });

  test('a criterion that does not evaluate refuses an op until it is cleared', () => {
    const store = new WorkbookDocumentStore(
      items({ filter: '<filterColumn colId="0"><top10 val="2"/></filterColumn>' })
    );
    expect(refusal(store, set(NAME, ['pear']))).toMatchObject({
      code: 'table-unverified',
      subject: 'Items[Id]',
    });
    expect(refusal(store, reapply)?.code).toBe('table-unverified');
    done(store, clear(ID), set(NAME, ['pear']));
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
  });

  test('a filter column with an extension is not replaced', () => {
    const store = new WorkbookDocumentStore(
      items({ filter: '<filterColumn colId="1"><extLst/></filterColumn>' })
    );
    expect(refusal(store, set(NAME, ['pear']))?.code).toBe('table-unverified');
  });

  test('a protected sheet refuses every filter op and answers both readers', () => {
    for (const flag of ['sheet="1" autoFilter="0"', 'sheet="1"']) {
      const options = { filter: PEAR, protection: `<sheetProtection ${flag}/>` };
      const store = new WorkbookDocumentStore(items(options));
      for (const op of [set(NAME, ['pear']), clear(), reapply, ...REMOVALS.map((f) => f('Items'))])
        expect(refusal(store, op)?.code).toBe('locked');
      const open = new WorkbookDocumentStore(items({ filter: PEAR }));
      const target = { sheet: 'Data', table: 'Items' };
      const list = store.tableFilterItems({ ...target, column: NAME });
      expect(list).toMatchObject({ ok: true, value: { total: 4, criterion: 'values' } });
      expect(list).toEqual(open.tableFilterItems({ ...target, column: NAME }));
      expect(reasons(store)).toEqual([[4, 'stored', [NAME]]]);
    }
  });

  test('a missing worksheet name is refused by every op and reader', () => {
    const store = new WorkbookDocumentStore(items());
    const target = { table: 'Items' } as unknown as { sheet: string; table: string };
    const ops: Op[] = [
      { op: 'createTable', ...target, name: 'Next', ref: 'E1:E2', hasHeaders: true },
      { op: 'resizeTable', ...target, ref: 'A1:C5' },
      { op: 'appendTableRows', ...target, count: 1 },
      { op: 'renameTable', ...target, name: 'Next' },
      { op: 'setTableFilter', ...target, column: NAME, values: ['pear'] },
      { op: 'clearTableFilter', ...target },
      { op: 'reapplyTableFilter', ...target },
    ];
    for (const op of ops) expect([op.op, refusal(store, op)?.code]).toEqual([op.op, 'bad-value']);
    for (const sheet of [undefined, null, 1, {}]) {
      const request = { sheet, table: 'Items' } as unknown as typeof target;
      for (const read of [
        store.tableFilterItems({ ...request, column: NAME }),
        store.tableRowVisibility(request),
      ])
        expect(read).toMatchObject({
          ok: false,
          rejection: { code: 'bad-value', subject: 'Items' },
        });
    }
  });

  test('a missing table name is refused by every op and reader', () => {
    const store = new WorkbookDocumentStore(items());
    const target = { sheet: 'Data' } as unknown as { sheet: string; table: string };
    expect(refusal(store, { op: 'reapplyTableFilter', ...target })?.code).toBe('bad-value');
    expect(refusal(store, { op: 'renameTable', ...target, name: 'Next' })?.code).toBe('bad-value');
    for (const read of [
      store.tableFilterItems({ ...target, column: NAME }),
      store.tableRowVisibility(target),
    ])
      expect(read).toMatchObject({ ok: false, rejection: { code: 'bad-value' } });
  });

  test('another table with criteria on the same rows refuses the op', () => {
    const store = new WorkbookDocumentStore(
      items({
        side: '<filterColumn colId="0"><filters><filter val="even"/></filters></filterColumn>',
      })
    );
    expect(refusal(store, set(NAME, ['pear']))).toMatchObject({
      code: 'table-unverified',
      subject: 'Side',
    });
  });

  test('a resize of a table with a sort state in its filter is refused', () => {
    const state = '<sortState ref="A2:C7"><sortCondition ref="B2:B7"/></sortState>';
    const store = new WorkbookDocumentStore(items({ filter: state }));
    expect(
      refusal(store, { op: 'resizeTable', sheet: 'Data', table: 'Items', ref: 'A1:C9' })?.detail
    ).toContain('sort state');
  });
});
