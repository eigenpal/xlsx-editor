// The filter flag of a reopened worksheet (change `workbook-table-editing`, task 2.3):
// `x:sheetPr/@filterMode` (`CT_SheetPr`, ECMA-376 Part 1, 18.3.1.82) says whether "one or more
// autofilters or advanced filters" are on. A clear of the last criterion of the file removes it,
// unless the file shows another reason for it. Each expected text is of the saved worksheet.

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import * as list from './worksheet-filter-helpers.ts';
import * as items from './table-edit-filter-helpers.ts';

const { BANK, INVOICE, PAYMENT, done, hidden, open, reload, savedXml, shown } = list;

const column = (colId: number, value: string) =>
  `<filterColumn colId="${colId}"><filters><filter val="${value}"/></filters></filterColumn>`;
const FLAG = '<sheetPr filterMode="1"/>';
const withProps = (props: string) => (xml: string) =>
  xml.replace(/<sheetPr\b[^>]*\/>/, '').replace(/(<worksheet[^>]*>)/, `$1${props}`);
const propsOf = (xml: string) => xml.match(/<sheetPr\b[^>]*>/)?.[0];
const flag = (store: WorkbookDocumentStore) => propsOf(savedXml(store));

/** A statement with a criterion and the filter flag in the file. Rows 3 to 5 are hidden. */
const filtered = (o: list.BankOptions = {}) =>
  open({
    filter: column(INVOICE, 'INV-1001'),
    rows: { 3: 'hidden="1"', 4: 'hidden="1"', 5: 'hidden="1"' },
    sheetXml: withProps(FLAG),
    ...o,
  });

describe('a worksheet filter of the file', () => {
  test('filter, save, reopen, clear, show and save leave no flag, criterion or hidden row', () => {
    const store = reload(done(open(), list.set(INVOICE, ['INV-1001', 'INV-1005'])));
    expect(flag(store)).toContain('filterMode="1"');
    done(store, list.clear());
    expect(savedXml(store)).not.toContain('filterMode');
    // The file does not say why these rows are hidden, so the clear keeps them.
    expect(hidden(store)).toEqual([3, 4]);
    done(store, list.show);
    const again = reload(store);
    expect(savedXml(again)).not.toContain('filterMode');
    expect(list.filterXml(again)).toBe('<autoFilter ref="A1:D5"/>');
    expect(shown(again).payments).toEqual(['310', '311', '312', '313']);
  });

  test('a clear and the confirmed op each change the flag in one undo step', () => {
    for (const op of [list.clear(), list.clear(INVOICE), list.show]) {
      const store = filtered();
      const part = store.package.parts.get(BANK);
      const before = savedXml(store);
      done(store, op);
      const after = savedXml(store);
      expect(flag(store)).toBe('<sheetPr/>');
      expect(store.undo().ok).toBe(true);
      expect(store.canUndo).toBe(false);
      expect(store.package.parts.get(BANK)).toBe(part!);
      expect(savedXml(store)).toBe(before);
      expect(store.redo().ok).toBe(true);
      expect(savedXml(store)).toBe(after);
      expect(savedXml(reload(store))).toBe(after);
    }
  });

  test('a changed criterion keeps the flag, and its clear removes it', () => {
    const store = done(filtered(), list.set(INVOICE, ['INV-1005']), list.set(PAYMENT, ['PAY-313']));
    expect(flag(store)).toBe(FLAG);
    done(store, list.clear(INVOICE));
    expect(flag(store)).toBe(FLAG);
    done(store, list.clear(PAYMENT));
    expect(flag(store)).toBe('<sheetPr/>');
    done(store, list.set(INVOICE, ['INV-1005']));
    expect(flag(store)).toBe(FLAG);
    done(store, list.clear());
    expect(flag(store)).toBe('<sheetPr/>');
  });

  test('the other sheet properties and a row hidden outside the list stay', () => {
    const props =
      '<sheetPr xmlns:u="urn:unknown" codeName="One" u:filterMode="1" filterMode="true"><tabColor rgb="FF00FF00"/></sheetPr>';
    const store = done(
      filtered({ sheetXml: withProps(props), after: row(9, [c('A9', 'Note')], 'hidden="1"') }),
      list.show
    );
    expect(savedXml(store)).toContain(props.replace(' filterMode="true"', ''));
    expect(hidden(store)).toEqual([9]);
  });

  test('a missing flag and an explicit false stay as they are', () => {
    for (const props of ['', '<sheetPr codeName="One"/>', '<sheetPr filterMode="0"/>']) {
      const store = done(filtered({ sheetXml: withProps(props) }), list.clear());
      expect(flag(store)).toBe(props === '' ? undefined : props);
    }
  });

  test('a refused clear and a dry run change nothing', () => {
    const locked = filtered({ protection: '<sheetProtection sheet="1"/>' });
    expect(list.refusal(locked, list.clear()).code).toBe('locked');
    const unknown = filtered({
      filter: column(INVOICE, 'INV-1001').replace('<filters>', '<filters xmlns:u="urn:u" u:a="1">'),
    });
    expect(list.refusal(unknown, list.clear()).code).toBe('table-unverified');
    for (const store of [locked, unknown]) expect(flag(store)).toBe(FLAG);
    const store = filtered();
    expect(store.dryRun([list.clear()]).ok).toBe(true);
    expect(store.transact([list.clear(), list.set(9, ['x'])]).ok).toBe(false);
    expect(flag(store)).toBe(FLAG);
    done(store, list.clear());
    expect(flag(store)).toBe('<sheetPr/>');
  });
});

describe('another reason for the flag', () => {
  const name = (n: string, text: string, scope = ' localSheetId="0"') =>
    `<definedName name="${n}"${scope} hidden="1">${text}</definedName>`;

  test('a sign of an advanced filter keeps the flag (18.2.5)', () => {
    const cases: list.BankOptions[] = [
      { names: name('_xlnm.Criteria', 'Bank!$F$1:$F$2') },
      { names: name('_xlnm.Extract', 'Bank!$H$1:$K$1') },
      { names: name('_xlnm.criteria', 'Bank!$F$1:$F$2', '') },
      { filterName: '$A$1:$D$8' },
      { filterName: '#REF!' },
      { names: name('_xlnm._FilterDatabase', 'Invoices!$A$1:$D$5') },
    ];
    for (const o of cases) {
      const store = done(filtered(o), list.clear());
      expect(flag(store)).toBe(FLAG);
      expect(list.filterXml(store)).toBe('<autoFilter ref="A1:D5"/>');
      expect(flag(done(filtered(o), list.show))).toBe(FLAG);
    }
  });

  test('a name of another sheet, or another name, is no sign', () => {
    const names =
      name('_xlnm.Criteria', 'Invoices!$F$1:$F$2', ' localSheetId="1"') +
      name('_xlnm.Print_Area', 'Bank!$A$1:$D$5') +
      name('Criteria', 'Bank!$A$1:$D$5');
    expect(flag(done(filtered({ names }), list.clear()))).toBe('<sheetPr/>');
  });

  test('a sheet name with a quote matches the name of its filter', () => {
    const store = filtered({
      files: (files) => {
        const book = files['xl/workbook.xml']!;
        files['xl/workbook.xml'] = book
          .replace('name="Bank"', 'name="Bank\'s list"')
          .replace('>Bank!', ">'Bank''s list'!");
      },
    });
    done(store, { op: 'clearWorksheetFilter', sheet: "Bank's list" });
    expect(flag(store)).toBe('<sheetPr/>');
  });

  test('the criteria of a table on other rows keep the flag until they clear', () => {
    const untag: WorkbookOp = { op: 'clearTableFilter', sheet: 'Bank', table: 'Side0' };
    const book = () =>
      filtered({
        after: row(8, [c('A8', 'Tag')]) + row(9, [c('A9', 'x')]) + row(10, [c('A10', 'y')]),
        tables: [['A8:A10', column(0, 'x')]],
      });
    for (const [first, last] of [
      [list.clear(), untag],
      [untag, list.clear()],
    ] as const) {
      const store = done(book(), first);
      expect(flag(store)).toBe(FLAG);
      done(store, last);
      expect(flag(store)).toBe('<sheetPr/>');
    }
  });

  test('an op that removes no criterion keeps the flag', () => {
    const store = filtered({ filter: '' });
    done(store, list.clear(), list.reapply, list.show);
    expect(hidden(store)).toEqual([]);
    expect(flag(store)).toBe(FLAG);
  });
});

describe('a table filter of the file', () => {
  const propsXml = (store: WorkbookDocumentStore) => propsOf(items.sheet(store.package));
  const book = (o: items.Options = {}) =>
    new WorkbookDocumentStore(items.items({ filter: items.PEAR, sheetXml: withProps(FLAG), ...o }));

  test('a clear removes the flag, keeps the hidden rows, and undoes in one step', () => {
    for (const op of [items.clear(), items.show]) {
      const store = done(book(), op);
      expect(items.hidden(store.package)).toEqual(op === items.show ? [] : [4]);
      expect(propsXml(store)).toBe('<sheetPr/>');
      const again = new WorkbookDocumentStore(items.reload(store.package));
      expect(propsXml(again)).toBe('<sheetPr/>');
      expect(store.undo().ok).toBe(true);
      expect(propsXml(store)).toBe(FLAG);
      expect(store.redo().ok).toBe(true);
      expect(propsXml(store)).toBe('<sheetPr/>');
    }
  });

  test('an extension list of any filter of the sheet keeps the flag', () => {
    const ext = '<extLst><ext uri="{0}"/></extLst>';
    expect(propsXml(done(book({ filter: items.PEAR + ext }), items.clear()))).toBe(FLAG);
    expect(propsXml(done(book({ side: ext }), items.clear()))).toBe(FLAG);
    expect(propsXml(done(book({ side: '' }), items.clear()))).toBe('<sheetPr/>');
  });
});
