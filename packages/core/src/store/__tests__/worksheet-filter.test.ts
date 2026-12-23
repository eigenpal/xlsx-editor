// The ops of the worksheet filter (change `workbook-table-editing`, task 2.3) on a list of
// payments. The workbook is in `worksheet-filter-helpers.ts`. The expected rows and totals come
// from its literal values, not from the store.

import { beforeEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { xmlPartOf } from '../package/package.ts';
import { child } from '../package/query.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import {
  BANK,
  INVOICE,
  PAYMENT,
  clear,
  done,
  filterXml,
  hidden,
  open,
  reapply,
  reload,
  savedXml,
  set,
  show,
  shown,
  write,
} from './worksheet-filter-helpers.ts';

const work = tableEditWorkTestRecorder();
beforeEach(() => work.reset());

const PART = '/xl/workbook.xml';
const ALL = { payments: ['310', '311', '312', '313'], cents: 368_494 };
const TWO = { payments: ['310', '313'], cents: 231_000 };
const values = (...v: string[]) => v.map((x) => `<filter val="${x}"/>`).join('');
const column = (colId: number, ...v: string[]) =>
  `<filterColumn colId="${colId}"><filters>${values(...v)}</filters></filterColumn>`;

describe('setWorksheetFilter', () => {
  test('shows the payments of the chosen invoices, and writes the criterion and the flags', () => {
    const store = done(open(), set(INVOICE, ['INV-1005']));
    expect(shown(store)).toEqual({ payments: ['313'], cents: 81_000 });
    done(store, set(INVOICE, ['INV-1001', 'INV-1005']));
    expect(shown(store)).toEqual(TWO);
    expect(hidden(store)).toEqual([3, 4]);
    expect(filterXml(store)).toBe(
      `<autoFilter ref="A1:D5">${column(2, 'INV-1001', 'INV-1005')}</autoFilter>`
    );
    // `x:sheetPr` is the first child of `CT_Worksheet` (ECMA-376 Part 1, 18.3.1.99).
    expect(savedXml(store)).toMatch(/<worksheet[^>]*><sheetPr filterMode="1"\/>/);
  });

  test('changes no cell, no row setting, no other part and no defined name', () => {
    const store = open();
    const before = store.package;
    const plain = (xml: string) =>
      xml
        .replace(/<sheetPr[^>]*\/>/, '')
        .replace(/<autoFilter[^>]*\/>|<autoFilter.*?<\/autoFilter>/s, '')
        .replaceAll(' hidden="1"', '');
    const cells = plain(savedXml(store));
    done(store, set(INVOICE, ['INV-1001', 'INV-1005']));
    const after = savedXml(store);
    expect(plain(after)).toBe(cells);
    expect(after).toContain('<row r="1" ht="30" customHeight="1">');
    const changed = [...store.package.parts].filter(([n, p]) => before.parts.get(n) !== p);
    // The workbook has formulas, so a full calculation is due on load (18.2.2).
    expect(changed.map(([n]) => n).sort()).toEqual([PART, BANK]);
    expect(savedXml(store, PART)).toContain('fullCalcOnLoad="1"');
    expect(savedXml(store, PART)).toContain('>Bank!$A$1:$D$5</definedName>');
  });

  test('two columns together show only the records that pass both', () => {
    const store = done(
      open(),
      set(INVOICE, ['INV-1001', 'INV-1005']),
      set(PAYMENT, ['pay-313', 'PAY-311'])
    );
    expect(shown(store)).toEqual({ payments: ['313'], cents: 81_000 });
    expect(filterXml(store)).toBe(
      `<autoFilter ref="A1:D5">${column(1, 'pay-313', 'PAY-311')}${column(2, 'INV-1001', 'INV-1005')}</autoFilter>`
    );
    done(store, clear(PAYMENT));
    expect(shown(store)).toEqual(TWO);
  });

  test('the range can start at any cell, and `colId` counts from its left column', () => {
    const store = done(open({ ref: 'B2:C5' }), set(0, ['PAY-313']));
    // Row 2 is the header of this range, so it always shows.
    expect(hidden(store)).toEqual([3, 4]);
    expect(filterXml(store)).toContain('<filterColumn colId="0">');
  });

  test('keeps the sort state, the button flags and an unknown attribute of the filter', () => {
    const sort = '<sortState ref="A2:D5"><sortCondition ref="B2:B5"/></sortState>';
    const store = open({
      element: `<autoFilter xmlns:u="urn:unknown" ref="A1:D5" u:id="7"><filterColumn colId="2" hiddenButton="1"/>${sort}</autoFilter>`,
    });
    done(store, set(INVOICE, ['INV-1005']), clear());
    const xml = savedXml(store);
    expect(xml).toContain('u:id="7"');
    expect(xml).toContain(`<filterColumn colId="2" hiddenButton="1"/>${sort}</autoFilter>`);
  });
});

describe('the rows that a clear shows', () => {
  test('a row hidden in the file stays hidden, also when it matches', () => {
    const store = open({ rows: { 5: 'hidden="1"' } });
    done(store, set(INVOICE, ['INV-1001', 'INV-1005']));
    expect(hidden(store)).toEqual([3, 4, 5]);
    done(store, clear());
    expect(hidden(store)).toEqual([5]);
    done(store, show);
    expect(hidden(store)).toEqual([]);
  });

  test('a clear restores the sheet as it was, and drops the flag that the filter set', () => {
    const store = open();
    const before = savedXml(store);
    done(store, set(INVOICE, ['INV-1005']), clear());
    expect(savedXml(store)).toBe(before);
    expect(shown(store)).toEqual(ALL);
  });

  test('a filter flag of a file with no criterion stays after a clear', () => {
    const store = open({
      sheetXml: (xml) =>
        xml.replace(/<sheetPr[^>]*\/>|(?=<sheetViews>)/, '<sheetPr filterMode="1"/>'),
    });
    done(store, set(INVOICE, ['INV-1005']), clear());
    expect(savedXml(store)).toContain('<sheetPr filterMode="1"/>');
  });

  test('a clear of one column keeps the rows that the other column hides', () => {
    const store = done(open(), set(PAYMENT, ['PAY-310', 'PAY-311']), set(INVOICE, ['INV-1001']));
    done(store, clear(INVOICE));
    expect(shown(store).payments).toEqual(['310', '311']);
    // A column with no criterion has nothing to clear, so the clear makes no undo step.
    const { revision } = store;
    done(store, clear(0));
    expect(store.revision).toBe(revision);
  });

  test('a reapply follows an edit, and evaluates the criteria of the file', () => {
    const store = done(open({ filter: column(2, 'INV-1001') }), reapply);
    expect(shown(store).payments).toEqual(['310']);
    done(store, write('C3', 'INV-1001'), write('C2', 'INV-1009'));
    expect(shown(store).payments).toEqual(['310']);
    done(store, reapply);
    expect(shown(store).payments).toEqual(['311']);
    done(store, clear());
    expect(shown(store)).toEqual(ALL);
  });
});

describe('history, save and reopen', () => {
  test('undo and redo restore the same worksheet part', () => {
    const store = open();
    const opened = store.package.parts.get(BANK);
    done(store, set(INVOICE, ['INV-1001', 'INV-1005']));
    const filtered = store.package.parts.get(BANK);
    done(store, clear());
    const cleared = store.package.parts.get(BANK);
    for (const part of [filtered, opened]) {
      expect(store.undo().ok).toBe(true);
      expect(store.package.parts.get(BANK)).toBe(part!);
    }
    for (const part of [filtered, cleared]) {
      expect(store.redo().ok).toBe(true);
      expect(store.package.parts.get(BANK)).toBe(part!);
    }
    // The reason of a hidden row survives the history: a clear after an undo still shows it.
    store.undo();
    expect(shown(store)).toEqual(TWO);
    done(store, clear());
    expect(shown(store)).toEqual(ALL);
  });

  test('after a reopen, a clear keeps the hidden payments and the confirmed op shows them', () => {
    const store = reload(done(open(), set(INVOICE, ['INV-1001', 'INV-1005'])));
    expect(shown(store)).toEqual(TWO);
    done(store, clear());
    expect(filterXml(store)).toBe('<autoFilter ref="A1:D5"/>');
    expect(shown(store)).toEqual(TWO);
    done(store, show);
    expect(shown(store)).toEqual(ALL);
    expect(store.undo().ok).toBe(true);
    expect(shown(store)).toEqual(TWO);
    store.redo();
    expect(shown(reload(store))).toEqual(ALL);
  });

  test('the confirmed op clears the criteria and shows every row in one undo step', () => {
    const store = reload(done(open(), set(INVOICE, ['INV-1005'])));
    const before = savedXml(store);
    done(store, show);
    expect(filterXml(store)).toBe('<autoFilter ref="A1:D5"/>');
    expect(shown(store)).toEqual(ALL);
    store.undo();
    expect(savedXml(store)).toBe(before);
  });

  test('a filter and an edit in one transaction apply together, or not at all', () => {
    const store = open();
    const ok = store.transact([write('C3', 'INV-1005'), set(INVOICE, ['INV-1005'])]);
    expect(ok.ok).toBe(true);
    expect(shown(store).payments).toEqual(['311', '313']);
    store.undo();
    const before = store.package;
    expect(store.transact([set(INVOICE, ['INV-1005']), set(3, ['810'])]).ok).toBe(false);
    expect(store.package).toBe(before);
    expect(store.dryRun([set(INVOICE, ['INV-1005'])]).ok).toBe(true);
    expect(shown(store)).toEqual(ALL);
  });
});

describe('a table on other rows', () => {
  const TAG = '<filterColumn colId="0"><filters><filter val="x"/></filters></filterColumn>';
  const book = () =>
    open({
      after: row(8, [c('A8', 'Tag')]) + row(9, [c('A9', 'x')]) + row(10, [c('A10', 'y')]),
      tables: [['A8:A10', '']],
    });
  const tag = (values: string[]) =>
    ({ op: 'setTableFilter', sheet: 'Bank', table: 'Side0', column: 1, values }) as const;
  const untag = { op: 'clearTableFilter', sheet: 'Bank', table: 'Side0' } as const;

  test('each filter shows only its own rows, and the flag stays for the last one', () => {
    for (const first of ['sheet', 'table'] as const) {
      const store = done(book(), set(INVOICE, ['INV-1005']), tag(['x']));
      expect(hidden(store)).toEqual([2, 3, 4, 10]);
      done(store, first === 'sheet' ? clear() : untag);
      expect(hidden(store)).toEqual(first === 'sheet' ? [10] : [2, 3, 4]);
      expect(savedXml(store)).toContain('filterMode="1"');
      done(store, first === 'sheet' ? untag : clear());
      expect(hidden(store)).toEqual([]);
      expect(savedXml(store)).not.toContain('filterMode');
    }
  });

  test('a table made beside the filtered rows does not stop a full clear', () => {
    const store = open({ cells: { D2: c('D2', 1500, { s: 2 }) + c('F2', 'Tag') } });
    done(store, write('F3', 'x'), set(INVOICE, ['INV-1005']), {
      op: 'createTable',
      sheet: 'Bank',
      ref: 'F2:F3',
      name: 'Beside',
      hasHeaders: true,
    });
    expect(store.transact([reapply]).ok).toBe(false);
    // The table cannot filter the rows either, while the worksheet filter has a criterion.
    const own = store.transact([
      { op: 'setTableFilter', sheet: 'Bank', table: 'Beside', column: 1, values: ['x'] },
    ]);
    expect(own.ok ? undefined : own.rejection.detail).toBe(
      'a worksheet filter controls the same rows'
    );
    done(store, clear());
    expect(shown(store)).toEqual(ALL);
  });

  test('criteria of the table in the file do not stop the worksheet filter', () => {
    const store = open({
      after:
        row(8, [c('A8', 'Tag')]) + row(9, [c('A9', 'x')]) + row(10, [c('A10', 'y')], 'hidden="1"'),
      tables: [['A8:A10', TAG]],
    });
    done(store, set(INVOICE, ['INV-1005']), clear());
    expect(hidden(store)).toEqual([10]);
  });
});

describe('work', () => {
  const visits = (ref: string) => {
    const store = open({ ref });
    work.reset();
    done(store, set(INVOICE, ['INV-1001', 'INV-1005'], true));
    const { filterRows, filterKeyCells, filterRowsChanged, filterOutputRows } = work.snapshot();
    return { filterRows, filterKeyCells, filterRowsChanged, filterOutputRows, rows: hidden(store) };
  };

  test('a range of the whole grid costs the same as the range of the list', () => {
    const expected = {
      filterRows: 4,
      filterKeyCells: 4,
      filterRowsChanged: 2,
      filterOutputRows: 0,
      rows: [3, 4],
    };
    expect(visits('A1:D5')).toEqual(expected);
    expect(visits('A1:D1048576')).toEqual(expected);
  });

  test('blank records of the range hide with their own rows, and a clear drops those rows', () => {
    const store = open({ ref: 'A1:D8' });
    const before = savedXml(store);
    done(store, set(INVOICE, ['INV-1005']));
    expect(hidden(store)).toEqual([2, 3, 4, 6, 7, 8]);
    done(store, clear());
    expect(savedXml(store)).toBe(before);
  });

  test('more than 100,000 stored rows refuse a criterion, and never a full clear', () => {
    let rows = '';
    for (let r = 6; r <= 100_001; r += 1) rows += `<row r="${r}"/>`;
    const store = open({ ref: 'A1:D1048576', after: rows });
    done(store, set(INVOICE, ['INV-1005'], true));
    done(store, {
      op: 'setCellValue',
      sheet: 'Bank',
      ref: 'C100002',
      value: { type: 'string', value: 'INV-1005' },
    });
    const refused = store.transact([reapply]);
    expect(refused.ok ? undefined : refused.rejection.code).toBe('range-too-large');
    done(store, clear());
    expect(shown(store)).toEqual(ALL);
  });
});

test('a worksheet with a prefix and rows without numbers keeps its form', () => {
  const store = open({
    sheetXml: (xml) =>
      xml
        .replaceAll(/<(\/?)([a-zA-Z])/g, '<$1x:$2')
        .replace(' xmlns="', ' xmlns:x="')
        .replaceAll(/<x:row r="\d+"/g, '<x:row'),
  });
  done(store, set(INVOICE, ['INV-1001', 'INV-1005']));
  const xml = savedXml(store);
  expect(xml).toContain('<x:sheetPr filterMode="1"/>');
  expect(xml).toContain('<x:filters><x:filter val="INV-1001"/>');
  expect(hidden(store)).toEqual([3, 4]);
  const root = xmlPartOf(store.package, BANK)!.root;
  expect(root.children[0]).toBe(child(root, 'x:sheetPr')!);
  expect(shown(new WorkbookDocumentStore(store.package))).toEqual(TWO);
});
