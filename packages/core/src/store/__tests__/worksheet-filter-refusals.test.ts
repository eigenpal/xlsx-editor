// What the ops of the worksheet filter refuse (change `workbook-table-editing`, task 2.3). Each
// refusal leaves the package object, the revision and the history as they were
// (`worksheet-filter-helpers.ts`, `refusal`).

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import type { WorkbookOp } from '../store/ops.ts';
import {
  AMOUNT,
  INVOICE,
  clear,
  done,
  filterXml,
  hidden,
  open,
  reapply,
  refusal,
  set,
  show,
  type BankOptions,
} from './worksheet-filter-helpers.ts';

const PICK = set(INVOICE, ['INV-1005']);
const EVERY = [PICK, clear(), reapply, show];
const CRITERION =
  '<filterColumn colId="2"><filters><filter val="INV-1005"/></filters></filterColumn>';

/** Every op is refused with `code`, and names `subject`. */
function refusesEvery(o: BankOptions, code: string, subject?: string) {
  for (const op of EVERY) {
    const r = refusal(open(o), op);
    expect([op.op, r.code, r.subject]).toEqual([op.op, code, subject]);
  }
}

describe('a filter that no op uses', () => {
  const unverified: readonly (readonly [string, BankOptions, string])[] = [
    ['an unreadable range', { ref: 'A1:D5 F1:G5' }, 'Bank'],
    ['no range', { element: '<autoFilter/>' }, 'Bank'],
    ['a table inside the range', { tables: [['D5:D7', '']] }, 'Bank'],
    ['a column outside the range', { filter: '<filterColumn colId="4"/>' }, 'Bank'],
    [
      'two criteria of one column',
      { filter: '<filterColumn colId="1"/><filterColumn colId="1"/>' },
      'Bank',
    ],
    ['a header row only', { ref: 'A1:D1' }, 'Bank!A1:D1'],
    ['an extension list', { filter: '<extLst><ext uri="u"/></extLst>' }, 'Bank!A1:D5'],
    [
      'two filters',
      { element: '<autoFilter ref="A1:D5"/><autoFilter ref="A1:B5"/>' },
      'Bank!A1:D5',
    ],
    [
      'a wrapped filter beside the plain one',
      {
        element:
          '<autoFilter ref="A1:D5"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback><autoFilter ref="A1:B5"/></mc:Fallback></mc:AlternateContent>',
      },
      'Bank!A1:D5',
    ],
  ];
  for (const [name, o, subject] of unverified)
    test(name, () => refusesEvery(o, 'table-unverified', subject));

  test('a worksheet with no filter', () => {
    refusesEvery({ element: '' }, 'table-unknown', 'Bank');
    expect(refusal(open({ element: '' }), PICK).about).toEqual({ kind: 'filter', name: 'Bank' });
  });

  test('a protected sheet, also when its protection permits filters', () => {
    refusesEvery({ protection: '<sheetProtection sheet="1" autoFilter="0"/>' }, 'locked');
  });

  test('a table that the worksheet does not list', () => {
    const o: BankOptions = {
      after: row(8, [c('A8', 'Tag')]) + row(9, [c('A9', 'x')]),
      tables: [['A8:A9', '']],
      sheetXml: (xml) => xml.replace(/<tableParts.*<\/tableParts>/s, ''),
    };
    refusesEvery(o, 'table-unverified', 'Bank');
  });

  test('two rows with one number', () => {
    refusesEvery({ after: row(4, [c('A4', 1)]) }, 'invalid-sheet', 'Bank');
  });

  test('a worksheet that does not exist, or is not named by a text', () => {
    for (const op of EVERY) {
      expect(refusal(open(), { ...op, sheet: 'Cash' }).code).toBe('unknown-sheet');
      const { sheet: _sheet, ...unnamed } = op;
      expect(refusal(open(), unnamed as unknown as WorkbookOp).code).toBe('bad-value');
    }
  });
});

describe('the input of an op', () => {
  test('a column outside the range, and values that are not texts', () => {
    const store = open();
    expect(refusal(store, set(4, ['x']))).toMatchObject({
      code: 'table-unknown',
      subject: 'Bank!A1:D5[#4]',
    });
    expect(refusal(store, clear(-1)).code).toBe('table-unknown');
    for (const colId of [1.5, Number.NaN, '1', null]) {
      expect(refusal(store, set(colId as number, ['x'])).code).toBe('bad-value');
      expect(refusal(store, { ...clear(), colId } as WorkbookOp).code).toBe('bad-value');
    }
    for (const values of ['x', [''], [810], null])
      expect(refusal(store, set(INVOICE, values as string[])).code).toBe('bad-value');
    expect(refusal(store, set(INVOICE, ['x'], 1 as unknown as boolean)).code).toBe('bad-value');
  });

  test('showing the hidden rows needs its confirmation', () => {
    const store = open({ rows: { 3: 'hidden="1"' } });
    const op = { op: 'showWorksheetFilterRows', sheet: 'Bank' } as unknown as WorkbookOp;
    expect(refusal(store, op).code).toBe('table-destructive');
    expect(hidden(store)).toEqual([3]);
  });
});

describe('the cells of a filtered column', () => {
  test('a number, a date and a formula are refused with their cell', () => {
    expect(refusal(open(), set(AMOUNT, ['810']))).toMatchObject({
      code: 'table-unverified',
      subject: 'Bank!D2',
    });
    expect(refusal(open(), set(0, ['x'])).subject).toBe('Bank!A2');
    const formula = open({ cells: { C4: c('C4', 'INV-1004', { t: 'str', f: '"INV-1004"' }) } });
    expect(refusal(formula, PICK).subject).toBe('Bank!C4');
    // A column that no criterion names can hold numbers and formulas.
    expect(hidden(done(formula, set(1, ['PAY-313'])))).toEqual([2, 3, 4]);
  });

  test('a result of an array formula has no formula of its own, and is refused', () => {
    // The master in B2 also fills C2:C5 (`x:f/@ref`, `CT_CellFormula`, 18.3.1.40).
    const array = '<c r="B2" t="str"><f t="array" ref="B2:C5">Invoices!A2:B5</f><v>PAY-310</v></c>';
    expect(refusal(open({ cells: { B2: array } }), PICK)).toMatchObject({
      code: 'table-overlap',
      subject: 'Bank!B2:C5',
    });
  });

  test('a merged range over two records is refused, and one inside a record is not', () => {
    const r = refusal(open({ merges: ['C3:C4'] }), PICK);
    expect([r.code, r.about]).toEqual([
      'table-overlap',
      { kind: 'merged-range', name: 'Bank!C3:C4' },
    ]);
    for (const merge of ['C3:D3', 'A3:A4', 'C7:C9'])
      expect(hidden(done(open({ merges: [merge] }), PICK))).toEqual([2, 3, 4]);
  });

  test('a merge after the filter does not stop a full clear', () => {
    const store = done(open(), PICK, {
      op: 'clearValues',
      sheet: 'Bank',
      ref: 'C4',
    });
    done(store, { op: 'mergeCells', sheet: 'Bank', ref: 'C3:C4' } as WorkbookOp);
    expect(refusal(store, reapply).code).toBe('table-overlap');
    expect(hidden(done(store, clear()))).toEqual([]);
  });

  test('more blank records than one edit can hide', () => {
    expect(refusal(open({ ref: 'A1:D1048576' }), PICK).code).toBe('range-too-large');
  });
});

describe('criteria that the store does not evaluate', () => {
  const custom =
    '<filterColumn colId="3"><customFilters><customFilter operator="greaterThan" val="900"/></customFilters></filterColumn>';

  test('stop a set and a reapply, and a clear removes them', () => {
    const store = open({ filter: custom, rows: { 3: 'hidden="1"' } });
    expect(refusal(store, PICK)).toMatchObject({
      code: 'table-unverified',
      subject: 'Bank!A1:D5[D]',
    });
    expect(refusal(store, reapply).code).toBe('table-unverified');
    done(store, clear(AMOUNT));
    expect(filterXml(store)).toBe('<autoFilter ref="A1:D5"/>');
    // The file hid row 3, and it does not say why.
    expect(hidden(store)).toEqual([3]);
  });

  test('stay when they hold unknown content', () => {
    const filter = CRITERION.replace('<filters>', '<filters xmlns:u="urn:u" u:note="1">');
    for (const op of EVERY) expect(refusal(open({ filter }), op).code).toBe('table-unverified');
  });
});

describe('the rows of a table or of an outline group', () => {
  test('a table beside the records is refused, except for a full clear', () => {
    const o: BankOptions = {
      cells: { D2: c('D2', 1500) + c('F2', 'Tag'), D3: c('D3', 374.94) + c('F3', 'x') },
      tables: [['F2:F3', '']],
    };
    for (const op of [PICK, reapply, show]) {
      const r = refusal(open(o), op);
      expect([r.code, r.about]).toEqual(['table-overlap', { kind: 'table', name: 'Side0' }]);
    }
    const filter = `<filterColumn colId="1"><filters><filter val="PAY-310"/></filters></filterColumn>${CRITERION}`;
    const store = open({ ...o, filter });
    expect(refusal(store, clear(INVOICE)).code).toBe('table-overlap');
    done(store, clear());
    expect(filterXml(store)).toBe('<autoFilter ref="A1:D5"/>');
  });

  test('a hidden row of an outline group is not shown', () => {
    const store = open({ rows: { 3: 'hidden="1"', 4: 'hidden="1" outlineLevel="1"' } });
    expect(refusal(store, show)).toMatchObject({
      code: 'table-unverified',
      about: { kind: 'outline-group', name: 'Bank!4:4' },
    });
    expect(hidden(store)).toEqual([3, 4]);
  });
});
