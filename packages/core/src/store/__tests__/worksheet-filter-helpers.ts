// The workbook of the worksheet filter tests (change `workbook-table-editing`, task 2.3).
//
// The sheet `Bank` is a list of payments, `A1:D5`, with the filter of the worksheet
// (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) and no table. Its columns are a
// date, a payment, an invoice and an amount. The sheet `Invoices` holds formulas and no reference
// to `Bank`. The defined name `_xlnm._FilterDatabase` (18.2.5) names the range. All data is made up.

import { expect } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import { saveXlsx } from '../package-write/save.ts';
import {
  canonicalPackageFingerprint,
  readXlsx,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { attr } from '../package/query.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import type { WorksheetFilterOp } from '../table-edit/worksheet-filter-ops.ts';
import { TABLE_REL } from './table-edit-helpers.ts';
import { tableXml } from './table-edit-filter-helpers.ts';

export const BANK = '/xl/worksheets/sheet1.xml';
export const PAYMENT = 1;
export const INVOICE = 2;
export const AMOUNT = 3;

/** Paid on, payment, invoice, amount of rows 2 to 5. */
export const PAYMENTS = [
  [46356, 'PAY-310', 'INV-1001', 1500],
  [46356, 'PAY-311', 'INV-1003', 374.94],
  [46356, 'PAY-312', 'INV-1004', 1000],
  [46356, 'PAY-313', 'INV-1005', 810],
] as const;

export interface BankOptions {
  /** `x:autoFilter/@ref`, and the range of the table `List`. */
  readonly ref?: string;
  /** The content of `x:autoFilter`. */
  readonly filter?: string;
  /** The whole filter element, in place of the one of `ref` and `filter`. */
  readonly element?: string;
  /** `x:sheetProtection`. */
  readonly protection?: string;
  /** The attributes of one-based rows. */
  readonly rows?: Readonly<Record<number, string>>;
  /** A cell of `Bank` in place of the one of the list, by its reference. */
  readonly cells?: Readonly<Record<string, string>>;
  /** Rows after the list. */
  readonly after?: string;
  readonly merges?: readonly string[];
  /** Tables of `Bank`: the range and the content of its `x:autoFilter`. */
  readonly tables?: readonly (readonly [ref: string, filter: string])[];
  readonly sheetXml?: (xml: string) => string;
  /** The list is the table `List` with the column names of row 1, and the sheet has no filter. */
  readonly asTable?: boolean;
  /** Changes the saved parts, by name without the leading `/`. */
  readonly files?: (files: Record<string, string>) => void;
  /** A formula of `Invoices!E1`. */
  readonly other?: string;
  /** The cells that the hidden name of the filter names, such as `$A$1:$D$8`. */
  readonly filterName?: string;
  /** Defined names after the one of the filter. */
  readonly names?: string;
}

export function bank(o: BankOptions = {}): XlsxPackage {
  const cell = (ref: string, plain: string) => o.cells?.[ref] ?? plain;
  const names = ['Paid on', 'Payment', 'Invoice', 'Amount'];
  const rows = [
    row(
      1,
      names.map((n, i) => c(`${'ABCD'[i]}1`, n)),
      'ht="30" customHeight="1"'
    ),
    ...PAYMENTS.map(([paid, payment, invoice, amount], i) => {
      const r = i + 2;
      return row(
        r,
        [
          cell(`A${r}`, c(`A${r}`, paid, { s: 1 })),
          cell(`B${r}`, c(`B${r}`, payment)),
          cell(`C${r}`, c(`C${r}`, invoice)),
          cell(`D${r}`, c(`D${r}`, amount, { s: 2 })),
        ],
        o.rows?.[r]
      );
    }),
    o.after ?? '',
  ];
  const tables = o.asTable ? [[o.ref ?? 'A1:D5', o.filter ?? ''] as const] : (o.tables ?? []);
  const bytes = buildXlsx({
    styles: {
      cellXfs: [
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
        '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
    definedNames:
      `<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Bank!${o.filterName ?? '$A$1:$D$5'}</definedName>` +
      (o.names ?? ''),
    sheets: [
      {
        name: 'Bank',
        rows: rows.join(''),
        merges: o.merges ?? [],
        beforeMerges:
          (o.protection ?? '') +
          (o.asTable
            ? ''
            : (o.element ??
              `<autoFilter ref="${o.ref ?? 'A1:D5'}">${o.filter ?? ''}</autoFilter>`)),
        ...(tables.length > 0
          ? {
              afterPageSetup: `<tableParts count="${tables.length}">${tables
                .map((_, i) => `<tablePart r:id="rIdT${i}"/>`)
                .join('')}</tableParts>`,
              rels: tables.map((_, i) => [`rIdT${i}`, TABLE_REL, `../tables/t${i}.xml`] as const),
            }
          : {}),
      },
      {
        name: 'Invoices',
        rows:
          row(1, [
            c('A1', 'Invoice'),
            c('B1', 'Total'),
            c('C1', 'Paid'),
            o.other === undefined ? '' : c('E1', 1, { f: o.other }),
          ]) +
          row(2, [c('A2', 'INV-1001'), c('B2', 1500), c('C2', 1500, { f: 'B2' })]) +
          row(3, [c('C3', 1500, { f: 'SUM(C2:C2)' })]),
      },
    ],
    extraParts: tables.map(([ref, filter], i) => [
      `xl/tables/t${i}.xml`,
      TABLE_CONTENT_TYPE,
      strToU8(
        o.asTable
          ? tableXml(i + 1, 'List', ref, filter, names)
          : tableXml(i + 1, `Side${i}`, ref, filter, ['Tag'])
      ),
    ]),
  });
  const zip = unzipSync(bytes);
  const name = BANK.slice(1);
  if (o.sheetXml) zip[name] = strToU8(o.sheetXml(strFromU8(zip[name]!)));
  if (o.files) {
    const files = Object.fromEntries(Object.entries(zip).map(([k, v]) => [k, strFromU8(v)]));
    o.files(files);
    return read(
      zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])))
    );
  }
  return read(zipSync(zip));
}

function read(bytes: Uint8Array): XlsxPackage {
  const result = readXlsx(bytes);
  if (!result.ok) throw new Error(JSON.stringify(result.error));
  return result.pkg;
}

export const open = (o: BankOptions = {}) => new WorkbookDocumentStore(bank(o));
export const reload = (store: WorkbookDocumentStore) =>
  new WorkbookDocumentStore(read(saveXlsx(store.package)));

export const set = (colId: number, values: string[], blank?: boolean): WorksheetFilterOp => ({
  op: 'setWorksheetFilter',
  sheet: 'Bank',
  colId,
  values,
  ...(blank === undefined ? {} : { blank }),
});
export const clear = (colId?: number): WorksheetFilterOp => ({
  op: 'clearWorksheetFilter',
  sheet: 'Bank',
  ...(colId === undefined ? {} : { colId }),
});
export const reapply: WorksheetFilterOp = { op: 'reapplyWorksheetFilter', sheet: 'Bank' };
export const show: WorksheetFilterOp = {
  op: 'showWorksheetFilterRows',
  sheet: 'Bank',
  confirm: 'show-hidden-rows',
};
export const write = (ref: string, value: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref,
  value: { type: 'string', value },
});

export function done(store: WorkbookDocumentStore, ...ops: WorkbookOp[]): WorkbookDocumentStore {
  for (const op of ops) {
    const r = store.transact([op]);
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  }
  return store;
}

/** The refusal of `op`, which must leave the package object, the revision and the history. */
export function refusal(store: WorkbookDocumentStore, op: WorkbookOp): OpRejection {
  const before = store.package;
  const print = canonicalPackageFingerprint(before);
  const { revision, canUndo } = store;
  const r = store.transact([op]);
  if (r.ok) throw new Error(`${op.op} applied`);
  expect(store.package).toBe(before);
  expect(canonicalPackageFingerprint(store.package)).toBe(print);
  expect([store.revision, store.canUndo]).toEqual([revision, canUndo]);
  return r.rejection;
}

/** The one-based hidden rows of `Bank`. */
export function hidden(store: WorkbookDocumentStore): number[] {
  const rows = sheetIndex(xmlPartOf(store.package, BANK)!).rows;
  return [...rows]
    .filter(([, el]) => attr(el, 'hidden') === '1')
    .map(([r]) => r + 1)
    .sort((a, b) => a - b);
}

/** The payments that show, and their total in cents. */
export function shown(store: WorkbookDocumentStore) {
  const skip = new Set(hidden(store));
  const list = PAYMENTS.filter((_, i) => !skip.has(i + 2));
  return {
    payments: list.map((p) => p[1].slice(4)),
    cents: list.reduce((sum, p) => sum + Math.round(p[3] * 100), 0),
  };
}

export const savedXml = (store: WorkbookDocumentStore, part = BANK) =>
  strFromU8(unzipSync(saveXlsx(store.package))[part.slice(1)]!);
export const filterXml = (store: WorkbookDocumentStore) =>
  savedXml(store).match(/<autoFilter[^>]*\/>|<autoFilter.*?<\/autoFilter>/s)?.[0];
