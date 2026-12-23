// The workbook and the ops of the table filter tests (change `workbook-table-editing`, task 2.3).
//
// The table `Items` is `Data!A1:C7` (`CT_Table`, ECMA-376 Part 1, 18.5.1.2) with its
// `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2) over the same range. Records, by `Id`: 1 `pear` 5;
// 2 `Apple` 3; 3 `apple` 5, hidden in the file (`x:row/@hidden`, `CT_Row`, 18.3.1.73); 4 `Fig`
// with no `Qty`; 5 with no `Name`; 6 `plum` 2. A filter writes `x:filterColumn`
// (`CT_FilterColumn`, 18.3.2.7) with `x:filters` (`CT_Filters`, 18.3.2.8) of `x:filter`
// (`CT_Filter`, 18.3.2.6), whose `@val` is an `ST_Xstring` (22.9.2.19).

import { expect } from 'bun:test';
import { strFromU8, unzipSync, zipSync } from 'fflate';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import {
  canonicalPackageFingerprint,
  readXlsx,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { attr } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { TABLE_REL, sheetPart } from './table-edit-helpers.ts';

const enc = new TextEncoder();
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

export const ID = 1;
export const NAME = 2;
export const QTY = 3;

export interface Options {
  /** `x:autoFilter` content of `Items`. */
  readonly filter?: string;
  /** Empty data rows below the records: the table and its filter end that many rows lower. */
  readonly extraRows?: number;
  /** The cell `B<r>` of a record, in place of its name. */
  readonly name?: (r: number) => string | undefined;
  /** Rows after the records. */
  readonly afterRows?: string;
  /** `x:sheetProtection`. */
  readonly protection?: string;
  /** The table `Side` at `E1:E7` with this `x:autoFilter` content. */
  readonly side?: string;
  /** `Qty` as the text `odd` or `even` in place of the number. */
  readonly textQty?: boolean;
  /** Rewrites the XML of the worksheet or of the `Items` table part. */
  readonly sheetXml?: (xml: string) => string;
  readonly tableXml?: (xml: string) => string;
}

export const RECORDS: readonly (readonly [number, string | undefined, number | undefined])[] = [
  [1, 'pear', 5],
  [2, 'Apple', 3],
  [3, 'apple', 5],
  [4, 'Fig', undefined],
  [5, undefined, 1],
  [6, 'plum', 2],
];

export const tableXml = (
  id: number,
  name: string,
  ref: string,
  filter: string,
  columns: string[]
) =>
  `<table xmlns="${NS}" id="${id}" name="${name}" displayName="${name}" ref="${ref}">` +
  `<autoFilter ref="${ref}">${filter}</autoFilter><tableColumns count="${columns.length}">` +
  columns.map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`).join('') +
  '</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" ' +
  'showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>';

export function items(o: Options = {}): XlsxPackage {
  const rows = [
    row(1, [c('A1', 'Id'), c('B1', 'Name'), c('C1', 'Qty'), o.side ? c('E1', 'Tag') : '']),
  ];
  RECORDS.forEach(([id, name, qty], i) => {
    const r = i + 2;
    const own = o.name?.(r);
    rows.push(
      row(
        r,
        [
          c(`A${r}`, id),
          own ?? (name === undefined ? '' : c(`B${r}`, name)),
          qty === undefined ? '' : c(`C${r}`, o.textQty ? (qty % 2 ? 'odd' : 'even') : qty),
          o.side ? c(`E${r}`, r % 2 === 0 ? 'even' : 'odd') : '',
        ],
        r === 4 ? 'hidden="1"' : ''
      )
    );
  });
  const last = 7 + (o.extraRows ?? 0);
  const parts: [string, string, Uint8Array][] = [
    [
      'xl/tables/table1.xml',
      TABLE_CONTENT_TYPE,
      enc.encode(tableXml(1, 'Items', `A1:C${last}`, o.filter ?? '', ['Id', 'Name', 'Qty'])),
    ],
  ];
  if (o.side !== undefined)
    parts.push([
      'xl/tables/table2.xml',
      TABLE_CONTENT_TYPE,
      enc.encode(tableXml(2, 'Side', 'E1:E7', o.side, ['Tag'])),
    ]);
  const wb: FixtureWorkbook = {
    sheets: [
      {
        name: 'Data',
        rows: rows.join('') + (o.afterRows ?? ''),
        ...(o.protection ? { beforeMerges: o.protection } : {}),
        afterPageSetup:
          o.side !== undefined
            ? '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/></tableParts>'
            : '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [
          ['rIdT1', TABLE_REL, '../tables/table1.xml'],
          ...(o.side !== undefined ? [['rIdT2', TABLE_REL, '../tables/table2.xml'] as const] : []),
        ],
      },
    ],
    extraParts: parts,
  };
  const zip = unzipSync(buildXlsx(wb));
  const rewrite = (name: string, change?: (xml: string) => string) => {
    if (change) zip[name] = enc.encode(change(strFromU8(zip[name]!)));
  };
  rewrite('xl/worksheets/sheet1.xml', o.sheetXml);
  rewrite('xl/tables/table1.xml', o.tableXml);
  const read = readXlsx(zipSync(zip));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

export type Op = WorkbookOp;
export const set = (column: number, values: string[], blank?: boolean): Op => ({
  op: 'setTableFilter',
  sheet: 'Data',
  table: 'Items',
  column,
  values,
  ...(blank === undefined ? {} : { blank }),
});
export const clear = (column?: number): Op => ({
  op: 'clearTableFilter',
  sheet: 'Data',
  table: 'Items',
  ...(column === undefined ? {} : { column }),
});
export const show: Op = {
  op: 'showTableRows',
  sheet: 'Data',
  table: 'Items',
  confirm: 'show-hidden-rows',
};
export const reapply: Op = { op: 'reapplyTableFilter', sheet: 'Data', table: 'Items' };

/** The one-based hidden rows of `Data`. */
export function hidden(pkg: XlsxPackage): number[] {
  const part = xmlPartOf(pkg, sheetPart(pkg, 'Data'))!;
  const out: number[] = [];
  for (const [r, el] of sheetIndex(part).rows) if (attr(el, 'hidden') === '1') out.push(r + 1);
  return out.sort((a, b) => a - b);
}
export const saved = (pkg: XlsxPackage, name: string) => strFromU8(unzipSync(saveXlsx(pkg))[name]!);
export const table = (pkg: XlsxPackage) => saved(pkg, 'xl/tables/table1.xml');
export const sheet = (pkg: XlsxPackage) => saved(pkg, 'xl/worksheets/sheet1.xml');
export const filterXml = (pkg: XlsxPackage) =>
  table(pkg).match(/<autoFilter[^>]*\/>|<autoFilter.*?<\/autoFilter>/)?.[0];
export function reload(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

export function done(store: WorkbookDocumentStore, ...ops: Op[]): WorkbookDocumentStore {
  for (const op of ops) {
    const r = store.transact([op]);
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  }
  return store;
}
export function refusal(store: WorkbookDocumentStore, op: Op): OpRejection | undefined {
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (r.ok) return undefined;
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return r.rejection;
}
export const reasons = (store: WorkbookDocumentStore) => {
  const r = store.tableRowVisibility({ sheet: 'Data', table: 'Items' });
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return r.value.rows.map((x) => [x.row + 1, x.reason.kind, x.failing] as const);
};

export const PEAR =
  '<filterColumn colId="1"><filters><filter val="pear"/></filters></filterColumn>';
export const resize = (ref: string): Op => ({
  op: 'resizeTable',
  sheet: 'Data',
  table: 'Items',
  ref,
});
export const append = (count: number): Op => ({
  op: 'appendTableRows',
  sheet: 'Data',
  table: 'Items',
  count,
});
export const tableRef = (pkg: XlsxPackage) => table(pkg).match(/<table [^>]* ref="([^"]*)"/)?.[1];
