/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Generic workbooks with one table (x:table, CT_Table, ECMA-376 Part 1, 18.5.1.2). Each formula
// has a stored value that no calculation gives, so a test finds a value that came from the file.
import { buildXlsx, esc, NS_X, REL_BASE } from '../../../../../scripts/fixtures/builder.ts';
import { c, f, row } from './writer-functions';

const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
export const COLUMNS = ['Region', 'Qty', 'Price', 'Amount'];

interface TableOptions {
  readonly name?: string;
  readonly ref?: string;
  readonly attributes?: string;
  readonly columns?: readonly string[];
  readonly filter?: string;
  /** The complete children of x:table, in place of the filter and the columns. */
  readonly content?: string;
  readonly id?: number;
}

export function tableXml(options: TableOptions = {}) {
  const { name = 'Orders', columns = COLUMNS, id = 1 } = options;
  const list =
    `<tableColumns count="${columns.length}">` +
    columns.map((text, i) => `<tableColumn id="${i + 1}" name="${esc(text)}"/>`).join('') +
    '</tableColumns>';
  return (
    `<table xmlns="${NS_X}" id="${id}" name="${name}" displayName="${name}" ` +
    `ref="${options.ref ?? 'A2:D7'}" ${options.attributes ?? 'totalsRowCount="1"'}>` +
    (options.content ?? (options.filter ?? '') + list) +
    '</table>'
  );
}

// Orders holds A2:D7: a header, four records and a totals row. A1 and A8 are outside.
const AMOUNT = 'Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]';
export const records = (hidden: readonly number[] = []) => {
  const attrs = (r: number) => (hidden.includes(r) ? 'hidden="1"' : undefined);
  return (
    row(1, [c('B1', 1000)]) +
    row(2, [c('A2', 'Region'), c('B2', 'Qty'), c('C2', 'Price'), c('D2', 'Amount')]) +
    row(3, [c('A3', 'North'), c('B3', 2), c('C3', 5), f('D3', AMOUNT)], attrs(3)) +
    row(4, [c('A4', 'South'), c('B4', 3), c('C4', 7), f('D4', AMOUNT)], attrs(4)) +
    row(5, [c('A5', 'North'), c('B5', 4), c('C5', 11), f('D5', 'orders[@qty]*ORDERS[@price]')]) +
    row(6, [c('A6', 'East'), c('B6', 5), c('C6', 13), f('D6', AMOUNT)], attrs(6)) +
    row(7, [
      c('A7', 'Total'),
      f('B7', 'SUBTOTAL(109,Orders[Qty])'),
      f('D7', 'SUM(Orders[Amount])'),
    ]) +
    row(8, [c('B8', 1000)])
  );
};

export function book(
  formulas: Readonly<Record<string, string>>,
  options: {
    readonly tables?: readonly string[];
    readonly rows?: string;
    readonly definedNames?: string;
    readonly tableParts?: string;
    readonly missingPart?: boolean;
    /** More formulas on the sheet of the table, on row 10. */
    readonly beside?: Readonly<Record<string, string>>;
  } = {}
) {
  const tables = options.tables ?? [tableXml()];
  const sorted = Object.entries(formulas);
  const beside = Object.entries(options.beside ?? {});
  return buildXlsx({
    calcPr: 'calcMode="manual" fullCalcOnLoad="1" calcCompleted="0"',
    ...(options.definedNames ? { definedNames: options.definedNames } : {}),
    sheets: [
      {
        name: 'Inputs',
        rows:
          (options.rows ?? records()) +
          (beside.length
            ? row(
                10,
                beside.map(([ref, text]) => f(ref, text))
              )
            : ''),
        afterPageSetup:
          options.tableParts ??
          `<tableParts count="${tables.length}">` +
            tables.map((_, i) => `<tablePart r:id="rIdT${i + 1}"/>`).join('') +
            '</tableParts>',
        rels: tables.map((_, i) => [
          `rIdT${i + 1}`,
          REL_BASE + '/table',
          `../tables/table${i + 1}.xml`,
        ]),
      },
      {
        name: 'Result',
        rows: row(
          1,
          sorted.map(([ref, text]) => f(ref, text))
        ),
      },
    ],
    extraParts: tables
      .filter((_, i) => !(options.missingPart && i === tables.length - 1))
      .map((xml, i) => [`xl/tables/table${i + 1}.xml`, TYPE, new TextEncoder().encode(xml)]),
  });
}
