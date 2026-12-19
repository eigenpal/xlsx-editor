// Synthetic workbooks with tables and filters, for the table index and preview tests of change
// `workbook-table-editing` (tasks 1.1 and 1.2), and the catalog fixture `table-preview`
// (`tablePreviewFixture`). The grid does not paint table styles or filter buttons yet, so the
// fixture records the stored table state for a later reference comparison.
//
// Each cached value is the true result of its formula with the hidden row left out, as a
// totals row formula with `SUBTOTAL(109, ...)` gives it. The workbook holds:
//
// - Sheet `Items`: the table `Items` (`A1:D6`) with a header row, four records, a calculated
//   column, a totals row with a label and two stored totals formulas, a table filter with a
//   custom criterion that hides row 4, a workbook table style with a row stripe band of 2, a
//   column differential format, and unknown extensions on the table, a column and the filter.
//   The table `Rates` (`F1:G3`) has a header row and no filter or style information.
// - Sheet `Log`: a sheet filter (`A1:B4`) with a value criterion that hides row 4, and its
//   hidden defined name.
//
// ECMA-376 Part 1, 18.5.1.2, 18.5.1.3, 18.5.1.1, 18.5.1.6, 18.5.1.5, 18.3.1.2, 18.3.2.7, 18.3.1.95
// and 18.8.40: `x:table` (`CT_Table`, 18.5.1.2), `x:tableColumn` (`CT_TableColumn`,
// 18.5.1.3), `x:calculatedColumnFormula` and `x:totalsRowFormula` (`CT_TableFormula`, 18.5.1.1
// and 18.5.1.6), `x:tableStyleInfo` (`CT_TableStyleInfo`, 18.5.1.5), `x:autoFilter`
// (`CT_AutoFilter`, 18.3.1.2), `x:filterColumn` (`CT_FilterColumn`, 18.3.2.7), `x:tableParts`
// (`CT_TableParts`, 18.3.1.95) and `x:tableStyle` (`CT_TableStyle`, 18.8.40).

import { c, NS_R, NS_X, row, type FixtureWorkbook } from './builder.ts';

/** The content type of a table part. */
export const TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const TABLE_REL = `${NS_R}/table`;
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** The extension namespace and URI of the unknown extensions that a save must keep. */
export const FIXTURE_EXT_NS = 'urn:example:xlsx-editor-fixture';
export const FIXTURE_EXT_URI = '{7A1C3E5D-2B4F-4A6C-9E8D-0F1A2B3C4D5E}';
const ext = (value: string) =>
  `<extLst><ext uri="${FIXTURE_EXT_URI}" xmlns:fx="${FIXTURE_EXT_NS}"><fx:kept value="${value}"/></ext></extLst>`;

/** The calculated column formula of `Items[Total]`. */
export const ITEMS_TOTAL_FORMULA = 'Items[[#This Row],[Qty]]*Items[[#This Row],[Price]]';

/** The `x:table` part of the table `Items`. */
export function itemsTableXml(options: { readonly extensions?: boolean } = {}): string {
  const withExt = options.extensions ?? true;
  return (
    `${XML}<table xmlns="${NS_X}" id="1" name="Items" displayName="Items" ref="A1:D6" totalsRowCount="1">` +
    `<autoFilter ref="A1:D5"><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="1"/></customFilters></filterColumn>${withExt ? ext('filter') : ''}</autoFilter>` +
    '<tableColumns count="4">' +
    '<tableColumn id="1" name="Item" totalsRowLabel="Total"/>' +
    `<tableColumn id="2" name="Qty" totalsRowFunction="custom"><totalsRowFormula>SUBTOTAL(109,Items[Qty])</totalsRowFormula>${withExt ? ext('column') : ''}</tableColumn>` +
    '<tableColumn id="3" name="Price" dataDxfId="1" dataCellStyle="Normal"/>' +
    `<tableColumn id="4" name="Total" totalsRowFunction="custom"><calculatedColumnFormula>${ITEMS_TOTAL_FORMULA}</calculatedColumnFormula><totalsRowFormula>SUBTOTAL(109,Items[Total])</totalsRowFormula></tableColumn>` +
    '</tableColumns>' +
    '<tableStyleInfo name="FixtureStripes" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
    (withExt ? ext('table') : '') +
    '</table>'
  );
}

/** The `x:table` part of the table `Rates`. */
export function ratesTableXml(options: { readonly style?: string } = {}): string {
  return (
    `${XML}<table xmlns="${NS_X}" id="2" name="Rates" displayName="Rates" ref="F1:G3">` +
    '<tableColumns count="2"><tableColumn id="1" name="Code"/><tableColumn id="2" name="Rate"/></tableColumns>' +
    (options.style
      ? `<tableStyleInfo name="${options.style}" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>`
      : '') +
    '</table>'
  );
}

/** The table style name of the catalog fixture that no style of the workbook defines. */
export const MISSING_TABLE_STYLE = 'FixtureMissingStyle';

const enc = new TextEncoder();

/**
 * The table preview workbook. `items` replaces the part of the table `Items`, for a test of a
 * hostile or changed part. `ratesStyle` gives the table `Rates` a table style name.
 */
export function tablePreviewWorkbook(
  options: {
    readonly items?: string;
    readonly extensions?: boolean;
    readonly ratesStyle?: string;
  } = {}
): FixtureWorkbook {
  const items = options.items ?? itemsTableXml({ extensions: options.extensions ?? true });
  const total = (r: number, v: number) => c(`D${r}`, v, { f: ITEMS_TOTAL_FORMULA });
  return {
    sheets: [
      {
        name: 'Items',
        rows:
          row(1, [
            c('A1', 'Item'),
            c('B1', 'Qty'),
            c('C1', 'Price'),
            c('D1', 'Total'),
            c('F1', 'Code'),
            c('G1', 'Rate'),
          ]) +
          row(2, [
            c('A2', 'Apples'),
            c('B2', 3),
            c('C2', 2),
            total(2, 6),
            c('F2', 'A'),
            c('G2', 0.1),
          ]) +
          row(3, [
            c('A3', 'Pears'),
            c('B3', 5),
            c('C3', 1.5),
            total(3, 7.5),
            c('F3', 'B'),
            c('G3', 0.2),
          ]) +
          row(4, [c('A4', 'Plums'), c('B4', 1), c('C4', 4), total(4, 4)], 'hidden="1"') +
          row(5, [c('A5', 'Figs'), c('B5', 2), c('C5', 3), total(5, 6)]) +
          row(6, [
            c('A6', 'Total'),
            c('B6', 10, { f: 'SUBTOTAL(109,Items[Qty])' }),
            c('D6', 19.5, { f: 'SUBTOTAL(109,Items[Total])' }),
          ]),
        cols: '<cols><col min="1" max="7" width="10" customWidth="1"/></cols>',
        afterPageSetup:
          '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/></tableParts>',
        rels: [
          ['rIdT1', TABLE_REL, '../tables/table1.xml'],
          ['rIdT2', TABLE_REL, '../tables/table2.xml'],
        ],
      },
      {
        name: 'Log',
        rows:
          row(1, [c('A1', 'Day'), c('B1', 'Count')]) +
          row(2, [c('A2', 'Mon'), c('B2', 4)]) +
          row(3, [c('A3', 'Tue'), c('B3', 6)]) +
          row(4, [c('A4', 'Wed'), c('B4', 2)], 'hidden="1"'),
        beforeMerges:
          '<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="Mon"/><filter val="Tue"/></filters></filterColumn></autoFilter>',
      },
    ],
    definedNames:
      '<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">Log!$A$1:$B$4</definedName>',
    styles: {
      dxfs: [
        '<dxf><fill><patternFill patternType="solid"><bgColor rgb="FFDDEBF7"/></patternFill></fill></dxf>',
        '<dxf><font><b/></font></dxf>',
      ],
      tableStyles: [
        '<tableStyle name="FixtureStripes" pivot="0" count="2">' +
          '<tableStyleElement type="headerRow" dxfId="1"/>' +
          '<tableStyleElement type="firstRowStripe" size="2" dxfId="0"/>' +
          '</tableStyle>',
      ],
    },
    extraParts: [
      ['xl/tables/table1.xml', TABLE_CONTENT_TYPE, enc.encode(items)],
      [
        'xl/tables/table2.xml',
        TABLE_CONTENT_TYPE,
        enc.encode(ratesTableXml({ ...(options.ratesStyle ? { style: options.ratesStyle } : {}) })),
      ],
    ],
  };
}

/**
 * The catalog fixture `table-preview`: the preview workbook, with the table `Rates` on a table
 * style name that the workbook does not define, as the control of a missing style (18.5.1.5).
 * The table `Items` has stored totals, filter buttons, a stored filter and a workbook table
 * style with row stripes. Every cached value is its true result.
 */
export const tablePreviewFixture = (): FixtureWorkbook =>
  tablePreviewWorkbook({ ratesStyle: MISSING_TABLE_STYLE });
