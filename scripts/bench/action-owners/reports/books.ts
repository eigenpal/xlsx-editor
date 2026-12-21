// The synthetic workbooks of the report checks. Each one is built by this script with fixed
// content; no case reads a file. The worked case of the change `workbook-pivot-tables` comes
// from `scripts/fixtures/pivot-report-cases.ts`. This module adds two small workbooks that the
// worked case cannot express: a single sheet for the cell walks of `pivot-cells.ts`, and a report
// whose stored output holds shared strings, with a variant that asks for a full calculation.
//
// ECMA-376 Part 1:
// - A cell `x:c` (`CT_Cell`, 18.3.1.4) in a row `x:row` (`CT_Row`, 18.3.1.73) whose `@r`
//   increases. A cell with `@t="s"` (`ST_CellType`, 18.18.11) stores in `x:v` an index into the
//   shared string table `x:sst` (`CT_Sst`, 18.4.9), whose items are `x:si` (`CT_Rst`, 18.4.8).
// - A formula `x:f` (`CT_CellFormula`, 18.3.1.40). `@ref` is the range that a shared formula,
//   an array formula, or a data table applies to, written on its master cell only;
//   `@t` is an `ST_CellFormulaType` (18.18.6).
// - `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, 18.2.2): a request for a full calculation on load.
// - A worksheet relates to its Pivot Table part (12.3.11), which relates to its Pivot Table
//   Cache Definition part (12.3.12). The workbook lists the cache in `x:pivotCaches`
//   (`CT_PivotCaches`, 18.2.18) with `x:pivotCache` (`CT_PivotCache`, 18.2.17).
// - `x:pivotTableDefinition` (`CT_pivotTableDefinition`, 18.10.1.73) with `x:location`
//   (`CT_Location`, 18.10.1.49). `x:pivotCacheDefinition` (18.10.1.67) with `x:cacheSource`
//   (`CT_CacheSource`, 18.10.1.7), `x:worksheetSource` (`CT_WorksheetSource`, 18.10.1.95), and
//   `x:sharedItems` (18.10.1.90) with `x:s` items (18.10.1.85).

import { c, NS_R, NS_X, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import {
  buildPivotWorkbook,
  PIVOT_CONTENT_TYPE,
  PIVOT_REL,
} from '../../../fixtures/pivot-report-cases.ts';
import { readZip, writeZip } from '../../../../packages/ooxml-core/src/zip.ts';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const enc = new TextEncoder();

// ---------------------------------------------------------------- the cell walks

/** The worksheet part of `cellsBook`: its only sheet. */
export const CELLS_PART = '/xl/worksheets/sheet1.xml';

/**
 * The base rows: `A2`, `D2`, `E2` on row 2, `D3`, `E3` on row 3, and `D5` on row 5. Six cells,
 * each with a stored number. The box `D2:E3` holds four of them; the rows of the box hold five.
 */
export const BASE_ROWS =
  row(2, [c('A2', 7), c('D2', 1), c('E2', 10)]) +
  row(3, [c('D3', 2), c('E3', 20)]) +
  row(5, [c('D5', 9)]);

/** Row 3 before row 2: the index leaves row 2 out and records a problem. */
export const ORDER_ROWS =
  row(3, [c('D3', 2), c('E3', 20)]) +
  row(2, [c('A2', 7), c('D2', 1), c('E2', 10)]) +
  row(5, [c('D5', 9)]);

/** `E2` is the master of a shared formula with `@ref="E2:E3"`; `E3` belongs to the group. */
export const SHARED_REF_ROWS =
  row(2, [
    c('A2', 7),
    c('D2', 1),
    '<c r="E2"><f t="shared" ref="E2:E3" si="0">D2*10</f><v>10</v></c>',
  ]) +
  row(3, [c('D3', 2), '<c r="E3"><f t="shared" si="0"/><v>20</v></c>']) +
  row(5, [c('D5', 9)]);

/** `E2` holds a formula with no `@ref`. */
export const FORMULA_CELL_ROWS =
  row(2, [c('A2', 7), c('D2', 1), c('E2', 10, { f: 'D2*10' })]) +
  row(3, [c('D3', 2), c('E3', 20)]) +
  row(5, [c('D5', 9)]);

/** The base rows, and a formula with no `@ref` in `G9`, outside the rows of the box. */
export const FORMULA_AWAY_ROWS = BASE_ROWS + row(9, [c('G9', 2, { f: '1+1' })]);

/**
 * The base rows, with the value of `E3` inside `mc:AlternateContent` (ECMA-376 Part 3, 7.5 and 9.3):
 * which choice applies depends on the reading application.
 */
export const WRAPPED_ROWS =
  row(2, [c('A2', 7), c('D2', 1), c('E2', 10)]) +
  row(3, [
    c('D3', 2),
    '<c r="E3"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<mc:Fallback><v>20</v></mc:Fallback></mc:AlternateContent></c>',
  ]) +
  row(5, [c('D5', 9)]);

/** The base rows without `E3`. */
export const REMOVED_ROWS =
  row(2, [c('A2', 7), c('D2', 1), c('E2', 10)]) + row(3, [c('D3', 2)]) + row(5, [c('D5', 9)]);

/** The base rows with `E3` at 21 in place of 20. */
export const EDITED_ROWS =
  row(2, [c('A2', 7), c('D2', 1), c('E2', 10)]) +
  row(3, [c('D3', 2), c('E3', 21)]) +
  row(5, [c('D5', 9)]);

/** Shared strings for `D2` and `D3`, by index into `strings`. */
const stringRows = (d2: number, d3: number) =>
  row(2, [c('A2', 7), c('D2', d2, { t: 's' }), c('E2', 10)]) +
  row(3, [c('D3', d3, { t: 's' }), c('E3', 20)]) +
  row(5, [c('D5', 9)]);

/** One sheet `Cells` with `rows`, and shared strings when given. */
export function cellsBook(rows: string, strings?: readonly string[]): FixtureWorkbook {
  return { sheets: [{ name: 'Cells', rows }], ...(strings ? { strings } : {}) };
}

/** `D2` shows `East` and `D3` shows `West`, through the table `East`, `West`. */
export const stringsBook = () => cellsBook(stringRows(0, 1), ['East', 'West']);
/** The same shown text through the table `West`, `East`: the indexes change, the text does not. */
export const reorderedBook = () => cellsBook(stringRows(1, 0), ['West', 'East']);
/** The indexes of `stringsBook`, and the second item changed to `North`. */
export const renamedBook = () => cellsBook(stringRows(0, 1), ['East', 'North']);

// ---------------------------------------------------------------- a report with shared strings

/** The cache definition part of `reportBook`. */
export const REPORT_CACHE_PART = '/xl/pivotCache/pivotCacheDefinition1.xml';

/** The variants of `reportBook`. */
export interface ReportBook {
  /**
   * The shared string table. `D2` shows `East` and `D3` the second label: `West` through the
   * table `East`, `West` (`base`) or `West`, `East` (`reordered`); `North` at the same index
   * (`renamed`), or at a new third index (`moved`).
   */
  readonly strings?: 'base' | 'reordered' | 'renamed' | 'moved';
  /** `Data!A2` and `Data!A3` hold the two labels, as `D2` and `D3` do, in place of numbers. */
  readonly labelsInSource?: boolean;
  /** `Data!B2` holds a formula with its stored result. */
  readonly formula?: boolean;
  /** `x:calcPr/@fullCalcOnLoad="1"`. */
  readonly fullCalc?: boolean;
  /**
   * The report relates to a second part, `/xl/pivotCache/note.xml`, with the cache relationship
   * type and a plain XML content type. With two cache relationships the cache of the report is
   * not certain, and the second part is not a pivot cache definition part.
   */
  readonly strayCache?: boolean;
}

/** The part that the `strayCache` variant of `reportBook` relates to. */
export const STRAY_CACHE_PART = '/xl/pivotCache/note.xml';

/**
 * Two sheets. `Data` holds the source `A1:B3`, six numbers. `Report` holds the report `R1` at
 * `D2:E3`: the labels `D2` and `D3` as shared strings, the values `E2` and `E3`, and `A2` in a
 * row of the location, outside its columns. The cache has no records part.
 */
export function reportBook(v: ReportBook = {}): FixtureWorkbook {
  const strings = v.strings ?? 'base';
  const table = {
    base: ['East', 'West'],
    reordered: ['West', 'East'],
    renamed: ['East', 'North'],
    moved: ['East', 'West', 'North'],
  }[strings];
  const [east, second] = { base: [0, 1], reordered: [1, 0], renamed: [0, 1], moved: [0, 2] }[
    strings
  ]!;
  const label = (ref: string, n: number, i: number) =>
    v.labelsInSource ? c(ref, i, { t: 's' }) : c(ref, n);
  const data =
    row(1, [c('A1', 1), c('B1', 10)]) +
    row(2, [label('A2', 2, east!), v.formula ? c('B2', 20, { f: 'A2*10' }) : c('B2', 20)]) +
    row(3, [label('A3', 3, second!), c('B3', 30)]);
  const report =
    row(2, [c('A2', 7), c('D2', east, { t: 's' }), c('E2', 10)]) +
    row(3, [c('D3', second, { t: 's' }), c('E3', 20)]);
  const pivotTable =
    `${XML}<pivotTableDefinition xmlns="${NS_X}" name="R1" cacheId="1" dataCaption="Values">` +
    '<location ref="D2:E3" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>' +
    '<pivotFields count="2"><pivotField axis="axisRow" showAll="0">' +
    '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField>' +
    '<pivotField dataField="1" showAll="0"/></pivotFields>' +
    '<rowFields count="1"><field x="0"/></rowFields>' +
    '<dataFields count="1"><dataField name="Sum of V" fld="1" baseField="0" baseItem="0"/>' +
    '</dataFields></pivotTableDefinition>';
  const cache =
    `${XML}<pivotCacheDefinition xmlns="${NS_X}" xmlns:r="${NS_R}" saveData="0">` +
    '<cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="Data"/></cacheSource>' +
    '<cacheFields count="2">' +
    '<cacheField name="K" numFmtId="0"><sharedItems count="2"><s v="East"/><s v="West"/>' +
    '</sharedItems></cacheField>' +
    '<cacheField name="V" numFmtId="0"><sharedItems containsSemiMixedTypes="0" ' +
    'containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="30"/>' +
    '</cacheField></cacheFields></pivotCacheDefinition>';
  const tableRels =
    `${XML}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" ` +
    `Type="${PIVOT_REL.cache}" Target="../pivotCache/pivotCacheDefinition1.xml"/>` +
    (v.strayCache
      ? `<Relationship Id="rId2" Type="${PIVOT_REL.cache}" Target="../pivotCache/note.xml"/>`
      : '') +
    '</Relationships>';
  return {
    sheets: [
      { name: 'Data', rows: data },
      {
        name: 'Report',
        rows: report,
        rels: [['rIdP1', PIVOT_REL.table, '../pivotTables/pivotTable1.xml']],
      },
    ],
    strings: table,
    ...(v.fullCalc ? { calcPr: 'calcId="191029" fullCalcOnLoad="1"' } : {}),
    // The relationship of the first extra part has the id `rIdX1`.
    afterCalcPr: '<pivotCaches><pivotCache cacheId="1" r:id="rIdX1"/></pivotCaches>',
    extraParts: [
      [REPORT_CACHE_PART, PIVOT_CONTENT_TYPE.cache, enc.encode(cache), PIVOT_REL.cache],
      ['/xl/pivotTables/pivotTable1.xml', PIVOT_CONTENT_TYPE.table, enc.encode(pivotTable)],
      ['/xl/pivotTables/_rels/pivotTable1.xml.rels', '', enc.encode(tableRels)],
      ...(v.strayCache
        ? [[STRAY_CACHE_PART, 'application/xml', enc.encode(`${XML}<note/>`)] as const]
        : []),
    ],
  };
}

// ---------------------------------------------------------------- a protected sheet

/** An unlocked cell format: `x:protection/@locked="0"` (`CT_CellProtection`, 18.8.33). */
const UNLOCKED_XF =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1">' +
  '<protection locked="0"/></xf>';

/**
 * The base rows of `cellsBook` on a protected sheet (`x:sheetProtection/@sheet`,
 * `CT_SheetProtection`, 18.3.1.85). The cells of `D2:E3` take the default format, which is
 * locked, or with `unlocked` the format 1, which is not.
 */
export function protectedBook(unlocked: boolean): FixtureWorkbook {
  const s = unlocked ? 1 : 0;
  const rows =
    row(2, [c('A2', 7), c('D2', 1, { s }), c('E2', 10, { s })]) +
    row(3, [c('D3', 2, { s }), c('E3', 20, { s })]) +
    row(5, [c('D5', 9)]);
  return {
    sheets: [{ name: 'Cells', rows, beforeMerges: '<sheetProtection sheet="1"/>' }],
    styles: { cellXfs: [UNLOCKED_XF] },
  };
}

// ---------------------------------------------------------------- variants of the worked case

const dec = new TextDecoder();
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/**
 * The worked case (`buildPivotWorkbook`) with each `[part, from, to]` text replaced. Each `from`
 * must occur exactly once in its part, so a change of the fixture fails here and not later.
 */
function workedWith(edits: readonly (readonly [string, string, string])[]): Uint8Array {
  const zip = readZip(buildPivotWorkbook());
  if (!zip.ok) throw new Error('the worked case does not unzip');
  const entries = new Map(zip.entries);
  for (const [part, from, to] of edits) {
    const key = [...entries.keys()].find((k) => k.replace(/^\//, '') === part);
    const text = key ? dec.decode(entries.get(key)) : '';
    if (!key || text.split(from).length !== 2) throw new Error('a fixture edit does not apply');
    entries.set(key, enc.encode(text.replace(from, to)));
  }
  return writeZip(entries);
}

const WORKBOOK = 'xl/workbook.xml';
const WORKBOOK_RELS = 'xl/_rels/workbook.xml.rels';
const CACHE = 'xl/pivotCache/pivotCacheDefinition1.xml';
/** The part of the sheet `Report` of the worked case. */
export const WORKED_REPORT_PART = '/xl/worksheets/sheet2.xml';

/**
 * The worked case with the grand total `Report!D7` of `Sales` inside `mc:AlternateContent`
 * (ECMA-376 Part 3, 7.5 and 9.3): its stored result depends on the reading application.
 */
export const wrappedWorked = () =>
  workedWith([
    [
      'xl/worksheets/sheet2.xml',
      '<v>60</v>',
      `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback><v>60</v></mc:Fallback>` +
        '</mc:AlternateContent>',
    ],
  ]);

/**
 * The worked case with a second workbook entry (`x:pivotCache`, 18.2.17), `@cacheId` 6, for the
 * one cache part. The reports name id 5, so their cache stays certain.
 */
export const aliasedCacheWorked = () =>
  workedWith([
    [
      WORKBOOK,
      '<pivotCache cacheId="5" r:id="rIdX1"/>',
      '<pivotCache cacheId="5" r:id="rIdX1"/><pivotCache cacheId="6" r:id="rIdAlias"/>',
    ],
    [
      WORKBOOK_RELS,
      '</Relationships>',
      `<Relationship Id="rIdAlias" Type="${PIVOT_REL.cache}" ` +
        'Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>',
    ],
  ]);

/** The worked case with a third sheet entry, `Alias`, that names the part of `Report`. */
export const aliasedSheetWorked = () =>
  workedWith([
    [
      WORKBOOK,
      '<sheet name="Report" sheetId="2" r:id="rId2"/>',
      '<sheet name="Report" sheetId="2" r:id="rId2"/><sheet name="Alias" sheetId="3" r:id="rId2"/>',
    ],
  ]);

/**
 * The worked case with the sheet `Data` named `DataA`, the cache source naming `DataA`, and the
 * sheet `Report` named `report`, as the file writes it. `CT_Sheet/@name` (18.2.19) is
 * `ST_Xstring` (22.9.2.19): `Data_x0041_` decodes to `DataA`, the name of the other sheet, and
 * `Data_x005F_x0041_` decodes to `Data_x0041_`, which no other sheet has.
 */
export const decodedNamesWorked = (report: string) =>
  workedWith([
    [WORKBOOK, 'name="Data"', 'name="DataA"'],
    [WORKBOOK, 'name="Report"', `name="${report}"`],
    [CACHE, 'sheet="Data"', 'sheet="DataA"'],
  ]);

/**
 * The worked case as a template: the main part has the template content type (ECMA-376 Part 1,
 * 12.3.23). A template resets its input cells when a new workbook is made from it.
 */
export const workedTemplate = () =>
  workedWith([
    ['[Content_Types].xml', 'spreadsheetml.sheet.main+xml', 'spreadsheetml.template.main+xml'],
  ]);
