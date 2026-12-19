// Generated workbooks for the action work cases (change `workbook-action-performance`, task 4.1).
// Each build gives the same bytes. Each option adds one kind of content, so a test can vary one
// dimension at a time and keep the edit and the visible window fixed.
//
// The content, by ECMA-376 Part 1:
// - Ordinary and shared formulas: `x:f` (18.3.1.40, `CT_CellFormula`). A shared formula has a
//   master with `@t="shared"`, `@ref` and `@si`, and children with the same `@si`
//   (`ST_CellFormulaType`). An array formula has `@t="array"` and `@ref`.
// - Wrapped text: `x:alignment/@wrapText` (18.8.1, `CT_CellAlignment`) on a cell format.
// - Merged ranges: `x:mergeCell` (18.3.1.54, `CT_MergeCell`).
// - Rules: `x:conditionalFormatting` (18.3.1.18, `CT_ConditionalFormatting`).
// - Anchored objects: `xdr:twoCellAnchor` (20.5.2.33, `CT_TwoCellAnchor`) with one shape.
//
// Columns of the first sheet, row by row (1-based row n):
// A: a number. B: a number, the input of the formulas, and the column of the rules. C: a shared
// formula `A1+B1` over the whole column. D: an ordinary formula `B{n}*2`. E: a shared string.
// F1:F2: one array formula. G: wrapped text every `wrapEvery` rows. H:I: a merged pair every
// `mergeEvery` rows. Every formula holds its cached value, so the editor shows stored values.

import { buildXlsx, c, row, type FixtureSheet } from '../../fixtures/builder.ts';

export interface ActionWorkbookSpec {
  /** The data rows of the first sheet. */
  readonly rows: number;
  /** Column C: one shared formula over every row. */
  readonly sharedFormulas?: boolean;
  /** Column D: an ordinary formula in every row. */
  readonly ordinaryFormulas?: boolean;
  /** F1:F2: one array formula. */
  readonly arrayFormula?: boolean;
  /** A wrapped text cell in column G every this many rows (row 1, then each step). */
  readonly wrapEvery?: number;
  /** A merged range H:I every this many rows. */
  readonly mergeEvery?: number;
  /** A conditional formatting rule over column B. */
  readonly rules?: boolean;
  /** Shapes anchored in the first rows. */
  readonly anchors?: number;
  /** Other worksheets of 10 x 5 numbers that no action touches. */
  readonly otherSheets?: number;
}

/** The name of the first sheet. */
export const ACTION_SHEET = 'Data';

/** The number in row `r` (0-based), column `x`: short, so a sheet stays small. */
export const cellNumber = (r: number, x: number): number => (r * 31 + x * 7) % 1000;

/** The number of distinct shared strings in column E. */
const STRINGS = 100;

/** The number of cells that `actionWorkbook` writes on its first sheet, by option. */
export function firstSheetCells(spec: ActionWorkbookSpec): number {
  const every = (k: number | undefined) => (k ? Math.ceil(spec.rows / k) : 0);
  return (
    spec.rows * 3 +
    (spec.sharedFormulas ? spec.rows : 0) +
    (spec.ordinaryFormulas ? spec.rows : 0) +
    (spec.arrayFormula ? 2 : 0) +
    every(spec.wrapEvery) +
    every(spec.mergeEvery)
  );
}

const shape = (id: number) =>
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Shape ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>';

const at = (tag: string, col: number, r: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

function firstSheetRows(spec: ActionWorkbookSpec): string {
  const out: string[] = [];
  for (let r = 0; r < spec.rows; r += 1) {
    const n = r + 1;
    const a = cellNumber(r, 0);
    const b = cellNumber(r, 1);
    const cells = [c(`A${n}`, a), c(`B${n}`, b)];
    if (spec.sharedFormulas)
      cells.push(
        r === 0
          ? `<c r="C1"><f t="shared" ref="C1:C${spec.rows}" si="0">A1+B1</f><v>${a + b}</v></c>`
          : `<c r="C${n}"><f t="shared" si="0"/><v>${a + b}</v></c>`
      );
    if (spec.ordinaryFormulas) cells.push(c(`D${n}`, b * 2, { f: `B${n}*2` }));
    cells.push(c(`E${n}`, r % STRINGS, { t: 's' }));
    if (spec.arrayFormula && r === 0)
      cells.push(`<c r="F1"><f t="array" ref="F1:F2">A1:A2*2</f><v>${a * 2}</v></c>`);
    if (spec.arrayFormula && r === 1) cells.push(c('F2', a * 2));
    if (spec.wrapEvery && r % spec.wrapEvery === 0)
      cells.push(c(`G${n}`, `wrapped text in row ${n} that needs more than one line`, { s: 1 }));
    if (spec.mergeEvery && r % spec.mergeEvery === 0) cells.push(c(`H${n}`, n));
    out.push(row(n, cells));
  }
  return out.join('');
}

/** A workbook for the action work cases. */
export function actionWorkbook(spec: ActionWorkbookSpec): Uint8Array {
  const merges: string[] = [];
  if (spec.mergeEvery)
    for (let r = 0; r < spec.rows; r += spec.mergeEvery) merges.push(`H${r + 1}:I${r + 1}`);
  const anchors = Array.from(
    { length: spec.anchors ?? 0 },
    (_, i) =>
      `<xdr:twoCellAnchor>${at('from', 10, i * 3)}${at('to', 12, i * 3 + 2)}${shape(i + 2)}<xdr:clientData/></xdr:twoCellAnchor>`
  ).join('');
  const first: FixtureSheet = {
    name: ACTION_SHEET,
    rows: firstSheetRows(spec),
    ...(merges.length > 0 ? { merges } : {}),
    ...(spec.rules
      ? {
          afterMerges:
            `<conditionalFormatting sqref="B1:B${spec.rows}">` +
            '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">' +
            '<formula>500</formula></cfRule></conditionalFormatting>',
        }
      : {}),
    ...(anchors ? { drawing: { anchors } } : {}),
  };
  const others: FixtureSheet[] = Array.from({ length: spec.otherSheets ?? 0 }, (_, i) => ({
    name: `Other ${i + 1}`,
    rows: Array.from({ length: 10 }, (_, r) =>
      row(
        r + 1,
        Array.from({ length: 5 }, (_, x) => c(`${'ABCDE'[x]}${r + 1}`, cellNumber(r, x)))
      )
    ).join(''),
  }));
  return buildXlsx({
    sheets: [first, ...others],
    strings: Array.from({ length: STRINGS }, (_, i) => `s${i}`),
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>',
      ],
      dxfs: ['<dxf><font><b/></font></dxf>'],
    },
  });
}
