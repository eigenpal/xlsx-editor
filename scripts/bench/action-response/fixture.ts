// Generated workbooks of the browser response checks (change `workbook-action-performance`,
// tasks 5.5 and 5.7). Each build gives the same bytes. A variant changes one cell, the zoom or
// the size, so a fresh view of the expected state opens from a file and never from the edit path
// under test.
//
// The content, by ECMA-376 Part 1:
// - Column B is 30 characters wide: `x:col` with `@width` and `@customWidth`
//   (18.3.1.13, `CT_Col`). So a draft and its suffix fit in the cell editor.
// - Text cells are inline strings: `x:is` (18.3.1.53, `CT_Rst`) in `x:c` (18.3.1.4, `CT_Cell`).
// - Column C has cell format 1: the second `x:xf` (18.8.45, `CT_Xf`) of `x:cellXfs` (18.8.10),
//   with `@numFmtId` 4 (`ST_NumFmtId`, 18.18.47) and `@applyNumberFormat`. Format 4 is the
//   built-in `#,##0.00` of the "All Languages" list of 18.8.30 (`numFmt`), so the part writes no
//   `x:numFmt` for it. So a committed number shows a formatted value that differs from the typed
//   text.
// - The zoom of a variant is `x:sheetView/@zoomScale` (18.3.1.87, `CT_SheetView`), a percent from
//   10 to 400.
//
// No cell holds user or workbook data: every value comes from the row number or the fixed texts
// below.

import { buildXlsx, c, row } from '../../fixtures/builder.ts';

/** The name of the only worksheet. */
export const RESPONSE_SHEET = 'Response';

/** The text of B2: the draft cases insert before its suffix `-omega`. */
export const SUFFIX_TEXT = 'alpha-omega';

/** The data rows of the response workbook. The 900 by 600 viewport shows about 25 of them. */
export const RESPONSE_ROWS = 40;

/** The largest zoom percent of `x:sheetView/@zoomScale`, and the smallest. */
const ZOOM_MAX = 400;
const ZOOM_MIN = 10;

/** The most rows and columns of the large cleanup workbook: a bound for laptops and CI. */
export const LARGE_LIMITS = Object.freeze({ rows: 60_000, cols: 20 });

/** One variant of the response workbook. */
export interface ResponseVariant {
  /** Cell values that replace the generated values, by A1 reference in columns A to D. */
  readonly cells?: Readonly<Record<string, string | number>>;
  /** The zoom percent of the sheet view. 100 when absent. */
  readonly zoom?: number;
}

const REF = /^([A-D])([1-9][0-9]?)$/;

/** The generated value of `col` in row `r` (1-based), before a variant changes it. */
export function baseValue(col: string, r: number): string | number | undefined {
  switch (col) {
    case 'A':
      return r;
    case 'B':
      return r === 2 ? SUFFIX_TEXT : `t${r}`;
    default:
      return undefined;
  }
}

/** The response workbook of `variant`. Throws on a reference or zoom outside the workbook. */
export function responseWorkbook(variant: ResponseVariant = {}): Uint8Array {
  const zoom = variant.zoom ?? 100;
  if (!Number.isInteger(zoom) || zoom < ZOOM_MIN || zoom > ZOOM_MAX)
    throw new RangeError('zoom: a whole percent from 10 to 400');
  const cells = new Map<string, string | number>();
  for (const [ref, value] of Object.entries(variant.cells ?? {})) {
    const m = REF.exec(ref);
    if (!m || Number(m[2]) > RESPONSE_ROWS) throw new RangeError(`cell outside the workbook`);
    if (typeof value === 'number' ? !Number.isFinite(value) : value.length > 64)
      throw new RangeError('cell value: a finite number or at most 64 characters');
    cells.set(ref, value);
  }
  const rows: string[] = [];
  for (let r = 1; r <= RESPONSE_ROWS; r += 1) {
    const out: string[] = [];
    for (const col of ['A', 'B', 'C', 'D']) {
      const ref = `${col}${r}`;
      const value = cells.has(ref) ? cells.get(ref) : baseValue(col, r);
      const style = col === 'C' ? { s: 1 } : {};
      if (value === undefined) {
        if (col === 'C') out.push(c(ref, undefined, style));
        continue;
      }
      out.push(c(ref, value, style));
    }
    rows.push(row(r, out));
  }
  return buildXlsx({
    sheets: [
      {
        name: RESPONSE_SHEET,
        cols:
          '<cols><col min="2" max="2" width="30" customWidth="1"/>' +
          '<col min="3" max="4" width="14" customWidth="1"/></cols>',
        rows: rows.join(''),
        ...(zoom !== 100 ? { viewAttrs: `zoomScale="${zoom}"` } : {}),
      },
    ],
    styles: {
      cellXfs: [
        '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
  });
}

/**
 * A large workbook for the cleanup checks of task 5.7: `rows` rows of `cols` numbers. The size
 * is checked against `LARGE_LIMITS` before any work, so a flag can never ask for an unbounded
 * build.
 */
export function largeWorkbook(rows: number, cols: number): Uint8Array {
  if (!Number.isInteger(rows) || rows < 1 || rows > LARGE_LIMITS.rows)
    throw new RangeError(`rows: 1 to ${LARGE_LIMITS.rows}`);
  if (!Number.isInteger(cols) || cols < 1 || cols > LARGE_LIMITS.cols)
    throw new RangeError(`cols: 1 to ${LARGE_LIMITS.cols}`);
  const letters = Array.from({ length: cols }, (_, x) => String.fromCharCode(65 + x));
  const out: string[] = [];
  for (let r = 1; r <= rows; r += 1)
    out.push(
      row(
        r,
        letters.map((l, x) => c(`${l}${r}`, (r * 31 + x * 7) % 1000))
      )
    );
  return buildXlsx({ sheets: [{ name: RESPONSE_SHEET, rows: out.join('') }] });
}
