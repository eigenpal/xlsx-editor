// Generated workbooks for the command work cases (change `workbook-action-performance`, task 4.1,
// design "Initial measurements and missing counters"). Each build gives the same bytes. Each
// option adds one kind of content, so a test can vary one dimension at a time.
//
// The content, by ECMA-376 Part 1:
// - Ordinary formulas: `x:f` (18.3.1.40, `CT_CellFormula`), each with its cached value in `x:v`
//   (18.3.1.96), so the editor shows stored values.
// - The calculation chain: `x:calcChain` (18.6.2, `CT_CalcChain`) of `x:c` (18.6.1,
//   `CT_CalcCell`) items, one for each formula cell. The chain is optional (18.6).
// - `x:calcPr` (18.2.2, `CT_CalcPr`) without `@fullCalcOnLoad` (schema default false), so the
//   stale flag of design D3 starts unset.
// - Wrapped text: `x:alignment/@wrapText` (18.8.1, `CT_CellAlignment`) on cell format 1.
// - The second sheet holds `x:sheetProtection` (18.3.1.85, `CT_SheetProtection`) with `@sheet`
//   only. The schema defaults of `@formatColumns`, `@insertRows` and `@deleteRows` are true, so
//   those edits are not allowed, and every cell keeps the default locked cell protection
//   (`CT_CellProtection/@locked`, default true). No command may change this sheet.
//
// Columns of the first sheet, row by row (1-based row n):
// A: a number. B: a number, the input of the formulas. D: the formula `B{n}*2` (with
// `formulas`). E: a shared string. G: wrapped text every `wrapEvery` rows. C and F stay empty.

import { buildXlsx, c, row, type FixtureSheet } from '../../fixtures/builder.ts';
import { cellNumber } from '../action-cases/workbooks.ts';

export interface CommandWorkbookSpec {
  /** The data rows of the first sheet. 60 or more, so each command has its own rows. */
  readonly rows: number;
  /** Column D: an ordinary formula in every row. */
  readonly formulas?: boolean;
  /** A calculation chain part over the formulas of column D. Needs `formulas`. */
  readonly calcChain?: boolean;
  /** A wrapped text cell in column G every this many rows (row 1, then each step). */
  readonly wrapEvery?: number;
}

/** The name of the first sheet and of the protected second sheet. */
export const COMMAND_SHEET = 'Data';
export const LOCKED_SHEET = 'Locked';

/** The size of the protected sheet: rows by columns A to E. */
export const LOCKED_ROWS = 10;
export const LOCKED_COLS = 5;

/** The number of distinct shared strings in column E. */
export const COMMAND_STRINGS = 100;

/** The calculation chain part, its content type, and its relationship type. */
export const CALC_CHAIN_PART = 'xl/calcChain.xml';
const CALC_CHAIN_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';
const CALC_CHAIN_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain';

/** The text of the wrapped cell in row `n` (1-based). */
export const wrappedText = (n: number): string =>
  `wrapped text in row ${n} that needs more than one line`;

/**
 * One stored cell of the expected model: its value as the saved sheet holds it (the text of a
 * string), a formula text without `=`, or both. `shared` is true when the value is an item of the
 * shared string table (`@t="s"`).
 */
export interface ModelCell {
  readonly value?: string;
  readonly formula?: string;
  readonly shared?: boolean;
}

/** The cells that a build writes, by reference, sheet by sheet. The expected model of a save. */
export function commandModel(spec: CommandWorkbookSpec): Map<string, Map<string, ModelCell>> {
  const data = new Map<string, ModelCell>();
  for (let r = 0; r < spec.rows; r += 1) {
    const n = r + 1;
    const b = cellNumber(r, 1);
    data.set(`A${n}`, { value: String(cellNumber(r, 0)) });
    data.set(`B${n}`, { value: String(b) });
    if (spec.formulas) data.set(`D${n}`, { value: String(b * 2), formula: `B${n}*2` });
    data.set(`E${n}`, { value: `s${r % COMMAND_STRINGS}`, shared: true });
    if (spec.wrapEvery && r % spec.wrapEvery === 0) data.set(`G${n}`, { value: wrappedText(n) });
  }
  const locked = new Map<string, ModelCell>();
  for (let r = 0; r < LOCKED_ROWS; r += 1)
    for (let x = 0; x < LOCKED_COLS; x += 1)
      locked.set(`${'ABCDE'[x]}${r + 1}`, { value: String(cellNumber(r, x)) });
  return new Map([
    [COMMAND_SHEET, data],
    [LOCKED_SHEET, locked],
  ]);
}

/** The number of cells that `commandWorkbook` writes on its first sheet. */
export function commandSheetCells(spec: CommandWorkbookSpec): number {
  return commandModel(spec).get(COMMAND_SHEET)!.size;
}

function dataRows(spec: CommandWorkbookSpec): string {
  const out: string[] = [];
  for (let r = 0; r < spec.rows; r += 1) {
    const n = r + 1;
    const b = cellNumber(r, 1);
    const cells = [c(`A${n}`, cellNumber(r, 0)), c(`B${n}`, b)];
    if (spec.formulas) cells.push(c(`D${n}`, b * 2, { f: `B${n}*2` }));
    cells.push(c(`E${n}`, r % COMMAND_STRINGS, { t: 's' }));
    if (spec.wrapEvery && r % spec.wrapEvery === 0)
      cells.push(c(`G${n}`, wrappedText(n), { s: 1 }));
    out.push(row(n, cells));
  }
  return out.join('');
}

function calcChain(rows: number): Uint8Array {
  // The first item names sheet 1 (`@i`); a later item without `@i` keeps the sheet of the item
  // before it (18.6.1).
  const items = Array.from({ length: rows }, (_, r) =>
    r === 0 ? '<c r="D1" i="1"/>' : `<c r="D${r + 1}"/>`
  );
  return new TextEncoder().encode(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      `<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${items.join('')}</calcChain>`
  );
}

/** A workbook for the command work cases. Throws for a spec that the cases cannot use. */
export function commandWorkbook(spec: CommandWorkbookSpec): Uint8Array {
  if (!Number.isInteger(spec.rows) || spec.rows < 60 || spec.rows > 100_000)
    throw new Error('a command workbook needs 60 to 100,000 rows');
  if (spec.calcChain && !spec.formulas) throw new Error('a calculation chain needs formulas');
  const data: FixtureSheet = { name: COMMAND_SHEET, rows: dataRows(spec) };
  const locked: FixtureSheet = {
    name: LOCKED_SHEET,
    rows: Array.from({ length: LOCKED_ROWS }, (_, r) =>
      row(
        r + 1,
        Array.from({ length: LOCKED_COLS }, (_, x) => c(`${'ABCDE'[x]}${r + 1}`, cellNumber(r, x)))
      )
    ).join(''),
    beforeMerges: '<sheetProtection sheet="1"/>',
  };
  return buildXlsx({
    sheets: [data, locked],
    strings: Array.from({ length: COMMAND_STRINGS }, (_, i) => `s${i}`),
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>',
      ],
    },
    ...(spec.calcChain
      ? {
          extraParts: [
            [`/${CALC_CHAIN_PART}`, CALC_CHAIN_TYPE, calcChain(spec.rows), CALC_CHAIN_REL],
          ],
        }
      : {}),
  });
}
