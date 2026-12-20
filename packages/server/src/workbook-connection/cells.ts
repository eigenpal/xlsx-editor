/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The cells of a connected view: a cell of a checked view page (`workbook/protocol.ts`, version 3)
 * as the client shows it, and the size of a page.
 *
 * - The state comes from the page, never from the text: a value of the result generation of the
 *   page (`origin: 'proven'`) is `current`; a value that a flag or an edit marks is `stale`; any
 *   other is the file's own `stored` value. The cached `x:v` of a formula cell (`CT_Cell`,
 *   ECMA-376 Part 1, 18.3.1.4; 18.3.1.96) is never shown as current unless it is proven.
 * - A value that the client cannot show is `error`, with no text: a value that the reader cannot
 *   read, a text past the client's 32,767 code units, or a host text that breaks those bounds.
 * - The default text is plain and deterministic: the shortest decimal that reads back to the same
 *   number, `TRUE` or `FALSE` (`ST_CellType` `b`, 18.18.11), the error code, the stored ISO text of
 *   a date, the string itself. A host may give its own formatter.
 */
import type { ViewCell } from '../workbook/protocol';
import { MAX_CELL_TEXT, type BridgeCell } from './contract';

/** A host formatter of one cell's shown text. It must be pure and bounded. */
export type CellText = (cell: ViewCell) => string;

/** The plain text of a stored or proven value, or `null` when the client cannot show it. */
export function plainText(cell: ViewCell): string | null {
  const v = cell.value;
  switch (v.kind) {
    case 'number':
      return Object.is(v.value, -0) ? '0' : String(v.value);
    case 'boolean':
      return v.value ? 'TRUE' : 'FALSE';
    case 'string':
    case 'error':
    case 'date':
      return v.value;
    case 'none':
      return '';
    case 'unknown':
    case 'too-large':
      return null;
  }
}

/** The client cell of one page cell. `text` is the host formatter, if any. */
export function connectionCell(cell: ViewCell, text?: CellText): BridgeCell {
  let shown = plainText(cell);
  if (shown !== null && text !== undefined) {
    let given: unknown;
    try {
      given = text(cell);
    } catch {
      given = null;
    }
    shown = typeof given === 'string' ? given : null;
  }
  if (shown === null || shown.length > MAX_CELL_TEXT)
    return Object.freeze({ row: cell.row, col: cell.col, text: '', state: 'error' });
  const state = cell.origin === 'proven' ? 'current' : cell.stale ? 'stale' : 'stored';
  const kind = cell.value.kind;
  // A custom formatter can change the spelling or add units. Never infer
  // its numeric type from the old value or from the appearance of the text.
  if (state === 'current' && text === undefined && kind !== 'unknown' && kind !== 'too-large')
    return Object.freeze({ row: cell.row, col: cell.col, text: shown, state, valueKind: kind });
  return Object.freeze({ row: cell.row, col: cell.col, text: shown, state });
}

/** The header bytes that a page costs, whatever its cells. */
export const PAGE_HEADER_BYTES = 40;
/** The fixed bytes of one cell beside its text: row, column, state with scalar tag and text length. */
export const CELL_FIXED_BYTES = 16;

/** UTF-8 bytes of `text`, an upper bound for a lone surrogate (three bytes). */
export function utf8Bytes(text: string): number {
  let n = 0;
  for (let i = 0; i < text.length; i += 1) {
    const u = text.charCodeAt(i);
    if (u < 0x80) n += 1;
    else if (u < 0x800) n += 2;
    else if (u >= 0xd800 && u <= 0xdbff && i + 1 < text.length) {
      const next = text.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        n += 4;
        i += 1;
      } else n += 3;
    } else n += 3;
  }
  return n;
}

/** The bytes of one cell on the page. At most 16 + 3 × 32,767: far below one page. */
export const cellBytes = (cell: BridgeCell): number => CELL_FIXED_BYTES + utf8Bytes(cell.text);
