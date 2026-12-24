/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A trusted synthetic reader double for the workbook handler tests. Its input is a tiny JSON
// description, never a package: the handlers must work with any reader behind the seam. It
// reports the stored values that the description names and never evaluates. Like a sparse
// reader it visits listed and unlisted keys under a visit budget, and it charges its pages with
// the page estimate of the seam (64 bytes of header, 24 bytes per cell beside its text). Fault
// switches break one rule of the reader contract each, so a test can prove that the handler
// checks it.
import type { ReadableWorkbook, ReaderOpen, ReaderPage, WorkbookReader } from '../handlers';
import type { CellArea, ViewCell, ViewValue } from '../protocol';

/** One stored key. `v` absent: a key without a value (a formatted empty cell), never listed. */
export interface SyntheticCell {
  readonly r: number;
  readonly c: number;
  readonly v?: ViewValue;
  readonly f?: boolean;
}

export interface SyntheticBook {
  readonly sheets: readonly (readonly SyntheticCell[])[];
  /** `x:calcPr/@fullCalcOnLoad`: every formula cell is stale. */
  readonly stale?: boolean;
  /** Formula count known in constant work, or absent for `null`. */
  readonly formulas?: number;
}

export interface ReaderFaults {
  /** Give cells in reverse order. */
  reverse?: boolean;
  /** Report one evaluation at open. */
  evaluates?: boolean;
  /** Give a cell outside the asked area. */
  outside?: boolean;
  /** Give a cursor that does not advance. */
  stuck?: boolean;
  /** Give `none` on a value cell. */
  noneOnValue?: boolean;
  /** Ignore the byte estimate: give more than the bound holds. */
  overfill?: boolean;
  /** Give formula cells as fresh in a workbook marked for full calculation on load. */
  freshFormula?: boolean;
}

export const encodeBook = (book: SyntheticBook): Uint8Array =>
  new TextEncoder().encode(JSON.stringify(book));

const estimate = (v: ViewValue): number =>
  24 + ('value' in v && typeof v.value === 'string' ? new TextEncoder().encode(v.value).length : 0);

export class SyntheticReader implements WorkbookReader {
  opens = 0;
  visits = 0;
  readonly faults: ReaderFaults;
  readonly budget: number;

  constructor(faults: ReaderFaults = {}, budget = 1000) {
    this.faults = faults;
    this.budget = budget;
  }

  open(bytes: Uint8Array, revision: number): ReaderOpen {
    this.opens++;
    let book: SyntheticBook;
    try {
      book = JSON.parse(new TextDecoder().decode(bytes)) as SyntheticBook;
    } catch {
      return { ok: false, refusal: 'unreadable-package' };
    }
    if (!Array.isArray(book?.sheets)) return { ok: false, refusal: 'no-workbook' };
    const stale = book.stale === true;
    const sheets = book.sheets.map((cells) =>
      [...cells].sort((a, b) => (a.r === b.r ? a.c - b.c : a.r - b.r))
    );
    const cellCount = sheets.reduce((sum, sheet) => sum + sheet.length, 0);
    const faults = this.faults;
    const reader = this;
    const workbook: ReadableWorkbook = {
      revision,
      facts: () => ({
        // This synthetic reader has one record, with no compression or XML overhead.
        work: {
          compressedBytes: bytes.length,
          entries: 1,
          expandedBytes: bytes.length,
          xmlParts: 1,
          parsedElements: 1 + cellCount,
          cells: cellCount,
          peakXmlDecodeBytes: bytes.length * 2,
        },
        sheets: sheets.length,
        formulaCells: book.formulas ?? null,
        workbookStale: stale,
        staleSheets: stale ? sheets.length : 0,
        calcMode: 'auto',
        evaluations: faults.evaluates === true ? 1 : 0,
      }),
      cells(
        sheet: number,
        area: CellArea,
        from,
        maxCells,
        maxBytes
      ): ReaderPage | 'unknown-sheet' | 'page-too-small' {
        const keys = sheets[sheet];
        if (keys === undefined) return 'unknown-sheet';
        const out: ViewCell[] = [];
        let bytes = 64;
        let visits = 0;
        for (const key of keys) {
          const inside =
            key.r >= area.r0 && key.r <= area.r1 && key.c >= area.c0 && key.c <= area.c1;
          if (!inside || key.r < from.row || (key.r === from.row && key.c < from.col)) continue;
          if (visits >= reader.budget) return { cells: out, next: { row: key.r, col: key.c } };
          visits++;
          reader.visits++;
          if (key.v === undefined) continue;
          const formula = key.f === true;
          const value: ViewValue = faults.noneOnValue === true ? { kind: 'none' } : key.v;
          const cell: ViewCell = {
            row: key.r,
            col: key.c,
            value,
            formula,
            stale: formula && stale && faults.freshFormula !== true,
            origin: 'stored',
          };
          const size = estimate(value);
          if (out.length >= maxCells || (faults.overfill !== true && bytes + size > maxBytes)) {
            if (out.length === 0) return 'page-too-small';
            return { cells: out, next: { row: key.r, col: key.c } };
          }
          bytes += size;
          out.push(faults.outside === true ? { ...cell, row: area.r1 + 1 } : cell);
        }
        if (faults.reverse === true) out.reverse();
        if (faults.stuck === true) return { cells: out, next: { ...from } };
        return { cells: out, next: null };
      },
    };
    return { ok: true, workbook };
  }
}
