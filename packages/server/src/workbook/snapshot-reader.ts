/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The read-only worker. A stored x:v (ECMA-376 Part 1, 18.3.1.96, ST_Xstring) on
 * x:c (18.3.1.4, CT_Cell) is the last result of x:f (18.3.1.40, CT_CellFormula).
 * Reading that result gives no proof of its inputs. This path has no calculation layer.
 */
import { statedCalcMode } from '../workbook-source/calc-mode';
import {
  MIN_PAGE_BYTES,
  READ_MAX_BYTES,
  READ_MAX_CELLS,
  readStoredPage,
} from '../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../workbook-source/snapshot';
import type { ReadableWorkbook, WorkbookReader } from './handlers';
import { MAX_SHEETS, NO_GENERATION, OPEN_REVISION } from './protocol';

/**
 * Version 1 accepts only the original file. Wire revisions are positive, while a new
 * store starts at zero. Keep the two revision spaces separate, also for its cursors.
 */
export const snapshotReader: WorkbookReader = {
  open(bytes, revision) {
    if (revision !== OPEN_REVISION) return { ok: false, refusal: 'limit' };
    const opened = openWorkbookSnapshot(bytes);
    if (!opened.ok) return opened;
    if (opened.counts.inflation !== 'complete') return { ok: false, refusal: 'unreadable-package' };
    const { snapshot } = opened;
    if (snapshot.sheets.length > MAX_SHEETS) return { ok: false, refusal: 'limit' };
    // Report the stored flags and mode of x:calcPr and x:sheetCalcPr (CT_CalcPr, 18.2.2 and
    // CT_SheetCalcPr, 18.3.1.79). Do not enumerate cells to count formulas on open.
    const facts = Object.freeze({
      work: opened.counts,
      sheets: snapshot.sheets.length,
      workbookStale: snapshot.calc.fullCalcOnLoad,
      staleSheets: snapshot.sheets.reduce((n, sheet) => n + Number(sheet.stale), 0),
      calcMode: statedCalcMode(snapshot),
      formulaCells: null,
      evaluations: 0,
    });
    const workbook: ReadableWorkbook = {
      revision,
      facts: () => facts,
      cells(sheet, area, from, maxCells, maxBytes) {
        const scope = {
          ...area,
          sheet,
          revision: snapshot.revision,
          generation: NO_GENERATION,
        };
        const read = readStoredPage(snapshot, null, {
          ...scope,
          after: { ...scope, row: from.row, col: from.col },
          maxCells: Math.min(maxCells, READ_MAX_CELLS),
          maxBytes: Math.min(maxBytes, READ_MAX_BYTES),
        });
        if (!read.ok) {
          if (read.refusal === 'bad-limit' && maxBytes < MIN_PAGE_BYTES) return 'page-too-small';
          if (
            read.refusal === 'unknown-sheet' ||
            read.refusal === 'unavailable-sheet' ||
            read.refusal === 'page-too-small'
          )
            return read.refusal;
          // The worker built the scope and validated the query before reading. An internal
          // mismatch is a reader fault. Do not report a missing worksheet to the caller.
          throw new Error('inconsistent snapshot read');
        }
        const { cells, next } = read.page;
        return {
          cells: cells.map((cell) => {
            if (cell.origin !== 'stored') throw new Error('unexpected calculation result');
            const { derived, row, col, formula, stale, value, origin } = cell;
            return { row, col, formula, stale, value, origin, ...(derived && { derived }) };
          }),
          next: next && { row: next.row, col: next.col },
        };
      },
    };
    return { ok: true, workbook: Object.freeze(workbook) };
  },
};
