/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The read-only workbook of one committed writer revision (server task 2.3; design section 2,
// steps 1 and 3). It reads the snapshot that the writer captured at the commit, through the read
// path of `workbook-source`, so a prepared command that is not durable is never visible. It shows
// stored values with their stale flags (`x:calcPr`, `CT_CalcPr`, ECMA-376 Part 1, 18.2.2;
// `x:sheetCalcPr`, `CT_SheetCalcPr`, 18.3.1.79) and evaluates nothing. Its revision is the
// logical revision of the session, never the store counter.
import type { ReadableWorkbook, ReaderFacts } from '../workbook/handlers';
import { NO_GENERATION } from '../workbook/protocol';
import {
  READ_MAX_BYTES,
  READ_MAX_CELLS,
  MIN_PAGE_BYTES,
  readStoredPage,
} from '../workbook-source/read-pages';
import type { WriterView } from './writer';

/** The readable workbook of one committed view. A new commit needs a new one. */
export function readableRevision(view: WriterView): ReadableWorkbook {
  const { snapshot, work } = view;
  const { inflation: _inflation, ...counts } = work;
  const facts: ReaderFacts = Object.freeze({
    work: Object.freeze(counts),
    sheets: snapshot?.sheets.length ?? 0,
    workbookStale: snapshot?.calc.fullCalcOnLoad ?? true,
    staleSheets: snapshot ? snapshot.sheets.reduce((n, s) => n + Number(s.stale), 0) : 0,
    formulaCells: null,
    evaluations: 0,
  });
  const workbook: ReadableWorkbook = {
    revision: view.revision,
    facts: () => facts,
    cells(sheet, area, from, maxCells, maxBytes) {
      // A committed package with no single sheet list has no sheet to read.
      if (!snapshot) return 'unavailable-sheet';
      const scope = { ...area, sheet, revision: snapshot.revision, generation: NO_GENERATION };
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
        // The scope comes from the view: a mismatch is a writer fault, never a file problem.
        throw new Error('inconsistent revision read');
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
  return Object.freeze(workbook);
}
