/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The read-only workbook of one committed writer revision (server task 2.3; design section 2,
// steps 1 and 3; server task 3.7). It reads the snapshot that the writer captured at the commit,
// through the read path of `workbook-source`, so a prepared command that is not durable is never
// visible. It evaluates nothing and imports no evaluator: a read never runs the graph. Its revision
// is the logical revision of the session, never the store counter.
//
// - A stored value is the file's: the cached `x:v` of a formula cell (`CT_Cell`, ECMA-376 Part 1,
//   18.3.1.4; 18.3.1.96) is an imported cache, `origin: 'stored'`. It is stale with the flags of
//   the file (`x:calcPr`, `CT_CalcPr`, 18.2.2; `x:sheetCalcPr`, `CT_SheetCalcPr`, 18.3.1.79). A
//   committed value edit of a workbook with a formula sets `x:calcPr/@fullCalcOnLoad` in the same
//   transaction (the store, `store/store/calc.ts`), so every cache is stale after it.
// - With a published result generation of the same revision (`workbook-results`), each value
//   that its proof layer holds is `origin: 'proven'` and not stale. The generation is used only
//   when it serves this view: the same snapshot object and logical revision, and a proof layer
//   that `proofLayer` made for that snapshot with the generation's sequence. Any other generation,
//   such as the published generation of an earlier revision after an edit, or an object that a
//   host built, proves nothing: the workbook then serves generation 0, stored values only.
// - Every page and cursor names the revision and the generation (`readStoredPage` refuses any
//   other), so a read never mixes two revisions or two generations.
import type { ResultGeneration } from '../workbook-results/types';
import type { ReadableWorkbook, ReaderFacts } from '../workbook/handlers';
import { NO_GENERATION } from '../workbook/protocol';
import { statedCalcMode } from '../workbook-source/calc-mode';
import { proofMismatch, type ProofLayer } from '../workbook-source/proven-source';
import {
  READ_MAX_BYTES,
  READ_MAX_CELLS,
  MIN_PAGE_BYTES,
  readStoredPage,
} from '../workbook-source/read-pages';
import type { WriterView } from './writer';

const U32_MAX = 0xffff_ffff;

/**
 * The proof layer of `generation` when it serves `view`, else null. Each field is read once, and
 * the checks compare object identity, so a getter or a copy cannot pass for the ledger's object.
 */
function servingProof(
  view: WriterView,
  generation: ResultGeneration | null | undefined
): ProofLayer | null {
  if (generation === null || generation === undefined || typeof generation !== 'object')
    return null;
  const snapshot = view.snapshot;
  if (!snapshot) return null;
  const { snapshot: pinned, proof, sequence, identity } = generation;
  if (pinned !== snapshot || (identity?.revision as number | undefined) !== view.revision)
    return null;
  if (!Number.isSafeInteger(sequence) || sequence < 1 || sequence > U32_MAX) return null;
  if (proof === null || typeof proof !== 'object' || proofMismatch(snapshot, proof)) return null;
  return proof.generation === sequence ? proof : null;
}

/**
 * The readable workbook of one committed view, with the proven values of `generation` when it
 * serves that view. A new commit or a new publication needs a new one.
 */
export function readableRevision(
  view: WriterView,
  generation?: ResultGeneration | null
): ReadableWorkbook {
  const { snapshot, work } = view;
  const proof = servingProof(view, generation);
  const served = proof?.generation ?? NO_GENERATION;
  const { inflation: _inflation, ...counts } = work;
  const facts: ReaderFacts = Object.freeze({
    work: Object.freeze(counts),
    sheets: snapshot?.sheets.length ?? 0,
    workbookStale: snapshot?.calc.fullCalcOnLoad ?? true,
    staleSheets: snapshot ? snapshot.sheets.reduce((n, s) => n + Number(s.stale), 0) : 0,
    // The mode that a calculation request of this revision must name (`request/plan.ts`).
    calcMode: snapshot ? statedCalcMode(snapshot) : null,
    formulaCells: null,
    evaluations: 0,
  });
  const workbook: ReadableWorkbook = {
    revision: view.revision,
    generation: served,
    ...(proof ? { writerToken: generation!.identity.writerToken } : {}),
    facts: () => facts,
    cells(sheet, area, from, maxCells, maxBytes) {
      // A committed package with no single sheet list has no sheet to read.
      if (!snapshot) return 'unavailable-sheet';
      const scope = { ...area, sheet, revision: snapshot.revision, generation: served };
      const read = readStoredPage(snapshot, proof, {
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
          // Only the generation of this workbook can prove a value.
          if (cell.origin === 'proven' && served === NO_GENERATION)
            throw new Error('unexpected calculation result');
          const { derived, row, col, formula, value, origin } = cell;
          // A scoped calculation can expire a reader of a volatile formula
          // without a workbook edit. The file's x:calcPr flags alone cannot
          // vouch for a stored x:v in that generation (CT_CalcPr, 18.2.2).
          const stale =
            cell.stale ||
            (proof !== null && origin === 'stored' && (formula || derived === 'array'));
          return { row, col, formula, stale, value, origin, ...(derived && { derived }) };
        }),
        next: next && { row: next.row, col: next.col },
      };
    },
  };
  return Object.freeze(workbook);
}
