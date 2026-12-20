/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cached results write of one save copy, with a bounded fallback for a refusal of core
// (server task 2.4; design section 5, "Save and recovery"; spec "Safe save and reopen").
//
// Core refuses a result for a cell that it cannot own: for example a cell whose `x:v`
// (ECMA-376 Part 1, 18.3.1.96) holds markup that a write would drop, or a cell inside
// `mc:AlternateContent` (Part 3, 7.5). It refuses a current sheet whose part holds a formula that
// the server cannot read, and a current workbook with such a sheet. A refusal names the cell as
// `<sheet>!<ref>`, or the sheet. A sheet name can hold `!`, so one subject can name a sheet and a
// cell of another sheet: each fallback applies to all of them. Such a cell keeps its markup and
// its cache, and the save stays incomplete; nothing is fabricated:
//
// - A refused cell of the write leaves the write: it keeps its prior cache. Its sheet is not
//   current, so `x:sheetCalcPr/@fullCalcOnLoad` (`CT_SheetCalcPr`, 18.3.1.79) is set.
// - A refused current sheet, or a current sheet with a refused cell that the write does not name,
//   becomes not current.
// - Each fallback also makes the workbook not current (`x:calcPr`, `CT_CalcPr`, 18.2.2).
//
// Each fallback must change the write, and at most `MAX_WRITE_FALLBACKS` apply. A refusal that
// changes nothing, or one more, ends the save with that refusal.
import {
  cachedResultsWrite,
  parseCellRef,
  type CachedResults,
  type CachedSheet,
  type OpRejection,
  type SaveCopyStore,
} from '@xlsx-editor.dev/core/store';

/** The most refusals of core that one save copy falls back from. */
export const MAX_WRITE_FALLBACKS = 16;

/** A cell that core refused, by its raw sheet name and its reference. */
export interface RefusedCell {
  readonly sheet: string;
  readonly ref: string;
  readonly code: OpRejection['code'];
}

export type FallbackWrite =
  | {
      readonly ok: true;
      /** The results that core wrote. */
      readonly results: CachedResults;
      /** The cells of the plan that core refused, which keep their prior cache. */
      readonly refused: readonly RefusedCell[];
    }
  | { readonly ok: false; readonly rejection: OpRejection };

/**
 * The results with one fallback from `rejection`, or undefined when the refusal names nothing
 * that a fallback can change. A subject of `<sheet>!<ref>` can also be the name of another sheet,
 * because a sheet name can hold `!`: the fallback then applies to every sheet and cell that the
 * subject can name. Each such change keeps a prior cache or sets a flag, so the save stays honest.
 */
function fallBack(
  results: CachedResults,
  rejection: OpRejection
): { results: CachedResults; refused: RefusedCell[] } | undefined {
  const subject = rejection.subject;
  if (subject === undefined) return undefined;
  const refused: RefusedCell[] = [];
  let changed = false;
  const sheets: CachedSheet[] = results.sheets.map((s) => {
    // The sheet itself: a current sheet becomes not current.
    if (s.sheet === subject) {
      if (!s.current) return s;
      changed = true;
      return { ...s, current: false };
    }
    // A cell of the sheet: the cell leaves the write and keeps its prior cache.
    if (!subject.startsWith(`${s.sheet}!`)) return s;
    const ref = subject.slice(s.sheet.length + 1);
    if (!parseCellRef(ref)) return s;
    const at = s.cells.findIndex((c) => c.ref === ref);
    if (at >= 0) {
      changed = true;
      refused.push(Object.freeze({ sheet: s.sheet, ref, code: rejection.code }));
      return { ...s, current: false, cells: s.cells.filter((_, k) => k !== at) };
    }
    // A cell of a current sheet that the write does not name.
    if (!s.current) return s;
    changed = true;
    return { ...s, current: false };
  });
  if (changed) return { results: { sheets, workbookCurrent: false }, refused };
  // A sheet that the write does not name, which a current workbook needs.
  if (results.workbookCurrent) return { results: { sheets, workbookCurrent: false }, refused };
  return undefined;
}

/** Write `results` on `store`, falling back from at most `MAX_WRITE_FALLBACKS` refusals. */
export function writeWithFallback(store: SaveCopyStore, results: CachedResults): FallbackWrite {
  const refused: RefusedCell[] = [];
  let current = results;
  for (let tries = 0; ; tries += 1) {
    const written = store.transact([cachedResultsWrite(current)], { baseRevision: 0 });
    if (written.ok) return { ok: true, results: current, refused: Object.freeze(refused) };
    const next = tries < MAX_WRITE_FALLBACKS ? fallBack(current, written.rejection) : undefined;
    if (!next) return { ok: false, rejection: written.rejection };
    refused.push(...next.refused);
    current = next.results;
  }
}
