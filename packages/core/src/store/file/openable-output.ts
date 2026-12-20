// The output check of the save session (change `workbook-everyday-editing`, task 1.2): the bytes
// that a save writes or a recovery copy keeps must open in the editor again. A package that reads
// is not enough. The editor opens a workbook only when its workbook part lists a sheet
// (`x:sheets`, `CT_Sheets`, ECMA-376 Part 1, 18.2.20; `x:sheet`, `CT_Sheet`, 18.2.19) that is
// visible (`x:sheet/@state`, `ST_SheetState`, 18.18.68, default `visible`) and whose part is a
// worksheet. That is the rule of `openingSheet` in the editor; a test keeps the two equal.

import { readXlsx } from '../package/package.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';

/** Why output does not open, or the count of its parts. */
export type OutputCheck =
  { readonly ok: true; readonly parts: number } | { readonly ok: false; readonly reason: string };

/**
 * Whether `bytes` read as a workbook that the editor opens: a workbook part with at least one
 * visible sheet whose part is a worksheet. It reads the bytes once and keeps nothing.
 */
export function checkOutput(bytes: Uint8Array): OutputCheck {
  const read = readXlsx(bytes);
  if (!read.ok) return { ok: false, reason: read.error.reason };
  const index = workbookIndex(read.pkg);
  if (!index) return { ok: false, reason: 'no-workbook-part' };
  const shows = index.sheets.some((s) => s.state === 'visible' && s.kind === 'worksheet');
  if (!shows) return { ok: false, reason: 'no-visible-worksheet' };
  return { ok: true, parts: read.pkg.parts.size };
}
