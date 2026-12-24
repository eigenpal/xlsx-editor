// The value that a new record of a filtered list must take before the user can enter a cleared formula
// again (`filter-row-notices.ts`). The link `Bank!D3` above the new row 4 can need the balance in D4,
// and a total of C2:C5 needs the amount in C2. When the user cannot fill that cell, the formula must
// stay as it is, so the refusal gives the reason and no step.
//
// - The column takes no space (`x:col/@hidden`, `CT_Col`, ECMA-376 Part 1, 18.3.1.13, or a width of
//   0). The editor has no command that shows it.
// - A merged range outside the filter (`x:mergeCell/@ref`, `CT_MergeCell`, 18.3.1.54) covers the new
//   row, because it joins the rows on both sides. Inside the filter, the store refuses the row itself.
//
// The formula text gives the columns: each range that ends directly above the new row or starts
// directly below it, and each single cell there. A cell with a `$` row beside the filter is a rate,
// unless the store named the formula as a balance.
//
// Work: one formula text for each refusal. The answer for a row is kept for each revision of the
// sheet. It reads the shown columns and the merged ranges of the sheet, and no cell.

import { formatCellRef, sheetNameKey, type Element } from '../store/index.ts';
import { tokenizeFormula } from '../store/formula/tokenizer.ts';
import { mergedBoxesMeeting } from '../store/store/merge-cells.ts';
import type { TableRange } from '../store/workbook/table-types.ts';
import type { EditRefusal } from './cell-input.ts';
import { shownColumns } from './sheet-facts.ts';
import { runsMeet } from './shown-cells.ts';

/** The first and the last column of one reference, 0-based. */
export type Columns = readonly [left: number, right: number];

/**
 * The columns of the list where the formula `text` of the sheet `host` needs a value of a new record
 * at the 0-based row `at`.
 */
export function columnsNextTo(
  { text, host }: { readonly text: string; readonly host: string },
  { name, range }: { readonly name: string; readonly range: TableRange },
  at: number,
  isBalance: boolean
): readonly Columns[] {
  const read = tokenizeFormula(text);
  if (!read.ok) return [];
  const [, first, , last] = range;
  return read.tokens.flatMap((token): Columns[] => {
    if (token.kind !== 'reference' || !token.from.row || !token.from.col) return [];
    const { sheet, from, to = from } = token;
    if (sheet && (sheet.book !== undefined || sheet.sheets.length !== 1)) return [];
    if (sheetNameKey(sheet?.sheets[0] ?? host) !== sheetNameKey(name)) return [];
    const [row, end] = [token.from.row.index, to.row?.index ?? token.from.row.index];
    const [low, high] = [Math.min(row, end), Math.max(row, end)];
    if (high !== at - 1 && low !== at) return [];
    const [a, b] = [token.from.col.index, to.col?.index ?? token.from.col.index];
    const columns = [Math.min(a, b), Math.max(a, b)] as const;
    const inFilter = columns[0] <= last && columns[1] >= first;
    const rate = token.shape === 'cell' && token.from.row.absolute && !inFilter;
    return rate && !isBalance ? [] : [columns];
  });
}

/** The reason for a new row of the sheet with this name, for a refusal. */
export type TargetBlocker = (sheet: string) => Pick<EditRefusal, 'unchangeable' | 'causeCell'>;

/** Whether a merged range covers a cell that is not its top-left cell. All 0-based. */
export const coversCell = (root: Element, row: number, col: number): boolean =>
  mergedBoxesMeeting(root, [row, col, row, col]).some(([top, left]) => top !== row || left !== col);

/** The answers for each worksheet root, by the row and the columns. */
const known = new WeakMap<Element, Map<string, TargetBlocker | undefined>>();

function findBlocker(
  root: Element,
  at: number,
  needs: readonly Columns[]
): TargetBlocker | undefined {
  const blocked =
    (unchangeable: 'hidden-target' | 'merged-target', col: number): TargetBlocker =>
    (sheet) => ({ unchangeable, causeCell: `${sheet}!${formatCellRef({ row: at, col })}` });
  const shown = shownColumns({ root });
  for (const [left, right] of needs) {
    if (!runsMeet(shown, left, right)) return blocked('hidden-target', left);
    if (left !== right) continue;
    for (const [top, , bottom] of mergedBoxesMeeting(root, [at, left, at, left]))
      if (top < at && bottom >= at) return blocked('merged-target', left);
  }
  return undefined;
}

/**
 * Why the user cannot fill one of the columns `needs` in a new row `at` of a worksheet, or undefined.
 * `root` is the sheet before the row goes in.
 */
export function targetBlocker(
  root: Element,
  at: number,
  needs: readonly Columns[]
): TargetBlocker | undefined {
  if (needs.length === 0) return undefined;
  let answers = known.get(root);
  if (!answers) known.set(root, (answers = new Map()));
  const key = `${at}:${needs.join(';')}`;
  if (!answers.has(key)) answers.set(key, findBlocker(root, at, needs));
  return answers.get(key);
}
