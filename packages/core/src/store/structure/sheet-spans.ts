// The span checks of the sheet ops that change the tab order (`sheet-ops.ts`). A sheet range
// (`Data:Third!A1`) spans the sheets between its ends in tab order, so a sheet move, or a sheet
// add between two sheets, can change what it spans while its text stays the same. The checks
// give the reason that refuses such an op, or undefined.

import { sheetsByKey, type WorkbookIndex } from '../workbook/workbook-index.ts';

/** The span check of a sheet added at `at`: a problem when it falls inside a sheet range. */
export function addSpanCheck(
  index: WorkbookIndex,
  at: number
): (first: string, last: string) => string | undefined {
  const position = (key: string): number | null | undefined => {
    const list = sheetsByKey(index, key);
    return list.length > 1 ? null : list[0]?.index;
  };
  return (first, last) => {
    const a = position(first);
    const b = position(last);
    if (a === null || b === null)
      return 'an end of the sheet range names more than one sheet without case';
    if (a === undefined || b === undefined) return undefined;
    return at > Math.min(a, b) && at <= Math.max(a, b)
      ? `the added sheet falls inside the sheet range ${first}:${last}`
      : undefined;
  };
}

/**
 * The check of a move for a sheet range: why the set of sheets between its ends changes, or
 * why its ends change order in the tab list, or undefined. A range whose end names no sheet
 * spans nothing before and after. A range whose end names two sheets without case
 * (`twinBlocker`) is refused, because its span is not known.
 */
export function spanCheck(
  index: WorkbookIndex,
  newPosition: ReadonlyMap<number, number>
): (first: string, last: string) => string | undefined {
  const at = (key: string): number | null | undefined => {
    const list = sheetsByKey(index, key);
    return list.length > 1 ? null : list[0]?.index;
  };
  const seen = new Map<string, string | undefined>();
  return (first, last) => {
    const key = `${first}\u0000${last}`;
    if (seen.has(key)) return seen.get(key);
    const a = at(first);
    const b = at(last);
    let reason: string | undefined;
    if (a === null || b === null)
      reason = 'an end of the sheet range names more than one sheet without case';
    else if (a !== undefined && b !== undefined) {
      const before = (p: number) => p >= Math.min(a, b) && p <= Math.max(a, b);
      const na = newPosition.get(a)!;
      const nb = newPosition.get(b)!;
      const after = (p: number) => p >= Math.min(na, nb) && p <= Math.max(na, nb);
      // A swap of the ends in tab order keeps the span, but no evidence shows that a workbook
      // with the swapped text opens, so it is refused too.
      if (a !== b && a < b !== na < nb)
        reason = `the move changes which end of the sheet range ${first}:${last} comes first`;
      else
        for (const s of index.sheets)
          if (before(s.index) !== after(newPosition.get(s.index)!)) {
            reason = `the move changes the sheets that the sheet range ${first}:${last} spans`;
            break;
          }
    }
    seen.set(key, reason);
    return reason;
  };
}
