// Build the operations for a single cell entry.

import type { NumberLocale } from '../cascade/index.ts';
import type { GridPoint } from '../contracts/index.ts';
import { formatCellRef, type WorkbookOp } from '../store/index.ts';
import type { TypedEntry } from './cell-input.ts';
import type { EditTarget } from './editing-host.ts';
import { resolvedFormatAt, typedInput } from './editor-model.ts';
import { entryOps, formatsFit, lineBreakWrapOp } from './entry-ops.ts';

/**
 * The ops that write `text` to `cell` of `target`, and the entry that the text reads as. `commit`:
 * the cell editor commits the text.
 */
export function cellEntryOps(
  { pkg, index, entry: sheet, store }: EditTarget,
  cell: GridPoint,
  text: string,
  locale: NumberLocale,
  commit: boolean
): { readonly entry: TypedEntry; readonly ops: readonly WorkbookOp[] } {
  const part = sheet.partName;
  // A date cell (`t="d"`) shows its ISO 8601 text; ISO text typed in it stays a date.
  // A form such as `12%` also sets its number format on a General cell, in one undo step.
  const entry = typedInput(pkg, index, part, cell, text, locale);
  const ref = formatCellRef(cell);
  const { value, format } = entryOps(pkg, sheet.name, ref, entry);
  // Text that the cell editor commits with a line break turns on wrap text, so each line
  // shows; a value written by a command keeps the cell format.
  const wraps = () => resolvedFormatAt(pkg, index, part, cell).alignment.wrapText;
  const wrap = commit ? lineBreakWrapOp(pkg, sheet.name, ref, entry, wraps()) : undefined;
  const formats = [format, wrap].filter((o): o is WorkbookOp => o !== undefined);
  // A full styles part takes the value only (`formatsFit`), as a protected sheet does.
  const fits =
    formats.length > 0 && formatsFit(pkg, formats, formats.length, (o) => store.dryRun(o));
  return { entry, ops: fits ? [value, ...formats] : [value] };
}
