// The stored form of an entered reference to the current row of a table, such as `Sales[@Qty]`.
//
// ECMA-376 Part 1, 18.17.2 gives no grammar for the bracketed items of a table reference, so it
// defines neither `@` nor `#This Row`. A formula that reads a column of its table takes the cell
// on its own row (`CT_TableFormula`, 18.5.1.1). The committed fixture `table-preview` stores that
// row as `Items[[#This Row],[Qty]]`, and its save check has no repair (`fixtures/save-check.json`).
// No record shows a file with `@`. So entry writes the long form into `x:f` (`CT_CellFormula`,
// 18.3.1.40). `structuredItems` gives the same items for both forms.
//
// This is a rule for new input only. A formula of the file keeps its text until a user enters
// that cell again. A reference with no table name keeps its text too: the text alone does not
// give its table, and no record shows either form without a name.
import { structuredItems } from '../table-edit/structured-spec.ts';

/**
 * The text of a structured reference with a table name as entry stores it: `Sales[@Qty]` gives
 * `Sales[[#This Row],[Qty]]`. Any other form is returned as it is. Undefined for an `@` form
 * that has no long form with the same items.
 */
export function currentRowText(text: string): string | undefined {
  const open = text.indexOf('[');
  const at = text.indexOf('@', open);
  if (open <= 0 || at < 0 || text.slice(open + 1, at).trim() !== '') return text;
  const rest = text.slice(at + 1, -1);
  const columns = rest.trim();
  const body =
    columns === ''
      ? '[#This Row]'
      : `[[#This Row],${columns.startsWith('[') ? columns : `[${rest}]`}]`;
  const items = structuredItems(text.slice(open));
  const stored = structuredItems(body);
  if (!items || JSON.stringify(items) !== JSON.stringify(stored)) return undefined;
  return text.slice(0, open) + body;
}
