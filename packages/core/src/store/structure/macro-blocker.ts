// The macro rule of the structure blockers (`blockers.ts`): a workbook that holds macros refuses
// every edit that moves or renames a reference, and every sheet op that changes the tab order.
// Kept apart from `blockers.ts` so that file stays within its line cap; `blockers.ts` exports
// it again, so its callers did not change.

import { asciiFold } from '@eigenpal/ooxml-core';
import { contentTypeOf, relationshipsOf, type XlsxPackage } from '../package/package.ts';
import type { WorkbookIndex } from '../workbook/workbook-index.ts';
import type { OpRejection } from '../store/ops.ts';
import { blocked } from './sheet-cells.ts';

/**
 * The relationship from a macro-enabled workbook to its macro part. ECMA-376 does not define it.
 * The macro code can name any sheet or cell, and the editor never reads or rewrites it, so the
 * part refuses every edit that moves or renames a reference, with the subject kind `macros`.
 */
const MACRO_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaproject';
/** The relationship types of a macro sheet, folded: the sheet and its international form. */
const MACRO_SHEET_RELS: ReadonlySet<string> = new Set(
  ['xlmacrosheet', 'xlintlmacrosheet'].map(
    (t) => `http://schemas.microsoft.com/office/2006/relationships/${t}`
  )
);

/**
 * The refusal of an edit in a workbook that holds macros, with `reason`, or undefined. Macro code
 * can name any cell or sheet, and can read a sheet by its position; the editor never rewrites it.
 * A workbook holds macros when it has a workbook relationship of the macro project type, or a
 * macro sheet: a sheet whose relationship has a macro sheet type, or whose part has a content
 * type of the `macrosheet` family. The schema defines `CT_Macrosheet` (sml.xsd), but no part
 * clause defines its content type or these relationship types, so they are matched by name.
 * ECMA-376 Part 2, 6.5.3.4 compares relationship types with case; the match here folds ASCII
 * case on purpose, so it refuses more, never less.
 */
export function macroBlocker(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  reason: string
): OpRejection | undefined {
  const rels = relationshipsOf(pkg, index.mainPart);
  const rel = rels.find((r) => asciiFold(r.type) === MACRO_REL);
  if (rel) return blocked(rel.target ?? rel.type, reason, { kind: 'macros' });
  const sheetRels = new Set(
    rels.filter((r) => MACRO_SHEET_RELS.has(asciiFold(r.type))).map((r) => r.id)
  );
  const sheet = index.sheets.find(
    (s) =>
      (s.relId !== undefined && sheetRels.has(s.relId)) ||
      (s.partName && asciiFold(contentTypeOf(pkg, s.partName) ?? '').includes('macrosheet'))
  );
  return sheet ? blocked(sheet.name, reason, { kind: 'macros' }) : undefined;
}
