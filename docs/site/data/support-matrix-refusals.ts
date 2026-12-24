/**
 * The rows of the support matrix for refused edits. `support-matrix.ts` lists them in its order;
 * the rules of that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const REFUSAL_FEATURES: readonly SupportFeature[] = [
  {
    id: 'viewer.text-entry-notice',
    name: 'Notice for a number, a date, or a time that stays text',
    category: 'viewer',
    status: 'supported',
    notes:
      'A typed or pasted value can stay text because the editor cannot read it as a number, a date, or a time. The number locale and the date order of the cell decide. With US English rules, `1,2`, `1.166,67`, and `2026-02-31` stay text. So does `12/30/2026` in a `dd/mm/yyyy` cell. The editor does not guess the value, and the other cells of a paste keep their values. A notice in the status strip names the cell and says that totals can leave it out. It also shows an example that the locale reads and that fits the number format of the cell. The example is a number, a percent, an ISO 8601 date, or a time such as `18:30`. So `18.30` in an `h:mm` cell asks for a time. The notice shows for a cell with a number, date, or time format. In a General cell, the editor checks the cell above. It shows the notice if that cell contains a number or already has a text notice. For a paste, that is the cell above the pasted block. A month name counts only in a cell that holds dates. So does a date with a two-digit year or with no year. A month name in another language counts only with a day and a four-digit year. The notice stays until the user corrects or clears each such cell of the sheet. A leading apostrophe or the Text format also ends the notice for a cell. After the user adds an apostrophe before the same text, an undo of another edit does not bring the notice back. An undo of the Text format brings it back. When a paste also leaves data below a table, both notices show. The notice of the table comes first, and the notice of the text is short. The short notice names the cell and the problem, and it counts the other cells. A warning about a replaced formula in a calculated column also takes priority. The notice follows undo and redo. So an undo of a correction brings back the text and its notice. In a connected editor, the notice shows after the writer confirms the entry. Each entry of a list counts, also when earlier entries still wait for confirmation. The editor tracks at most 1,000 such cells. This limit includes cells whose notice only an undo can bring back. After a larger paste, the count is a lower limit. The notice can then end while cells past the limit still hold text. No notice shows for a label or for a number with a unit, such as `12 kg`. A time gives no notice in a cell that holds no times. The editor skips cells with the Text format. Text in the opened file, copied cells, and a cell that moved after its entry give none either. No notice shows when the locale reads the entry as a different value, such as `1,234`.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/text-entries.test.ts`,
        `${CORE}/editor/__tests__/connected-text-entries.test.ts`,
        `${CORE}/editor/__tests__/paste-notices.test.ts`,
        'packages/react/src/__tests__/text-entry-notice.test.tsx',
        'packages/vue/test/text-entry-notice.test.ts',
      ],
    },
  },
  {
    id: 'refusals.structural',
    name: 'Structural edits over content that holds references',
    category: 'refusals',
    status: 'supported',
    notes:
      'Insert and delete are refused when preserved content can refer to the moved cells. That content is a chart, a pivot table, or a sheet that is not a worksheet, anywhere in the workbook. On the sheet, it is any element or related part outside a fixed allowlist. Examples are conditional formatting, data validation, a table, a filter, and comments. It is also a table or query table on another sheet that names the sheet. It is also a workbook part outside a fixed allowlist, such as data connections or macros. A formula or a defined name inside `mc:AlternateContent` that the edit would change refuses it too. So does content that a drawing reaches. That content is a part that a drawing links to and that names the sheet or cannot be read as text. It is also a hyperlink to a place in the workbook, or a shape whose text links to a cell. When the linked content cannot be read or is missing, the refusal says that the editor cannot check it. It does not name a reference to change. The refusal names the content in words, such as "conditional formatting on sheet Data", and keeps the part path in its detail for logs. Other editing stays available.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/macro-enabled.test.ts`,
        `${CORE}/store/__tests__/structure-refusals.test.ts`,
        `${CORE}/store/__tests__/metadata-movement.test.ts`,
        `${CORE}/store/__tests__/structure-cases.test.ts`,
        `${CORE}/store/__tests__/structure-wrapped.test.ts`,
        `${CORE}/store/__tests__/drawing-link-refusals.test.ts`,
        `${CORE}/editor/__tests__/unchecked-link-text.test.ts`,
        `${CORE}/editor/__tests__/structure-editing.test.ts`,
        `${CORE}/editor/__tests__/toolbar-commands.test.ts`,
      ],
    },
  },
  {
    id: 'refusals.whole-sheet',
    name: 'Structural edits on a whole-sheet selection',
    category: 'refusals',
    status: 'supported',
    notes:
      'Insert and delete are refused when the whole sheet is selected, because they would act on every row or column. The toolbar disables them with the reason.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/structure-editing.test.ts`,
        `${CORE}/editor/__tests__/toolbar-commands.test.ts`,
      ],
    },
  },
  {
    id: 'refusals.cells',
    name: 'Cell edits that would break the file',
    category: 'refusals',
    status: 'supported',
    notes:
      'An edit inside an array formula or a data table is refused and writes nothing, also when its master is inside `mc:AlternateContent`. Text typed in such a cell is refused. So is text typed in a shared formula master that cannot change alone, or in a cell with another form of its value. Enter, Shift+Enter, Tab, and Shift+Tab then stay in the cell and say the reason again. So the next value replaces no other cell. An arrow, a press, or a reference goes on. With no typed text, these keys move. While a clear of the selection would change a formula range, Clear contents and Clear all are disabled. Their reason names the range, or the shared formula master to leave out. When the formula of a shared child would move out of the grid, those controls stay enabled. The clear is then refused when it runs. Formula text that cannot be read is refused, and so is R1C1 formula text. Formula text with a character that XML cannot hold is also refused. Typed formula text that calls a function outside the predefined functions of ECMA-376 Part 1, 18.17.7, is refused. A column width or a row height outside its limits is refused. A value edit, a paste, a clear, or a cut of a cell that holds another form of its value is refused with `cell-alternate-content`. A cut of a wrapped formula is the exception. The message names the cell. That form is markup compatibility content other than the value, or an element in another namespace with value content in it. A cut of a cell whose formula is inside `mc:AlternateContent` gives `copy-wrapped-formula`, as its copy does. A cut of a cell whose only value is in markup compatibility content is refused with `cut-wrapped-value`. A value edit, a clear, or a paste keeps each other child of a cell in its place. A column width edit is refused when an `x:cols` after the first has an attribute that the merge of the column lists would drop. An edit that would leave a namespace prefix undeclared is refused with `invalid-part`.',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/cell-children.test.ts`,
        `${CORE}/store/__tests__/namespace-declarations.test.ts`,
        `${CORE}/store/__tests__/store-ops.test.ts`,
        `${CORE}/store/__tests__/edit-safety.test.ts`,
        `${CORE}/store/__tests__/formula-edits.test.ts`,
        `${CORE}/store/__tests__/formula-scan.test.ts`,
        `${CORE}/store/__tests__/axis-size.test.ts`,
        `${CORE}/editor/__tests__/cell-editing.test.ts`,
        `${CORE}/editor/__tests__/formula-entry.test.ts`,
        `${CORE}/editor/__tests__/clipboard.test.ts`,
        `${CORE}/editor/__tests__/resize.test.ts`,
      ],
    },
  },
  {
    id: 'refusals.codes',
    name: 'Refusal codes and messages',
    category: 'refusals',
    status: 'supported',
    notes:
      'A refused edit writes nothing and returns one code, with a message in the shared strings. Cell codes: `unknown-sheet`, `bad-reference`, `bad-value`, `text-too-long`, `invalid-sheet`, `cell-alternate-content`, `shared-formula`. That refusal protects an array or data table formula range, an unreadable shared master, or a shared child that would move out of the grid. The array or data table master can be inside `mc:AlternateContent`. It also protects a shared master whose child has its `x:f` there. Its message names the cell or the formula range that blocks the edit, and the cell whose formula the editor cannot rewrite for a shared master. Formula codes: `unreadable-formula`, `formula-syntax`, `r1c1-formula`, `unknown-formula-reference`, `invalid-character`, `unsupported-function`, `formula-reference`. The last one refuses a press that cannot add a reference to the open formula. `unfinished-name` refuses the commit of a cell edit whose last typed name starts a function name and has no definition. Format codes: `bad-format`, `unreadable-number-format`, `range-too-large`, `clear-too-large`, `decimals-too-large`, `decimals-unchanged`, `style-limit`. Workbook codes: `not-editable`, `unsupported-package`, `invalid-part`, `stale-revision`, `save-failed`, `open-failed`. The packaged File > Open shows the last one for a picked file that the editor cannot open, and keeps the open workbook. Structure codes: `structure-blocked`, `grid-full`, `whole-sheet`. A command that acts on one range refuses a selection of several ranges with `multiple-ranges`. Sheet codes: `sheet-range-blocked`, `sheet-name-too-long`, `sheet-name-invalid`, `sheet-name-taken`, `sheet-name-ambiguous`, `last-sheet`, `bad-position`. Clipboard codes: `merged-range`, `paste-html`, `clipboard-read`, `clipboard-write`, `copy-too-large`, `copy-conditional-limit`, `copy-array-formula`, `copy-unreadable-formula`, `copy-wrapped-formula`, `paste-unreadable-formula`, `paste-name-scope`, `paste-reference-outside`, `cut-wrapped-value`, `cut-expired`, `copy-expired`. Resize codes: `bad-size`, `too-many-rows`, `resize-anchor`. Merge codes: `merge-one-cell`, `merge-overlap`, `merge-drops-values`. History codes include `nothing-to-undo` and `nothing-to-redo`. While a formula waits for a reference, `edit-pending` refuses redo, decimal steps and sheet commands. While the formula shows another sheet, it also refuses saves and other commands. The code `history-limit` refuses an edit when one undo or redo step exceeds the history byte limit. Name box codes: `go-to-reference`, `go-to-name`, `go-to-sheet`. A range past `MAX_SELECTION_RANGES`, from a press or from the name box, is refused with `too-many-ranges`. Input method code: `composing`. Load code: `loading`, which refuses every command, a save included, while a workbook loads. Dropped edit code: `edit-dropped`, which no command returns: the snapshot keeps it when the editor drops an open edit with changed text. A refused save keeps its code in the snapshot, marked as a save, and its message says that the workbook was not saved. Each refusal has one whole-sentence message in the catalog, and the status strip shows it. A message that does not fit is cut, and the Message details button opens the full text over the grid, with the mouse or from F6. The full text never covers the active cell. The default layout keeps formula and connection warnings visible beside a refusal. Each warning has a short form for small screens. An on-screen keyboard or the end of the window can hide the strip. The message then moves up over the grid and does not cover the open cell edit. The tests use a simulated keyboard. Table names and headers use `table-name-invalid`, `table-name-taken`, `table-headers-invalid` and `table-header`. Range checks use `table-overlap` and `table-range-invalid`. Other table checks use `table-unknown`, `table-unverified`, `table-reference` and `table-destructive`. An unknown operation returns `unsupported-op`. Hidden row and column codes: `hidden-cells`, `hidden-ranges`, `hidden-delete`, `hidden-merge`, `hidden-entry`. The last one refuses text typed in a hidden active cell. Mode code: `view-mode`. Protection code: `locked`. Its lock field names the rule that refused it: cell, format, structure, size, merge, or workbook. The workbook rule refuses a sheet add, rename, delete, or move. A refused commit of an open cell edit keeps the cell editor open, and its message tells the user to cancel the cell edit.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/cell-editing.test.ts`,
        `${CORE}/editor/__tests__/refusal-text.test.ts`,
        `${CORE}/editor/__tests__/refusal-lift.test.ts`,
        `${CORE}/editor/__tests__/strip-details.test.ts`,
        `${CORE}/editor/__tests__/strip-warnings.test.ts`,
        `${CORE}/editor/__tests__/toolbar-commands.test.ts`,
        `${CORE}/store/__tests__/edit-safety.test.ts`,
        `${CORE}/store/__tests__/sheet-ops.test.ts`,
        `${CORE}/store/__tests__/formula-scan.test.ts`,
        `${CORE}/editor/__tests__/clipboard.test.ts`,
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        `${CORE}/editor/__tests__/formula-unfinished.test.ts`,
        `${CORE}/editor/__tests__/hidden-entry.test.ts`,
        `scripts/check-support-matrix.test.ts`,
      ],
    },
  },
];
