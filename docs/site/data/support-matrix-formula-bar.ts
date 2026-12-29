/**
 * The rows of the support matrix for the formula bar: the content field, which edits the
 * active cell, and the name box, which selects a typed reference. `support-matrix.ts` lists
 * them in its order; the rules of that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const FORMULA_BAR_FEATURES: readonly SupportFeature[] = [
  {
    id: 'editing.formula-bar',
    name: 'Formula bar input',
    category: 'editing',
    status: 'partial',
    notes:
      'Typing in the content field of the formula bar edits the active cell. The grid shows the same text as you type. Enter, Tab, Shift+Enter, and Shift+Tab commit and move, and Escape cancels. Alt+Enter adds a line break. A refused commit keeps the text in the field and shows the reason. Text for an active cell in a hidden row or column, or under a merged cell, is refused with `hidden-entry`. Text for a locked cell is refused with `locked`. Text for a cell of an array formula or data table range is refused with `shared-formula`. Text for a cell with another form of its value is refused with `cell-alternate-content`. After each of these refusals, Enter and Tab stay in the field, and Escape goes to the grid. An input method composes with no early commit. A text with more than one line shows a line count. A press on it, or on the gap beside the field, puts the caret at the end of the shown line, in view. With Shift, while the field has the keyboard, the press extends the text selection. The field is read-only in view mode. For a formula cell, the field shows a direct `x:f` first. Else it reads the `mc:AlternateContent` wrappers in document order: in each, `mc:Fallback` first, then each `mc:Choice`. A shared formula child in a branch shows the formula of its master, moved to the child, when the master holds its `x:f` directly. A cell with an empty `x:f` has no formula text, so the field shows the value. No reference measures which wrapped formula a consumer reads (approximation "Wrapped formula values"). The field shows a cell text of more than 65,536 UTF-16 code units shortened and read-only, with a note. F2 in the grid edits the cell. An edit applies only a text of at most 32,767 UTF-16 code units, the limit of a cell value.',
    evidence: {
      approximations: ['wrapped-formula-values'],
      saveVerified: ['basic-values'],
      tests: [
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        `${CORE}/editor/__tests__/several-ranges.test.ts`,
        `${CORE}/editor/__tests__/stale-notice.test.ts`,
        'packages/react/src/__tests__/formula-bar.test.tsx',
      ],
    },
  },
  {
    id: 'editing.formula-point-mode',
    name: 'Point to cells while you type a formula',
    category: 'editing',
    status: 'partial',
    notes:
      'Start a formula in a cell or the formula bar. At an argument, point to a cell or drag over a range. The draft shows the reference. A caret key returns the grid highlight to the reference at the caret. To point to cells of another worksheet, press its tab first. The formula bar then names the original cell and sheet. It shows the text, the insertion point, the reference colors and the function list, also when the formula started in the grid. The editor quotes the sheet name when necessary. Enter stores the formula in the original cell. Escape restores the original sheet and selection. While you type an argument on the original sheet, Escape first hides help. A click on help leaves the draft unchanged. The first arrow key moves from the selected cell or range end on the active sheet. The grid outlines the referenced cells of the shown sheet and the range under the pointer. A reference has the same color in the editor and the grid. Move the pointer over a reference to emphasize its outline. In an open edit, hold Shift and press a cell to extend the reference at the caret from its first cell. For example, `=SUM(D5:D14)` becomes `=SUM(D5:D24)`. With one end of the range selected, only that end moves. A reference to whole columns or rows refuses this press with `formula-reference`. Hold Control or Command and select another cell or range, also on another worksheet, to add an argument. This works in listed functions that take a series of arguments, such as `SUM`. The caret can be after a reference, a name that the workbook defines, a number, or a complete expression such as `B2*2`. With the caret there in the formula bar, the same press also starts the edit of a stored formula. Where it cannot add an argument to a stored formula, the press adds the cell to the selection and starts no edit. With the caret after the last closing parenthesis, the press is refused with `formula-reference` instead. A press with no modifier key moves the active cell. During an edit, in another place inside the parentheses, or with another modifier key, the press is refused with `formula-reference` and the draft stays. A press on a column heading, a row heading, or the corner of the sheet with a modifier key is refused in the same way. After a refused commit, the press can only fill a missing value. Elsewhere inside the parentheses, it shows the reason of that commit again. If you close the parenthesis too early, the press still adds the argument. This works when the whole formula is one such function, as in `=SUM(B1:B2)`, and the caret is after its last parenthesis. The argument goes before that parenthesis. The caret stays after it. In another complete formula with a closing parenthesis, such as `=SUM(B1:B2)*2`, a press with a modifier key other than Shift is refused with `formula-reference`. The draft stays open. Without a pointer, an arrow key picks the cell beside the edited cell where the formula needs a value. The next arrow key moves the picked reference, and Shift with an arrow key extends or shrinks the range. The keys pass over hidden rows and columns, stop at the edges of the sheet, and keep a reference that you typed. After a pick, Control or Command with an arrow key goes to the edge of the data, also with Shift. A refused commit keeps the pick, so the keys go on. After a commit refuses the text of a formula, an arrow key that picks no cell moves the caret, until the text changes. A run of arrow keys makes one undo step. F2 switches the arrow keys between the caret and the cells. While a formula is open, the formula bar shows what the arrow keys do at the caret and after F2. It also shows this for a reference that you select in a stored formula in the formula bar, before an edit starts. In an editor less than 1100 pixels wide, the text is short, with one line for the arrow keys and one for F2. Below 640 pixels, it does not show. The live region says each new use after F2. An edit of a stored formula starts with the caret. There, an arrow key picks after an operator, a comma, or an opening parenthesis that you type. Select a reference or one end of a range to replace it with a press, or with F2 and an arrow key. A press also replaces a selected name or number, such as `Revenue` in `=SUM(Revenue)`. Where a reference cannot stand, such as in an array constant, the press is refused with `formula-reference`. During an edit, the same applies with a part of a name or a number selected, or with selected text in another constant. F4 cycles through absolute and relative references. During the edit, Undo restores the previous reference and text selection. One drag makes one step. Redo restores the chosen range. A missing closing parenthesis, extra closing parenthesis or missing double quote can show a correction. A refused function name with one letter typed twice, such as `SUMM`, shows the predefined function that fits. The message names a character that can only be in quoted text, such as `×` in `=D5×E5`. It shows the operator or the quotation mark to use instead, when there is one. A semicolon between arguments shows that a comma belongs there. The function name and the comma each show only when that change alone makes the formula acceptable. Neither shows when the formula has an array constant or a reference to another workbook. A formula with both commas and semicolons between arguments gets the general message. A call with fewer arguments than its function needs, such as `=ROUND(F20)`, is refused with `formula-syntax`. The message names the missing argument and shows the call, in the words of the argument hint. It does the same when the closing parenthesis is missing too. This check covers the functions with argument hints and only the commit of an open edit. An empty argument after a comma, such as `=ROUND(F20,)`, and a call that the stored formula already had both commit. One more such call is refused. `IF` with one argument also commits. The draft stays as typed. You can also choose a visible worksheet from the list and type the cell address, or type the full reference. A sheet tab keeps the formula open after a pick or at an empty argument. It also does this with the caret or selection on a reference or with one name or number selected. The next press on that sheet writes there. At any other place, the tab commits a complete formula. While another sheet shows, a save, the other edits and a press that adds no reference are refused with `edit-pending`. The draft stays, and the message tells the user to press Enter to finish the edit or Escape to cancel it. A tab press that keeps the formula needs a formula bar and a unique sheet name, and cannot replace only one end of a range. Otherwise the sheet, the text and its selection stay, with `edit-pending`. You cannot add or rename sheets during a pick, at an empty argument or while another sheet shows. A pick does not write a reference to a range of sheets or to another workbook. The list also offers defined names for cells and ranges in the workbook or on the sheet of the formula. It omits hidden names. After you type a complete name such as `=INDEX`, an offered function comes before a worksheet with the same name. Function suggestions and argument hints cover a subset of the predefined functions. Suggestions do not calculate a result. While the list is open, Left and Right move the caret and do not enter the formula. The arrow keys then move the caret until the text changes or you press F2. Tab or Enter completes a suggested name such as `=su`. Another key, a press, a sheet tab or a save does not store that incomplete name. The commit is refused with `unfinished-name`, and the draft stays with the reason. A name that the workbook holds commits as typed, also when it is hidden, a constant or on one sheet only. A name in the stored formula and a pasted formula commit too. A name before more of the formula, such as `=Rate*2`, also commits. A name that only starts a worksheet name or a defined name has no such check.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/formula-draft.test.ts`,
        `${CORE}/editor/__tests__/formula-arrows.test.ts`,
        `${CORE}/editor/__tests__/formula-arrows-edit.test.ts`,
        `${CORE}/editor/__tests__/formula-cue.test.ts`,
        `${CORE}/editor/__tests__/formula-list-caret.test.ts`,
        `${CORE}/editor/__tests__/formula-refused-caret.test.ts`,
        `${CORE}/editor/__tests__/formula-add-reference.test.ts`,
        `${CORE}/editor/__tests__/formula-extend-reference.test.ts`,
        `${CORE}/editor/__tests__/formula-press-moves.test.ts`,
        `${CORE}/editor/__tests__/formula-closed-call.test.ts`,
        `${CORE}/editor/__tests__/formula-draft-history.test.ts`,
        `${CORE}/editor/__tests__/formula-sheet-tab.test.ts`,
        `${CORE}/editor/__tests__/formula-other-sheet.test.ts`,
        `${CORE}/editor/__tests__/formula-other-sheet-add.test.ts`,
        `${CORE}/editor/__tests__/formula-sheet-replace.test.ts`,
        `${CORE}/editor/__tests__/formula-selected-operand.test.ts`,
        `${CORE}/editor/__tests__/formula-stand-in.test.ts`,
        `${CORE}/editor/__tests__/formula-toolbar-history.test.ts`,
        `${CORE}/editor/__tests__/formula-bar-pick-scroll.test.ts`,
        `${CORE}/editor/__tests__/formula-drag-scroll.test.ts`,
        `${CORE}/editor/__tests__/formula-parentheses.test.ts`,
        `${CORE}/editor/__tests__/refusal-text.test.ts`,
        `${CORE}/editor/__tests__/formula-menu.test.ts`,
        `${CORE}/editor/__tests__/formula-ink.test.ts`,
        `${CORE}/editor/__tests__/formula-names.test.ts`,
        `${CORE}/editor/__tests__/formula-point.test.ts`,
        `${CORE}/editor/__tests__/formula-outlines.test.ts`,
        `${CORE}/editor/__tests__/formula-choices.test.ts`,
        `${CORE}/editor/__tests__/formula-suggest.test.ts`,
        `${CORE}/editor/__tests__/formula-unfinished.test.ts`,
        `${CORE}/editor/__tests__/formula-arguments.test.ts`,
        'packages/react/src/__tests__/formula-draft.test.tsx',
        'packages/vue/test/formula-draft.test.ts',
        'packages/react/src/__tests__/formula-bar.test.tsx',
        'packages/vue/test/formula-bar.test.ts',
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        `${CORE}/editor/__tests__/cell-editing.test.ts`,
      ],
    },
  },
  {
    id: 'viewer.name-box',
    name: 'Name box: go to a cell, a range, or a defined name',
    category: 'viewer',
    status: 'supported',
    notes:
      'Enter in the name box selects a typed cell, range, whole columns, or whole rows, with an optional sheet name, in any letter case. A defined name goes to its range when its text is one reference with a sheet name; another defined name is refused with `go-to-name`. A sheet that is not a visible worksheet is refused with `go-to-sheet`, and other text with `go-to-reference`. Several references, space delimited (`B2:C4 E5` or `A:A C:C`), select those ranges on the shown sheet. A sheet name with a space cannot be one of them. Whole rows and columns, alone or in a list, do not grow over merged cells. The first cell that shows in the range, or in the last of several ranges, is active. A range that shows no cell, such as one hidden cell, keeps its first cell active. More than `MAX_SELECTION_RANGES` references are refused with `too-many-ranges`. With several ranges selected, the name box shows the active cell, and Enter with no typed text keeps every range.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        'packages/react/src/__tests__/formula-bar.test.tsx',
      ],
    },
  },
];

export const FORMULA_ENTRY: SupportFeature = {
  id: 'editing.formulas',
  name: 'Enter formulas',
  category: 'editing',
  status: 'supported',
  notes:
    'The formula (`x:f`) is stored with no cached value (`x:v`). Formula references and defined names treat `A03` and `A3` as the same cell. An edit to a shared formula master unshares its children. When the `x:f` of a child is inside `mc:AlternateContent` in its cell, an edit or a clear of its master is refused. A clear that also clears that child is refused with `cell-alternate-content`, as is any edit of a cell with a formula there. New calls in typed and pasted formulas must use predefined names from ECMA-376 Part 1, 18.17.7. Only ASCII letters match without regard to case. The editor refuses other calls with `unsupported-function`. A recognized spelling alone gives no calculation support. New formula text that has a symbol, typographic punctuation, or a hidden character outside quoted text, such as `=D5×E5` or `=“Kitchen”`, is refused with `unreadable-formula`. Letters of all scripts, and each name that the workbook holds, are accepted. A formula that the workbook holds keeps its stored text.',
  evidence: {
    saveVerified: ['basic-values', 'formulas'],
    tests: [
      `${CORE}/store/__tests__/formula-edits.test.ts`,
      `${CORE}/store/__tests__/formula-characters.test.ts`,
      `${CORE}/editor/__tests__/formula-characters.test.ts`,
      `${CORE}/editor/__tests__/clipboard-cases.test.ts`,
      `${CORE}/store/__tests__/formula-scan.test.ts`,
      `${CORE}/editor/__tests__/cell-editing.test.ts`,
      `${CORE}/store/formula/__tests__/tokenizer.test.ts`,
    ],
  },
};
