/** Selection and keyboard navigation. The evidence rules of `support-matrix.ts` apply. */
import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const SELECTION_FEATURES: readonly SupportFeature[] = [
  {
    id: 'viewer.selection',
    name: 'Keyboard navigation and selection',
    category: 'viewer',
    status: 'supported',
    notes:
      'Arrows, Tab, Enter, Home, End, Page Up, and Page Down move the active cell. After Enter or Tab commits an edit, a click selects the cell under the pointer before the next screen update. A drag selects to the cell under the pointer. In the packaged layout, the status strip keeps its room directly after the grid. A message that comes, changes, or goes never moves or scrolls the cells. Enter still scrolls when the next row is out of view. In a layout with the status message at another place, a message can move, shorten, or scroll the grid. It then takes its room after the release of a press, or when the window loses the focus. When something else moves the grid during a press, a drag to the side stays on the pressed row. Shift extends the selection, and Mod with an arrow jumps to the edge of the data. Home goes to the start of the row, and with frozen columns it also scrolls the other columns back to their start. End goes to the last cell of the row that holds content. In an empty row, the active cell stays. Each of these keys brings the active row into view. Mod+Home selects the first cell, and with frozen rows or columns it also scrolls the other cells back to their start. Mod+End goes to the last row and column that hold content. The arrows, Tab, Enter, Home, End, Page Up, Page Down, Mod+Home, and Mod+End skip hidden rows and columns, however many there are. When no cell shows in that direction, the active cell stays. A merged range can show while its first row or column is hidden. Enter and the arrows then go from it to the nearest row and column that show. A text field and an open cell edit keep Home and End for their caret. F6 and Shift+F6 move focus between the menu bar, toolbar, formula bar, grid and footer. When a message does not fit, these keys also reach the Message details button. Outside a selection of many cells, Shift+Tab in column A and Tab in the last column move the focus out of the grid. A selection that is one merged cell is one cell for Tab and Enter, also when they commit a cell edit. Enter after one or more Tab moves goes to the row under the record, in the column where the moves started. This also applies when the record meets a merged range that starts in an upper row or goes on in the next row. During these moves, Tab and Shift+Tab go past a merged range in the row of the record. When no row shows under the record, Enter keeps the active cell. From any cell, Escape with nothing to cancel says how to leave, and the next Tab or Shift+Tab moves the focus out of the grid. Any other key except a modifier key alone, a press anywhere on the page, or a focus change cancels that exit. While the exit waits for Tab, a cue over the foot of the grid shows the same words. The accessible description of the grid names this exit and F6. Alt+Page Up and Alt+Page Down change the sheet. A press on a row heading, a column heading, or the corner selects whole rows, whole columns, or the whole sheet. A press or a drag with Shift extends the selection from its anchor to the pressed cell, row, or column. The active cell stays when the selection holds it. Otherwise the anchor becomes the active cell. When the grid shrinks, the moving corner of the selection stays in view. The active cell stays in view when both cells fit. This also applies when selection totals make the footer taller. During a drag, the grid scrolls for its new size at the release. Mod+A also selects the whole sheet. A press with Control (or Command, as set by the system) on a cell or a heading adds a new range to the selection. A drag from that press extends the new range. A workbook opens with the ranges of `x:selection/@sqref` and the active cell of `@activeCell` selected, in the range that `@activeCellId` names, at most 64 ranges. When that cell is in a hidden row or column, the next cell that shows is active. The active range gives that cell when it shows one. The file keeps its selection. A sheet with many merged ranges can open with fewer ranges, as each range grows over the merged ranges that it meets. A drag on a heading edge resizes only the band of whole columns or rows that holds that edge. Each range shows the selection tint and outline, and the headings of every range show as selected. Enter and Tab move through every range in order, and pass the cells that do not show. In a selection that shows no other cell, they leave the selection, as from one cell. A cell that takes no entry refuses typed text. They then keep the selection and the message until another key or a press moves the active cell. A save does not end that. The codes are `hidden-entry`, `locked`, `shared-formula`, and `cell-alternate-content`. A clear and a format command apply to every range in one undo step. Copy, cut, paste, merge, the decimal steps, and row or column inserts and deletes refuse a selection of several ranges. Their controls are disabled with the reason. The editor has no add mode on Shift+F8. The live region of the grid says the active cell or the selection when the selection moves, or when the focus enters the grid. A step that moves the focus and says its own words, such as a press on a sheet tab, says only those words. If a toolbar menu applies a format and focuses the grid, the live region says the change, or the active cell when its text stays. An edit can change the shown text of the active cell, such as a number format or a typed entry. The live region then says the active cell and its new text once, also on a selection of many cells. An edit that keeps the shown text says nothing, except a decimal step or a number format change. That edit says that the decimal places increased or decreased, or that the number format changed. An undo or a redo names its step, and the active cell when the step changed its text. When Enter or Tab moves the active cell inside a selection of many cells, the live region says the selection with the new active cell. When its words have more than 65,536 UTF-16 code units, the live region says their start and that the text continues.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/xlsx-editor.test.ts`,
        `${CORE}/editor/__tests__/grid-keys.test.ts`,
        `${CORE}/editor/__tests__/frozen-navigation.test.ts`,
        `${CORE}/editor/__tests__/several-ranges.test.ts`,
        `${CORE}/editor/__tests__/hidden-entry.test.ts`,
        `${CORE}/editor/__tests__/hidden-moves.test.ts`,
        `${CORE}/editor/__tests__/range-cycle.test.ts`,
        `${CORE}/editor/__tests__/tab-run-merged.test.ts`,
        `${CORE}/editor/__tests__/live-announce.test.ts`,
        `${CORE}/editor/__tests__/structure-editing.test.ts`,
        `${CORE}/editor/__tests__/cell-editing.test.ts`,
        `${CORE}/editor/__tests__/press-after-commit.test.ts`,
        `${CORE}/editor/__tests__/press-grid-moves.test.ts`,
        `${CORE}/editor/__tests__/grid-exit.test.ts`,
        `${CORE}/editor/__tests__/grid-entry.test.ts`,
        `${CORE}/editor/__tests__/window-keep.test.ts`,
        'packages/react/src/__tests__/adapter.test.tsx',
        'packages/react/src/__tests__/message-below.test.tsx',
        'packages/vue/test/message-below.test.ts',
        'packages/react/src/__tests__/frozen-navigation.test.tsx',
        'packages/react/src/__tests__/grid-entry.test.tsx',
        'packages/react/src/__tests__/editor-command.test.tsx',
        'packages/react/src/__tests__/window-resize.test.tsx',
        'packages/vue/test/frozen-navigation.test.ts',
        'packages/vue/test/grid-entry.test.ts',
        'packages/vue/test/editor-command.test.ts',
        'packages/vue/test/window-resize.test.ts',
      ],
    },
  },
  {
    id: 'viewer.selection-totals',
    name: 'Totals of the selected numbers',
    category: 'viewer',
    status: 'supported',
    notes:
      'A selection of more than one cell shows the sum, the average, and the count of its visible numbers in the footer. Hidden and filtered rows and hidden columns do not count. Rows and columns before a frozen band do not show, but no record hides them, so their numbers count. A cell in two overlapping ranges counts once. A merged cell counts once, with the value that it shows. Text does not count, also when it looks like a number. Booleans, dates, and times do not count. A number counts also when its number format shows other text or no text, such as `;;;`. The totals use the stored numbers before display rounding. Amounts that balance give 0, also when formulas calculated them. Typed numbers with up to 15 digits add exactly. The footer can show 0 for a rounding error in calculated numbers. The difference must be at most half a unit in the sixth decimal place. So a difference of 0.000001 or more always shows. For percentages, the limit is 0.000001%. A larger difference can also result from rounding. The footer then marks the sum and average with ≈. It asks you to check the amounts. This occurs mostly when calculated amounts are about 1,000,000,000 or more. The mark is an estimate from the size and the digits of the calculated numbers. A real difference can have it, and the rounding error of a long calculation can show without it. A small amount that is itself in a selected cell stays in the sum. The totals use the separators of the number locale and show at most six decimal places. When every number shows as a percentage, the sum and the average do too. The totals are complete or withheld. A selected formula result that can be out of date withholds them. So does a result that a connected session did not load, a formula with no result, and an error value. The footer then shows the reason. There is one exception when the selection has no numbers. If all missing or outdated results store text or errors, the footer gives no reason. In a connected session, an edit that waits for confirmation is not in the grid or in the totals yet. The editor does not calculate formulas for the totals. The editor stops after 32,768 reads of rows, columns and cells with content. It then withholds the totals. A sheet with many array formulas can reach a limit earlier. The totals use the cell format and ignore conditional number formats. Stored pivot table output counts as numbers. The totals hide while an open cell edit has changed text.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/selection-totals.test.ts`,
        `${CORE}/editor/__tests__/selection-totals-frozen.test.ts`,
        'packages/react/src/__tests__/selection-totals.test.tsx',
        'packages/vue/test/selection-totals.test.ts',
        'packages/vue/test/cross-adapter.test.ts',
      ],
    },
  },
];
