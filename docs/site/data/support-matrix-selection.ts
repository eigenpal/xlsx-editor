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
      'Arrows, Tab, Enter, Home, End, Page Up, and Page Down move the active cell. After Enter or Tab commits an edit, a click selects the cell under the pointer before the next screen update. Shift extends the selection, and Mod with an arrow jumps to the edge of the data. Home goes to the start of the row, and with frozen columns it also scrolls the other columns back to their start. End goes to the last cell of the row that holds content. In an empty row, the active cell stays. Each of these keys brings the active row into view. Mod+Home selects the first cell, and with frozen rows or columns it also scrolls the other cells back to their start. Mod+End goes to the last row and column that hold content. Home, End, Page Up, Page Down, Mod+Home, and Mod+End skip hidden rows and columns, as the arrows do. A text field and an open cell edit keep Home and End for their caret. F6 and Shift+F6 move the keyboard among the toolbar, the grid, and the footer. Outside a selection of many cells, Shift+Tab in column A and Tab in the last column move the focus out of the grid. A selection that is one merged cell is one cell for Tab and Enter, also when they commit a cell edit. From any cell, Escape with nothing to cancel says how to leave, and the next Tab or Shift+Tab moves the focus out of the grid. Any other key except a modifier key alone, a press anywhere on the page, or a focus change cancels that exit. While the exit waits for Tab, a cue over the foot of the grid shows the same words. The accessible description of the grid names this exit and F6. Alt+Page Up and Alt+Page Down change the sheet. A press on a row heading, a column heading, or the corner selects whole rows, whole columns, or the whole sheet. A press or a drag with Shift extends the selection from its anchor to the pressed cell, row, or column. The active cell stays when the selection holds it. Otherwise the anchor becomes the active cell. Mod+A also selects the whole sheet. A press with Control (Command on Apple platforms) on a cell or a heading adds a new range to the selection. A drag from that press extends the new range. A workbook opens with the ranges of `x:selection/@sqref` and the active cell of `@activeCell` selected, in the range that `@activeCellId` names, at most 64 ranges. When that cell is in a hidden row or column, the next cell that shows is active. The active range gives that cell when it shows one. The file keeps its selection. A sheet with many merged ranges can open with fewer ranges, as each range grows over the merged ranges that it meets. A drag on a heading edge resizes only the band of whole columns or rows that holds that edge. Each range shows the selection tint and outline, and the headings of every range show as selected. Enter and Tab move through every range in order. A clear and a format command apply to every range in one undo step. Copy, cut, paste, merge, the decimal steps, and row or column inserts and deletes refuse a selection of several ranges. Their controls are disabled with the reason. The editor has no add mode on Shift+F8. The live region of the grid says the active cell or the selection when the selection moves, or when the focus enters the grid. A step that moves the focus and says its own words, such as a press on a sheet tab, says only those words. If a toolbar menu applies a format and focuses the grid, the live region says the change, or the active cell when its text stays. An edit can change the shown text of the active cell, such as a number format or a typed entry. The live region then says the active cell and its new text once, also on a selection of many cells. An edit that keeps the shown text says nothing, except a decimal step or a number format change. That edit says that the decimal places increased or decreased, or that the number format changed. An undo or a redo names its step, and the active cell when the step changed its text. When Enter or Tab moves the active cell inside a selection of many cells, the live region says the selection with the new active cell. When its words have more than 65,536 UTF-16 code units, the live region says their start and that the text continues.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/xlsx-editor.test.ts`,
        `${CORE}/editor/__tests__/grid-keys.test.ts`,
        `${CORE}/editor/__tests__/frozen-navigation.test.ts`,
        `${CORE}/editor/__tests__/several-ranges.test.ts`,
        `${CORE}/editor/__tests__/hidden-entry.test.ts`,
        `${CORE}/editor/__tests__/live-announce.test.ts`,
        `${CORE}/editor/__tests__/structure-editing.test.ts`,
        `${CORE}/editor/__tests__/cell-editing.test.ts`,
        `${CORE}/editor/__tests__/press-after-commit.test.ts`,
        `${CORE}/editor/__tests__/grid-exit.test.ts`,
        `${CORE}/editor/__tests__/grid-entry.test.ts`,
        'packages/react/src/__tests__/adapter.test.tsx',
        'packages/react/src/__tests__/frozen-navigation.test.tsx',
        'packages/react/src/__tests__/grid-entry.test.tsx',
        'packages/react/src/__tests__/editor-command.test.tsx',
        'packages/vue/test/frozen-navigation.test.ts',
        'packages/vue/test/grid-entry.test.ts',
        'packages/vue/test/editor-command.test.ts',
      ],
    },
  },
];
