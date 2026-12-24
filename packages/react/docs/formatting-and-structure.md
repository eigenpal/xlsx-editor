# Format cells and change the structure

This guide describes cell formats, the format state of the snapshot, row and column inserts and deletes, and merged cells. For setup, see the [package README](../README.md).

## Format cells

To format the selected cells, call `applyFormat()` on the editor with the properties to set. Each cell keeps the properties that you do not set. The editor stores the result as a cell format (`x:xf` in `x:cellXfs`, ECMA-376 Part 1, 18.8.45 and 18.8.10), and the cell names it by index in `x:c/@s`. One call is one undo step:

<!-- sample: guide-apply-format -->

```tsx
ref.current?.getEditor()?.applyFormat({
  bold: true,
  fill: { type: 'solid', color: 'FFF2CC' },
  borders: { edges: 'outline', style: 'thin' },
  numberFormat: { code: '0.00' },
});
```

Give one of `id` and `code` in `numberFormat`. A patch that gives both is refused with `bad-format`. The `id` is a number format id (`x:numFmt/@numFmtId`): a built-in id of ECMA-376 Part 1, 18.8.30, or a custom id of the workbook. The `code` is a format code (`x:numFmt/@formatCode`). A border `style` is an `ST_BorderStyle` value (ECMA-376 Part 1, 18.18.3), such as `thin`.

The editor also has `toggleFormat()` for bold, italic, and underline, `clearValues()`, `clearFormats()`, and `clearAll()`. A format command that would create more than 16,384 new cells (one whole row), such as a format on a whole column or on the whole sheet, is refused with the reason `range-too-large`. A clear of formats writes a plain cell in each empty position that shows a row or column format, with the same limit, and is refused past it with the reason `clear-too-large`. The snapshot holds these refusals in `formatRefusal` and `clearRefusal`. When hidden rows or columns split the selection into too many parts, a clear is refused with the reason `hidden-ranges`. The snapshot holds the refusal of a clear of values in `clearValuesRefusal`.

## Read the format state

The editor snapshot holds the format of the active cell in `activeFormat`. Its `numberFormat` holds the format id, the code of the id in the number locale, and `hasCode`. `hasCode` is `false` when the id has no code in the workbook or the number locale, so the cell shows General.

`decimalSteps` holds the state of the two decimal steps on the selection, in `increase` and `decrease`. Each is `null` when at least one selected cell can step. Otherwise it holds the refusal that the step gives, with the reason in `reason`, as [Decimal places](toolbar-and-keyboard.md#decimal-places) describes. `selectionSingle` is `true` when the selection is one cell or exactly one merged range.

The state reads the stored cells, and it is not the enabled state of the controls. View mode, input method composition, a protected sheet, and a cell edit with changed text also disable both controls. So read the enabled state only from `toolbarCommandState()` or `useEditorCommand()`, as for every other control.

If a true conditional formatting rule changes the state of a format control at the active cell, `conditionalFormat` holds the format state that the grid shows; otherwise it is `null`. A rule that changes only strike, superscript or subscript (`x:vertAlign`), or the underline style gives `null`, because no control shows them. A differential format does not apply alignment, so the alignment controls never get a hint. The format commands read and set the cell format in `activeFormat`.

If the sheet has conditional formatting that the grid can leave out, `conditionalHidden` is `true`, and the editor shows a notice. The causes are a rule that the engine does not evaluate, rules past the read limits, more shown rules or ranges than the caps of one cell or one row can take, rules in `x:extLst`, and a layout that ran out of its check budget. After a budget cut, the notice stays until the shown sheet changes or another workbook opens, and `conditionalFormat` is `null` until then.

## Insert and delete rows and columns

To insert or delete rows and columns, select whole rows or columns by their headings, or select a cell, and call `insertRows()`, `deleteRows()`, `insertColumns()`, or `deleteColumns()` on the editor. Rows go in above the selection, and columns to the left of it. Every reference in the workbook moves with the cells: formulas on every sheet, defined names, merged ranges, hyperlinks, column widths, and drawings. A reference to a deleted cell becomes `#REF!`.

If the workbook holds content that refers to cells and that the editor cannot move, such as conditional formatting, data validation, a table, or a chart, the command is refused with the reason `structure-blocked`, and the message names that content in words, such as "conditional formatting on sheet Data" or "the defined name Rates". The part path stays in the refusal's `subject` and `detail`, for logs.

On a sheet with a filter (`x:autoFilter`, ECMA-376 Part 1, 18.3.1.2), the editor inserts or deletes one record at a time, and the filter range follows. The new row gets the cell formats of its neighbor and stays empty. A row inserted directly below the last record stays outside the filter, and `snapshot().rowsBelowFilter` then says so for the shown sheet. A new amount typed or pasted there gives the same notice, also after a date or a name in that row, and beside entries that the workbook already held there. When `rowsBelowFilter.more` is `true`, the editor stopped reading at `last`, so more entries can follow. A subtotal of the new rows, such as `=SUM(C6:C8)`, ends them. `rowsBelowFilter.unclear` lists the rows whose formula can be a total, so ask the user to check them. `rowsBelowFilter.refusal` says why the list takes no new record, for example in view mode, on a protected sheet or with conditional formatting, so don't ask for a row then. When `rowsBelowFilter.lastHidden` is `true`, the grid doesn't show the last record, so ask for a row above another one. When merged cells stop a row above the last record, `rowsBelowFilter.insertAbove` gives the row to insert above. A refusal there has `belowFilter` set, and its `record` holds the same three fields. When every record is hidden, `lastHidden` is `true` too, so also say how to keep the record below the list. It is refused when a total lower on the same sheet ends at that record, or when a running balance continues below the filter. Rows outside the filter range follow the usual rules. The command is refused with one of these reasons:

- `filter-header`: the selection to delete holds the header row.
- `filter-last-record`: the delete would leave the filter with no record.
- `filter-hidden-record`: the record to delete is in a hidden row.
- `filter-row-count`: the selection holds more than one row and meets a record.
- `filter-range-start` and `filter-range-end`: a range starts just below the new row or ends just above it, so a total would leave out the new record. A balance that subtracts such a range from a total, such as `=SUM(C$1:C$5)-SUM(C$1:C3)` in D4, gets the same code, because the balance of an older record would change. So does a filled column of such balances on another sheet, also when its total is in a cell of that sheet, and a filled column of opening balances such as `=SUM(Bank!C$1:C1)`. Outside the list, the same formula can be an opening balance or a closing balance, so each repeated balance there refuses a row next to its range. A header, a label, or an empty cell doesn't change this, and `about.kind` is then `unclear-balance` in most cases. The named cell can be right without the new row. Note its formula, clear it, insert the row, and enter it with the new row numbers. `snapshot().insertSteps` gives the text for each cell, in `formulas` or in `cellFormulas`. Include the new amount only if it belongs in that balance: an opening balance after the new record needs it, and a month-end closing balance needs a late payment of its month. Also check the cells that link to it. Directly below the last record, these codes also mean that one range of a filled balance includes the new row and another one doesn't.
- `filter-record-chain`: a formula reads single records next to the new row, or a range of one record, so it would skip the new record. Examples are a running balance, also one that takes the amounts through other columns or that is on another sheet, a sum of single cells, a total that adds other sums of the records (`H4=H2+H3` with `H2=F2` and `H3=F3+F4+F5`), a link to the balance directly above the new row (`Report!B2=Bank!D3` for a new row 4, with `about.kind` `unclear-balance`), and a comparison with the record above. With the newest record first, a link to the latest balance (`Report!A1=Bank!E2`) refuses a new first record, because it would keep the older balance. This includes a balance that subtracts the newer records from a total, such as `=SUM(C$1:C$5)-SUM(C$1:C2)+C2` in E2. A fixed value with a `$` row, such as the rate in `C3*$H$2`, is not refused. Neither is a summary beside the list whose totals take the new record, such as `H4=H2-H3`, or a link to the closing balance.
- `filter-record-used`: a formula or a defined name refers directly to the record to delete, or to a cell in its row that takes an amount of the record, such as the net amount `F3=C3-D3`, the running balance `F3=SUM(C$1:C3)`, or a column that takes one value for each record from another sheet (`F3=Report!C3`, `F4=Report!C4`). With `causeCell`, a cell of the record adds amounts of other records, such as the total of a group `D3=SUM(C2:C3)`, and a range such as `SUM(D2:D5)` would lose them with no error. A total for a key, such as `D3=SUMIF(A$2:A$5,A3,C$2:C$5)`, is one too: the same range in the total of another key is no proof that the amounts stay. Enter the formula of that cell in a record that stays, clear the cell, then delete the row.
- `filter-formula-missing`: a formula that was cleared for a new row is still missing, so nothing can check it for the next record. Enter it with the current row numbers, or enter a text if it is no longer needed. Then insert or delete the record.
- `filter-protected`: the sheet is protected. Protection that allows row edits still keeps the records of a filter.

A filter with a sort state, or with content that the editor cannot read, refuses every row command with `structure-blocked`. An insert also gets this code, with `about` naming the filter and `causeUnreadable` set, when the links between the formulas of the records take more steps than the store checks. For a refusal that a formula or a defined name causes, `about` names it, such as `{ kind: 'cell', name: 'Bank!D4' }`. Each filter refuses the column commands. In the snapshot, `structureRefusal` then stays `null` and `columnStructureRefusal` holds the reason. The filter does not run again after an edit.

A refusal ends with the next selection. So `snapshot().insertSteps` keeps the steps of a refused record on each sheet: `change` the named cell, `insert` the row, then `fill` the cleared cells. For `fill`, `insertSteps.formulas` gives two formulas with the row numbers after the insert, when they are certain: the result of `opening` counts the new amount, and the result of `closing` leaves it out. Ask the user which one the cell needs. With no certain formula, `cellFormulas` can hold the old one as `moved`. If the entered formula then doesn't take the new row, the step is `check` with no `totals`, so ask the user to check the result. The text also says how to change a cell that links to the named cell. A `filter-record-chain` refusal has `headerTotal` when one range from the header row, such as `=SUM(F$1:F5)`, gives the same result and takes each new record. A refusal has `unchangeable` when the user can't change the formula or the defined name that it names: `locked`, `hidden-cell`, `merged-cell`, `hidden-sheet`, `defined-name` or `formula`. It is `hidden-target` or `merged-target` when the formula needs a value in a cell of the new row that the user can't fill, and `causeCell` names that cell. Give the reason then, because the `change` step isn't possible. `insertSteps.restore` lists the cells that the user cleared before that refusal, which need their formulas again. The steps stay when the user undoes an edit from before the refusal. They end when the user undoes the clear. While a cleared cell is empty, the next new or deleted record is refused with `filter-formula-missing`, also after the user closes the notice, and that refusal shows the steps again. The file does not keep them, so a reopened workbook with a cleared cell shows no steps. If `insertSteps.changed` is true, a changed key affected an existing row. For example, a new date can exclude a payment from a daily total or count it twice. The editor also checks a changed key after you reopen the workbook. `XlsxEditor.StatusMessage` shows both notices with a close button. In your own chrome, call `dismissRowNotice('insertSteps')` or `dismissRowNotice('rowsBelowFilter')` on the editor to close one.

To show a refusal in your own chrome, call `refusalText(refusal, t, snapshot().numberLocale)` of `@xlsx-editor.dev/core/editor`. The number locale groups the digits of a number in the message, such as a cell limit. Inside `XlsxEditor.Root`, get `t` from `useTranslation()` of `@xlsx-editor.dev/react`. Outside it, call `translatorFor(locale)` of `@xlsx-editor.dev/react` with the same `locale` that you pass to the root. A refusal is a typed code with fields, not a catalog key, so a host can branch on the code and on `lock`, and `refusalText` picks the one whole message for it.

A refusal with the code `locked` has `lock` set to the protection rule that refused it. The sheet protection is `x:sheetProtection` (ECMA-376 Part 1, 18.3.1.85), and the workbook protection is `x:workbookProtection` (ECMA-376 Part 1, 18.2.29). For the rules, see [View mode and protection](view-mode-and-protection.md). The message names that rule:

- `cell`: a locked cell, or a new cell format that would change the protection of a cell.
- `format`: the sheet does not allow formatting cells.
- `structure`: the sheet does not allow the insert or the delete.
- `size`: the sheet does not allow a column width or a row height.
- `workbook`: the workbook protection does not allow a sheet add, rename, delete, or move.
- `merge`: the sheet is protected, so no merge or unmerge is allowed.

A `locked` refusal of a cut or a paste also has `command` set to `cut` or `paste`, so its message names that command. If the whole sheet is selected, the command is refused with the reason `whole-sheet`. Other edits stay available.

## Merge cells

To merge the selection into one cell, call `mergeCells()` on the editor. A merged range is an `x:mergeCell` in the `x:mergeCells` of the worksheet (ECMA-376 Part 1, 18.3.1.54 and 18.3.1.55). To also center its text, call `mergeCells({ center: true })`. The merged cell keeps the value of its top-left cell only. If other cells in the selection hold values, the merge is refused with the reason `merge-drops-values`, and the refusal's `subject` names the first of those cells, such as `C1`.

To merge anyway, call `mergeCells({ dropValues: true })`: the merge then clears those cells in the same undo step. That clear can refuse with the reasons of a clear of values, such as `shared-formula` for a part of an array formula range. A `shared-formula` or `cell-alternate-content` refusal of that clear has `command` set to `merge`.

A merge of one cell is refused with `merge-one-cell`, and a selection that overlaps a merged range with `merge-overlap`, which names that range. With `center`, a range too large to format is refused with `range-too-large`. To unmerge, call `unmergeCells()`: it unmerges each merged range that the selection meets.

To enable your own merge controls, call `mergeCommandState(snapshot, command)` with `merge`, `mergeCenter`, or `unmerge`. It gives `enabled` and a `disabledReason` catalog key, as `toolbarCommandState` does. For an enabled merge, `dropsValuesAt` names the first cell that would lose its value, or is null. The state reads the snapshot fields `selectionMerged` and `selectionDropsValuesAt`. An open cell edit counts as it would be after its commit. If `dropsValuesAt` is set, ask the user before the merge:

<!-- sample: guide-merge-button -->

<!-- prettier-ignore -->
```tsx
import { mergeCommandState, useEditorSnapshot, useXlsxEditor } from '@xlsx-editor.dev/react';

function MergeButton({ confirm }: { confirm: (cell: string) => boolean }) {
  const editor = useXlsxEditor();
  const state = mergeCommandState(useEditorSnapshot(), 'merge');
  const merge = () => {
    const cell = state.dropsValuesAt;
    if (cell === null) editor?.mergeCells();
    else if (confirm(cell)) editor?.mergeCells({ dropValues: true });
  };
  return (
    <button type="button" disabled={!state.enabled} onClick={merge}>
      Merge
    </button>
  );
}
```
