/**
 * The rows of the support matrix for tables, pivot tables, and data validation, one row for each
 * capability (change `workbook-table-editing`, task 4.4). `support-matrix.ts` lists them in its
 * order; the rules of that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const TABLE_FEATURES: readonly SupportFeature[] = [
  {
    id: 'save.tables',
    name: 'Tables and filters',
    category: 'save',
    status: 'partial',
    notes:
      'The editor preserves table parts, relationships, unknown extensions and worksheet filters. It shows stored values for calculated columns and totals. The grid omits table styles and filter buttons. The status strip shows a message while a filter on the sheet has criteria, or a table or a worksheet list has hidden records. The editor refuses structural edits on worksheets with a table or filter.',
    evidence: {
      saveVerified: ['table-preview'],
      tests: [
        `${CORE}/store/__tests__/table-index.test.ts`,
        `${CORE}/store/__tests__/table-index-review.test.ts`,
        `${CORE}/store/__tests__/table-index-limits.test.ts`,
        `${CORE}/store/__tests__/table-index-owners.test.ts`,
        `${CORE}/store/__tests__/table-names.test.ts`,
        `${CORE}/cascade/__tests__/table-preview.test.ts`,
        `${CORE}/cascade/__tests__/table-preview-review.test.ts`,
        'scripts/bench/action-store-evidence/table-checks.test.ts',
        `${CORE}/store/__tests__/structure-refusals.test.ts`,
      ],
    },
  },
  {
    id: 'editing.table-operations',
    name: 'Table operations in the workbook store',
    category: 'editing',
    status: 'partial',
    notes:
      'A host can create a table with headers, resize it, append empty rows or rename the table or a column. Conversion keeps the cells. Deletion requires confirmation and clears the values. Both keep rows hidden in the file and require a filter that hides rows in this session to be cleared first. A resize has the same requirement when it would take out such a row. Filter criteria from the file do not limit the range. The store refuses a direct header edit and changes that can alter unresolved references. An incomplete table list blocks table operations on that worksheet. These operations have no connected session command or editor control.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/table-edit-ops.test.ts`,
        `${CORE}/store/__tests__/table-edit-preserve.test.ts`,
        `${CORE}/store/__tests__/table-edit-guard.test.ts`,
        `${CORE}/store/__tests__/table-edit-mc-regions.test.ts`,
        `${CORE}/store/__tests__/table-edit-wrapped.test.ts`,
        `${CORE}/store/__tests__/table-edit-validate-headers.test.ts`,
        `${CORE}/store/__tests__/table-edit-reference-moves.test.ts`,
        `${CORE}/store/__tests__/table-edit-reference-groups.test.ts`,
        `${CORE}/store/__tests__/table-edit-wrapped-carriers.test.ts`,
        `${CORE}/store/__tests__/table-edit-header-formats.test.ts`,
        'packages/server/src/workbook-command/__tests__/decode.test.ts',
      ],
    },
  },
  {
    id: 'viewer.paste-below-table-notice',
    name: 'Notice for data pasted below a table',
    category: 'viewer',
    status: 'supported',
    notes:
      'A paste never changes the range of a table (`x:table/@ref`). When pasted text or copied cells leave data below a table, a notice in the status strip names the table and its range. The data must join the table: each cell above it in its column holds data, from this paste or an earlier one. A hidden cell that holds data counts too. A paste skips hidden rows and columns. An empty hidden row between two rows of the same paste does not break the sequence. The paste itself stays as the user made it. Empty cells, data outside the columns of the table, and data inside another table give no notice. One paste reads at most 4,096 cells between the table and the pasted data. In a connected editor, the notice shows after the receipt, and never for a refused or cancelled paste. The notice ends at the next change of the workbook, and a redo of the paste gives it again, also after several undo and redo steps. Typed data below a table gives no notice.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/paste-below-table.test.ts`,
        `${CORE}/editor/__tests__/paste-below-table-connected.test.ts`,
        'packages/react/src/__tests__/paste-below-table.test.tsx',
        'packages/vue/test/paste-below-table.test.ts',
      ],
    },
  },
  {
    id: 'editing.calculated-column-override',
    name: 'Values over calculated column formulas',
    category: 'editing',
    status: 'partial',
    notes:
      'A typed or pasted value can replace a formula in a calculated column of a table (`x:calculatedColumnFormula`). The value stays as entered. The status strip names the first cell and its column, counts the replaced formulas and says that Undo restores them. The snapshot gives the same facts in `formulaReplacement`. In a connected session, the notice waits for the confirmed edit. While the session is offline, and after it loses its access or its revision, that warning shows first and the notice offers no undo. When one paste also leaves data below a table, that notice shows in full before this one. A notice for a value that stays text comes after this one. The next change clears the notice, and a redo of the edit shows it again. A cleared cell, another formula, a header, a total and a cell that already held a value give no notice. Two tables that share a cell and a table list in `mc:AlternateContent` give none either. The editor marks no cell in the grid and shows no notice for the exceptions that a file already holds.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/formula-replacement.test.ts`,
        'packages/react/src/__tests__/formula-replacement.test.tsx',
        'packages/vue/test/formula-replacement.test.ts',
      ],
    },
  },
  {
    id: 'editing.table-sort',
    name: 'Table sort',
    category: 'editing',
    status: 'partial',
    notes:
      'The editor sorts the table at the active cell by one column, in either direction. The control is in the toolbar, the Data menu and the grid context menu. The workbook store sorts complete records by up to 64 stored value columns. Blank keys sort last. Cells, row heights and hidden flags move together. Headers and totals stay in place. The store saves the sort state and supports undo and redo. It refuses formula keys, active filters, uncertain references and operations that could discard metadata. It also refuses a data consolidation, a control, a linked shape, a query parameter or a pivot table that uses the records by position. The dialog names the content to check, and says when a sort moves no record. Its sort buttons are off, with the reason, while a filter of the table is active. Before a sort, it says how many records are hidden and names the ones with a row height of 0. Connected commands, custom lists, colors and icons are outside this subset.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/table-edit-sort.test.ts`,
        `${CORE}/store/__tests__/table-edit-sort-reasons.test.ts`,
        `${CORE}/store/__tests__/sort-positions.test.ts`,
        `${CORE}/editor/__tests__/table-dialog.test.ts`,
        'packages/react/src/__tests__/table-dialog.test.tsx',
        'packages/vue/test/table-dialog.test.ts',
        `${CORE}/store/__tests__/table-edit-mc-regions.test.ts`,
      ],
    },
  },
  {
    id: 'editing.table-filter',
    name: 'Table filter',
    category: 'editing',
    status: 'partial',
    notes:
      'The editor lists the text and blank values of a column of the table at the active cell, in pages of 50. It applies, clears and reapplies the filter in one undo step. A screen reader announces how many records do not show, or that every record shows. A message shows a filter that is active, also one from the file, and a table with hidden records. The list counts the records that a filter can show, and locks a value with none. The box for every value also changes the locked values. The selected boxes alone decide the result, and with every box selected the column has no filter. The selected values stay the filter of their column after a clear of another column filter and after a save. After a confirmation, the editor shows every hidden record and clears the filters. The dialog names a record with a row height of 0, which no filter and no confirmation shows. The workbook store sets, clears and reapplies text and blank filters. It preserves rows hidden in the file. The store lists distinct values and hidden rows in pages of up to 1,000 entries. Both lists also read protected worksheets. Each filter supports up to 100,000 records, 10,000 distinct texts and 16,384 new hidden rows. The store refuses a filter on a column with a formula or a nontext value. It also refuses unknown criteria and rows that another filter controls. Rows hidden in the file stay hidden after a filter changes, clears or loses its table, and when they join or leave the table. Only the confirmed operation shows them, all together. While a filter in this session hides rows, the table cannot grow past 100,000 records. Tests save and reopen filtered workbooks. No committed save check covers a filtered table yet. Connected sessions have no filter command. The editor cannot show hidden rows in an outline group, or show only some of the rows hidden in the file.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/table-feedback.test.ts`,
        `${CORE}/editor/__tests__/status-priority.test.ts`,
        `${CORE}/store/__tests__/table-edit-filter.test.ts`,
        `${CORE}/store/__tests__/table-edit-filter-range.test.ts`,
        `${CORE}/store/__tests__/table-edit-filter-show.test.ts`,
        `${CORE}/store/__tests__/filter-flag-reopen.test.ts`,
        `${CORE}/editor/__tests__/table-dialog.test.ts`,
        `${CORE}/editor/__tests__/table-dialog-columns.test.ts`,
        'packages/react/src/__tests__/table-dialog.test.tsx',
        'packages/vue/test/table-dialog.test.ts',
      ],
    },
  },
  {
    id: 'editing.worksheet-filter',
    name: 'Worksheet filter and sort',
    category: 'editing',
    status: 'partial',
    notes:
      'Select a cell in a worksheet filter range. Use the table dialog to sort or filter the list. The dialog shows the filter range and names a row below it that holds a value. The selected values stay the filter of their column after a clear of another column filter and after a save. The dialog lists hidden records and asks before a sort moves them. This includes rows with zero height. The dialog cannot make these rows visible. It cannot sort while a filter is active. The control is in the toolbar, the Data menu and the grid context menu. A screen reader announces how many records do not show, or that every record shows. A host can set, clear and reapply text and blank criteria on an existing worksheet filter outside a table. Each operation makes one undo step. A clear shows only the rows that the filter hid in this session. Rows hidden in the file stay hidden until a confirmed operation shows them all. A filter change keeps the range and its sort state. A sort uses stored values from up to 64 columns. It moves complete records with their formats, heights and hidden flags. It writes no sort state. It moves hidden records only after a confirmation, and a reader lists them first. Active criteria, a stored sort state, formula keys and cells beside the records prevent sorting. The store also refuses partial references to the records and content that depends on record positions. Each filter reads up to 100,000 stored rows and creates up to 16,384 hidden rows for missing records. The store refuses number, date, error and formula columns, unknown criteria, extension lists, overlapping tables, tables on the same rows and protected worksheets. A filtered column cannot have a merged range over more than one record or array formula results. Tests save and reopen a filtered list and a sorted list. No committed save check covers a filtered or sorted worksheet list yet. Connected sessions have no command. The dialog sorts by one column. The editor cannot add, move or remove a worksheet filter.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/worksheet-filter.test.ts`,
        `${CORE}/store/__tests__/worksheet-filter-refusals.test.ts`,
        `${CORE}/store/__tests__/filter-flag-reopen.test.ts`,
        `${CORE}/store/__tests__/worksheet-sort.test.ts`,
        `${CORE}/store/__tests__/worksheet-sort-refusals.test.ts`,
        `${CORE}/store/__tests__/worksheet-filter-readers.test.ts`,
        `${CORE}/store/__tests__/sort-positions.test.ts`,
        `${CORE}/editor/__tests__/table-dialog-worksheet.test.ts`,
        `${CORE}/editor/__tests__/table-dialog-columns.test.ts`,
        'packages/react/src/__tests__/table-dialog.test.tsx',
        'packages/vue/test/table-dialog.test.ts',
        'packages/server/src/workbook-command/__tests__/decode.test.ts',
      ],
    },
  },
  {
    id: 'save.pivot-tables',
    name: 'Pivot tables',
    category: 'save',
    status: 'unsupported',
    notes:
      'A save keeps them (`x:pivotTableDefinition` and its pivot cache). The grid does not show them, and structural edits are refused. A sheet that the editor added in the session can be renamed and deleted, unless a pivot cache can refer to it.',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/structure-refusals.test.ts`,
        `${CORE}/store/__tests__/sheet-ops-added.test.ts`,
        `${CORE}/store/__tests__/preserved-content.test.ts`,
      ],
    },
  },
  {
    id: 'editing.data-validation',
    name: 'Data validation of entered values',
    category: 'editing',
    status: 'partial',
    notes:
      'The editor refuses a typed or pasted value that breaks a rule with a stop alert. One bad value refuses the whole paste. The rule must be a list of quoted text, or a whole or decimal comparison with number constants. The message shows the error text of the rule, or what the rule accepts. A list text matches without its case. A date in a list reads in the day and month order of the number format code of the cell. For a copied cell, that is the format that it brings. When the code states no order for the form of that date, it reads in the US English order and in the order of the locale. A date that can be only one day, such as 15/09/2026, is that day. The message shows a form with the year first for each date when a list date can be two days. It does so too when the cell saves a list date as text. When the source cell of a paste reads list dates in another way, the message names that cell and shows those dates as it reads them. The editor compares the full list, and the dates that differ come first. If the source cell may have moved, the message describes only the target cell. The same applies when only the copy keeps the old date format. Text that reads as a number in the locale is checked as that number. A value that the cell already stores is not checked. `allowBlank` decides an empty entry, and a clear always applies, also the clear of the source of a cut. A rule with a reference, a name or a formula is not checked. Nor is a date, time, text length or custom rule, a rule with a warning or information alert, or a rule in an extension. A formula, an ISO 8601 date cell and an automation write are not checked either. The grid shows no list and no input message.',
    docsLink: '/docs/data-validation',
    evidence: {
      tests: [
        `${CORE}/cascade/__tests__/data-validation.test.ts`,
        `${CORE}/editor/__tests__/entry-validation.test.ts`,
        `${CORE}/editor/__tests__/entry-validation-dates.test.ts`,
      ],
    },
  },
  {
    id: 'save.data-validation',
    name: 'Data validation',
    category: 'save',
    status: 'unsupported',
    notes:
      'A save keeps the rules (`x:dataValidations`), also those that the editor does not check. The editor cannot add, change or remove a rule. Structural edits of a sheet with a rule are refused.',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/structure-refusals.test.ts`,
        `${CORE}/store/__tests__/preserved-content.test.ts`,
        `${CORE}/editor/__tests__/entry-validation.test.ts`,
      ],
    },
  },
];
