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
      'The editor preserves table parts, relationships, unknown extensions and worksheet filters. It shows stored values for calculated columns and totals. The grid omits table styles and filter buttons. The editor refuses structural edits on worksheets with a table or filter.',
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
      'A host can create a table with headers, resize it, append empty rows or rename the table or a column. Conversion keeps the cells. Deletion requires confirmation and clears the values. Both keep rows hidden in the file and require a filter that hides rows in this session to be cleared first. A resize has the same requirement when it would take out such a row. Filter criteria from the file do not limit the range. The store refuses a direct header edit and changes that can alter unresolved references. An incomplete table list blocks table operations on that worksheet. These operations have no connected session command or toolbar control.',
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
      'The workbook store sorts complete records by up to 64 stored value columns. Blank keys sort last. Cells, row heights and hidden flags move together. Headers and totals stay in place. The store saves the sort state and supports undo and redo. It refuses formula keys, active filters, uncertain references and operations that could discard metadata. Connected commands, toolbar controls, custom lists, colors and icons are outside this subset.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/table-edit-sort.test.ts`,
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
      'The workbook store sets, clears and reapplies text and blank filters. It preserves rows hidden in the file. The store lists distinct values and hidden rows in pages of up to 1,000 entries. Both lists also read protected worksheets. Each filter supports up to 100,000 records, 10,000 distinct texts and 16,384 new hidden rows. The store refuses a filter on a column with a formula or a nontext value. It also refuses unknown criteria and rows that another filter controls. Rows hidden in the file stay hidden after a filter changes, clears or loses its table, and when they join or leave the table. While a filter in this session hides rows, the table cannot grow past 100,000 records. Tests save and reopen filtered workbooks. No committed save check covers a filtered table yet. The editor and connected sessions have no filter command yet.',
    docsLink: '/docs/table-editing',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/table-edit-filter.test.ts`,
        `${CORE}/store/__tests__/table-edit-filter-range.test.ts`,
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
    id: 'save.data-validation',
    name: 'Data validation',
    category: 'save',
    status: 'unsupported',
    notes:
      'A save keeps the rules (`x:dataValidations`). The editor does not check an entered value against a rule. Structural edits of a sheet with a rule are refused.',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/structure-refusals.test.ts`,
        `${CORE}/store/__tests__/preserved-content.test.ts`,
      ],
    },
  },
];
