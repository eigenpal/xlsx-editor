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
      'A host can create a table with headers, resize it, append empty rows or rename the table or a column. Conversion keeps the cells. Deletion requires confirmation and clears the values. The store refuses a direct header edit and changes that can alter unresolved references. An incomplete table list blocks table operations on that worksheet. These operations have no connected session command or toolbar control.',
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
