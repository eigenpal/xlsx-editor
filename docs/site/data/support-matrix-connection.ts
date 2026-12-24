import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const CONNECTION_FEATURES: readonly SupportFeature[] = [
  {
    id: 'editing.connected-editing',
    name: 'Connected cell edits and calculation',
    category: 'editing',
    status: 'partial',
    notes:
      'Connect an unedited workbook to an authorized writer under the EigenPal Pro License. Send cell values, formulas, clears, undo and redo. Read a bounded view or watch a range. Localized notices distinguish pending, refused and unknown edits, cancelled runs and confirmed results. A current view does not confirm the entire worksheet. An entry or paste usually skips a cell that already holds the same value. It still writes if a pending edit, clear, undo or redo can change the cell. Then the value is sent, so the last input wins. Any other cell keeps its rich text, error, formula result or array formula. When a change of a cell and its undo both wait, an equal value replaces that content, because the undo can fail. The writer refuses edits to array formulas, data table ranges and locked cells. It skips equal values in these cells. Other edits are refused. One edit sends at most 1,024 operations. A larger edit is refused with `command-too-large` before anything is sent. A paste sends one operation for each changed cell. So does a clear that hidden lines split into more than 32 parts. That clear also removes an entry that waits for its confirmation. During a pending undo or redo, that clear sends one operation per visible, unlocked cell. The editor refuses more than 1,024 such cells. A clear of a locked value is refused with `locked` before anything is sent. The live region says that hidden cells stayed only after the writer confirms the clear. For a refused or unknown edit, a notice shows the first cell and the cell count. It stays until the server confirms those values or the host removes the edit. A cell that already holds the entered value does not count. An edit that the writer has no room to record is kept for review and is not sent again. A saved copy can contain old values for unresolved formulas.',
    evidence: {
      approximations: ['hidden-cells'],
      tests: [
        `${CORE}/editor/__tests__/connected-editor.test.ts`,
        `${CORE}/editor/__tests__/connected-notices.test.ts`,
        `${CORE}/editor/__tests__/hidden-cells-connected.test.ts`,
        `${CORE}/editor/__tests__/connected-cells.test.ts`,
        `${CORE}/editor/__tests__/connected-outcomes.test.ts`,
        `${CORE}/editor/__tests__/connected-waiting-paste.test.ts`,
        `${CORE}/editor/connection/__tests__/write-capacity.test.ts`,
        `${CORE}/editor/connection/watches/__tests__/client.test.ts`,
        'packages/server/src/workbook-connection/__tests__/bridge-watches.test.ts',
        'packages/server/src/workbook-connection/__tests__/edit-limit.test.ts',
        'scripts/server-connected/result.test.ts',
      ],
    },
  },
];
