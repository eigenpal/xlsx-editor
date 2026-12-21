import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const CONNECTION_FEATURES: readonly SupportFeature[] = [
  {
    id: 'editing.connected-editing',
    name: 'Connected cell edits and calculation',
    category: 'editing',
    status: 'partial',
    notes:
      'Connect an unedited workbook to an authorized writer under the EigenPal Pro License. Send cell values, formulas, clears, undo and redo. Read a bounded view or watch a range. Localized notices distinguish pending edits, cancelled runs and confirmed results. A current view does not confirm the entire worksheet. Other edits are refused. A saved copy can contain old values for unresolved formulas.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/connected-editor.test.ts`,
        `${CORE}/editor/__tests__/connected-notices.test.ts`,
        `${CORE}/editor/connection/watches/__tests__/client.test.ts`,
        'packages/server/src/workbook-connection/__tests__/bridge-watches.test.ts',
        'scripts/server-connected/result.test.ts',
      ],
    },
  },
];
