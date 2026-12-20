/**
 * The row of the support matrix for charts. `support-matrix.ts` lists it in its order; the rules
 * of that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const CHART_FEATURES: readonly SupportFeature[] = [
  {
    id: 'drawings.charts',
    name: 'Charts',
    category: 'drawings',
    status: 'unsupported',
    notes:
      'A save keeps the chart part. The file inventory includes extension charts with a drawing fallback. The grid does not draw it, and structural edits are refused. A part that a chart relationship names is a chart, whatever its content type. A chart range across sheets, such as `Data:Third!$B$2:$B$5`, refuses a sheet move and a sheet add between two sheets. A sheet that the editor added in the session can be renamed and deleted, unless a chart can refer to it. The save check covers a chart that two sheets share, a chart sheet, an extension chart with a fallback shape, and a chart with unknown extensions.',
    evidence: {
      saveVerified: [
        'drawing-chart-shared',
        'drawing-chart-sheet',
        'drawing-chart-fallback',
        'drawing-unknown-extension',
      ],
      tests: [
        `${CORE}/layout/__tests__/drawings.test.ts`,
        `${CORE}/store/__tests__/structure-refusals.test.ts`,
        `${CORE}/store/__tests__/sheet-ops-added.test.ts`,
        `${CORE}/store/__tests__/drawing-preview-refusals.test.ts`,
        `${CORE}/store/__tests__/drawing-link-refusals.test.ts`,
        'scripts/fixtures/drawing-catalog.test.ts',
      ],
    },
  },
];
