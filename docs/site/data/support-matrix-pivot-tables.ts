/**
 * The row of the support matrix for the stored output of pivot tables. `support-matrix.ts` lists
 * it in its order; the rules of that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const PIVOT_TABLE_FEATURES: readonly SupportFeature[] = [
  {
    id: 'save.pivot-report-preview',
    name: 'Stored pivot table output',
    category: 'save',
    status: 'partial',
    notes:
      'The grid shows the cells that a pivot table stored, and a save keeps every report and records part byte for byte. The engine never refreshes a report or opens its connection, also when the file asks for a refresh on open. The preview never reads the records. A host reads them only with an explicit call to `readPivotCacheRecords`, which checks every record and refuses an ambiguous part. `pivotTablePreview` names each report, its cache, and its output range. It marks stored output as unverified, stale, or missing, and never as current. The editor tracks changes to the opened workbook. Hosts that call the preview directly can pass the original package as `opened`. An edit of a source cell then marks each report of its cache stale. A source formula marks a report stale after any session edit, or when the workbook or any sheet asks for a full calculation. The engine evaluates no formula, so it cannot show that a result is the same. When the cache or the source of a report is not certain, any session edit marks the report stale. A report whose owner sheet is not certain has no owner on any sheet. A report with a stored result inside markup compatibility content is unavailable, because the selected content depends on the reading application. Row and column edits are refused while a worksheet relates to a pivot table. If an edit can change the source, the saved cache gets `invalid="1"`. File sessions also set this flag on recovery copies. Other bytes of the cache part stay unchanged. When the copy opens, the editor marks the reports of that cache stale. A report whose cache is not certain gets each candidate cache flagged after any session edit. An undo back to the opened content writes no flag, and the engine never clears one. A cache part that does not read keeps its bytes, and its reports keep their problem. The status strip shows the report state. The grid keeps the stored values. The save check covers two reports that share a cache, with records, with no records part, and with unknown extensions. Each one is saved, and edited with a number outside the source and the output.',
    evidence: {
      saveVerified: ['pivot-shared-cache', 'pivot-missing-records', 'pivot-unknown-extensions'],
      tests: [
        `${CORE}/store/__tests__/pivot-preview.test.ts`,
        `${CORE}/store/__tests__/pivot-session.test.ts`,
        `${CORE}/store/__tests__/pivot-lifecycle.test.ts`,
        `${CORE}/store/__tests__/pivot-records.test.ts`,
        `${CORE}/store/__tests__/pivot-round-trip.test.ts`,
        `${CORE}/store/__tests__/pivot-safety.test.ts`,
        `${CORE}/store/__tests__/pivot-hardening.test.ts`,
        `${CORE}/store/__tests__/pivot-ambiguity.test.ts`,
        `${CORE}/store/__tests__/pivot-lexical-ids.test.ts`,
        `${CORE}/store/__tests__/pivot-audit.test.ts`,
        `${CORE}/store/__tests__/pivot-acceptance.test.ts`,
        `${CORE}/editor/__tests__/pivot-stored-preview.test.ts`,
        `${CORE}/store/__tests__/pivot-save-copy.test.ts`,
        `${CORE}/editor/__tests__/pivot-save-routes.test.ts`,
        'scripts/fixtures/pivot-catalog.test.ts',
      ],
    },
  },
];
