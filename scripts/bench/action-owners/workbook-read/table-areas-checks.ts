// The table reader of a structured reference has its own fixture and input digest. The records of
// the earlier readers keep their inputs.
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { ROOT, harnessDigest } from '../supervisor/harness.ts';
import { code, runCase } from '../supervisor/observe.ts';
import { buildXlsx, c, NS_X, REL_BASE, row } from '../../../fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../fixtures/table-cases.ts';
import { tableWorkTestRecorder } from '../../../../packages/core/src/store/workbook/table-work.ts';
import { snapshotCellSource } from '../../../../packages/server/src/workbook-source/sheet-reader.ts';
import {
  captureSnapshot,
  openWorkbookSnapshot,
} from '../../../../packages/server/src/workbook-source/snapshot.ts';
import {
  FIXED_SUBJECTS as original,
  subjectProblems as earlierProblems,
} from './calculation-sites.ts';
import { runChecks as earlierChecks, type CheckResult } from './session-checks.ts';
import type { FixedSubject } from './subjects.ts';

export type { CheckResult };

const READER = 'consumer:packages/server/src/workbook-source/table-areas.ts#readTables:store.';
const IDS = [`${READER}workbookIndex:1`, `${READER}styleLists:1`] as const;
const SITES = IDS.map((id): FixedSubject => ({
  id,
  kind: 'consumer',
  adapters: ['server'],
  states: ['active'],
}));
export const FIXED_SUBJECTS = [...original, ...SITES];

const otherReads = (head: Inventory): Inventory => ({
  ...head,
  consumers: head.consumers.filter((site) => !IDS.some((id) => id === site.id)),
});

function problems(head: Inventory) {
  const subjects = subjectsOf(head);
  const found: ReturnType<typeof earlierProblems> = [];
  SITES.forEach((site, i) => {
    const index = original.length + i;
    const actual = subjects.get(site.id);
    if (!actual) return found.push({ code: 'missing', index });
    if (actual.kind !== site.kind) found.push({ code: 'kind', index });
    if (actual.adapters.join() !== site.adapters.join()) found.push({ code: 'adapters', index });
    if (actual.states.join() !== site.states.join()) found.push({ code: 'states', index });
  });
  return found;
}

export function subjectProblems(head: Inventory) {
  return [...earlierProblems(otherReads(head)), ...problems(head)];
}

export const TABLE_AREA_FILES = Object.freeze([
  'scripts/bench/action-owners/workbook-read/table-areas-checks.ts',
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
  'scripts/fixtures/builder.ts',
]);
const digest = () => harnessDigest(TABLE_AREA_FILES);
const source = () =>
  harnessDigest([
    'packages/server/src/workbook-source/table-areas.ts',
    'packages/server/src/workbook-source/sheet-reader.ts',
    'packages/server/src/workbook-source/snapshot.ts',
    'packages/core/src/store/workbook/table-references.ts',
    'packages/core/src/store/workbook/table-index.ts',
  ]);
const initial = digest();
const loaded = source();

// x:table (CT_Table, ECMA-376 Part 1, 18.5.1.2) over A1:B4, with a header row and three records.
// Its display name is unique among the tables and the defined names. The second fixture has a
// defined name of the same key.
function fixture(shared: boolean) {
  const table =
    `<table xmlns="${NS_X}" id="1" name="Orders" displayName="Orders" ref="A1:B4">` +
    '<tableColumns count="2"><tableColumn id="1" name="Code"/><tableColumn id="2" name="Qty"/>' +
    '</tableColumns></table>';
  return buildXlsx({
    ...(shared ? { definedNames: '<definedName name="orders">S!$A$1</definedName>' } : {}),
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 'Code'), c('B1', 'Qty')]) +
          [2, 3, 4].map((r) => row(r, [c('A' + r, r), c('B' + r, r)])).join(''),
        afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', REL_BASE + '/table', '../tables/table1.xml']],
      },
    ],
    extraParts: [['xl/tables/table1.xml', TABLE_CONTENT_TYPE, new TextEncoder().encode(table)]],
  });
}

/** One read of the table by its key, a repeated read, and the parts that each one parsed. */
function observe(bytes: Uint8Array, append = 0) {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw Error('open');
  let { snapshot } = opened;
  if (append) {
    const done = opened.store.transact([
      { op: 'appendTableRows', sheet: 'S', table: 'Orders', count: append },
    ]);
    const next = captureSnapshot(opened.store);
    if (!done.ok || !next.ok) throw Error('append');
    snapshot = next.snapshot;
  }
  const work = tableWorkTestRecorder();
  work.reset();
  const reader = snapshotCellSource(snapshot);
  if (!reader?.table) throw Error('no reader');
  const table = reader.table('ORDERS');
  const builds = work.snapshot().sheetBuilds;
  return code([
    ['data', table?.data ? table.data.join('to') : 'none'],
    ['qty', table?.column('QTY') ?? 'none'],
    ['builds', builds],
    ['same', reader.table('ORDERS') === table ? 'yes' : 'no'],
    ['again', work.snapshot().sheetBuilds - builds],
  ]);
}

const good = 'data-1to3.qty-1.builds-1.same-yes.again-0';
const absent = 'data-none.qty-none.builds-1.same-yes.again-0';

/** A table that a session edit made longer must not give the area of the file. */
export function movedTableDetected() {
  return observe(fixture(false), 2).startsWith('data-1to5.');
}

export async function runChecks(head: Inventory, active: boolean): Promise<CheckResult> {
  const ordinary = await earlierChecks(otherReads(head), active);
  const errors = [
    ...ordinary.errors,
    ...problems(head).map((p) => `workbook-read.subject-${p.code}.${p.index}`),
  ];
  const subjects = subjectsOf(head);
  if (!active || IDS.some((id) => !subjects.has(id))) return { records: ordinary.records, errors };
  const live = subjectsOf(buildInventory(workingTree(ROOT)));
  const stable = () =>
    initial === digest() &&
    loaded === source() &&
    IDS.every((id) => subjects.get(id)!.fingerprint === live.get(id)?.fingerprint);
  const drift = () => ({
    records: ordinary.records,
    errors: [...errors, 'workbook-read.table-areas-changed'],
  });
  if (!stable()) return drift();
  const records: OutcomeEvidence[] = [...ordinary.records];
  for (const [shared, key, role, expected] of [
    [false, 'orders', 'positive', good],
    [true, 'shared-name', 'control', absent],
  ] as const) {
    const bytes = fixture(shared);
    const check = `workbook-read.source.table-areas.${key}`;
    for (const id of IDS) {
      const result = await runCase({
        id,
        check,
        adapter: 'server',
        state: 'active',
        role,
        expected,
        input: { harness: initial, fixture: bytes, check },
        run: async () => observe(bytes),
      });
      if (result.actual !== expected) errors.push(`workbook-read.failed.${check}`);
      records.push({
        subject: { kind: 'consumer', id },
        fingerprint: subjects.get(id)!.fingerprint,
        check,
        adapter: result.adapter,
        state: result.state,
        inputDigest: result.inputDigest,
        expected,
        actual: result.actual,
      });
    }
  }
  if (!movedTableDetected()) errors.push('workbook-read.fault-undetected.table-areas-old-range');
  if (!stable()) return drift();
  const parsed = parseEvidence({ schema: 1, records });
  return parsed.ok ? { records, errors } : { records: [], errors: [...errors, ...parsed.errors] };
}
