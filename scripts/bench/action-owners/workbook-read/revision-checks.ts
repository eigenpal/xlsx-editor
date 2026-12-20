// The new reader sites have their own harness. Adding an operation here
// must not change the inputs of the existing snapshot and writer checks.
import { subjectsOf, type Inventory } from '../../action-inventory/index.ts';
import {
  FIXED_SUBJECTS as ORIGINAL,
  subjectProblems as originalProblems,
  type FixedSubject,
} from './subjects.ts';
import { harnessDigest } from '../supervisor/harness.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import {
  advanceNames,
  advanceSheetReader,
  snapshotCellSource,
} from '../../../../packages/server/src/workbook-source/sheet-reader.ts';
import {
  openWorkbookSnapshot,
  captureSnapshot,
} from '../../../../packages/server/src/workbook-source/snapshot.ts';

const sites: readonly FixedSubject[] = ['advanceSheetReader', 'storedFormulaValue'].map((name) => ({
  id:
    'consumer:packages/server/src/workbook-source/sheet-reader.ts#' +
    name +
    ':store.sharedStringItems:1',
  kind: 'consumer',
  adapters: ['server'],
  states: ['active'],
}));
export const FIXED_SUBJECTS = [...ORIGINAL, ...sites];

export function subjectProblems(head: Inventory) {
  const subjects = subjectsOf(head);
  const own = new Set(sites.map((s) => s.id));
  const problems = originalProblems({
    ...head,
    consumers: head.consumers.filter((s) => !own.has(s.id)),
  });
  sites.forEach((s, i) => {
    const actual = subjects.get(s.id);
    const index = ORIGINAL.length + i;
    if (!actual) return problems.push({ code: 'missing', index });
    if (actual.kind !== s.kind) problems.push({ code: 'kind', index });
    if (actual.adapters.length !== 1 || actual.adapters[0] !== 'server')
      problems.push({ code: 'adapters', index });
    if (actual.states.length !== 1 || actual.states[0] !== 'active')
      problems.push({ code: 'states', index });
  });
  return problems;
}

export const UPDATE_HARNESS_FILES = Object.freeze([
  'scripts/bench/action-owners/workbook-read/revision-checks.ts',
  'scripts/bench/action-owners/workbook-read/index.ts',
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
  'scripts/fixtures/builder.ts',
]);
export function updateDigest() {
  return harnessDigest(UPDATE_HARNESS_FILES);
}
export const loadedUpdateDigest = updateDigest();

function open(bytes: Uint8Array) {
  const result = openWorkbookSnapshot(bytes);
  if (!result.ok) throw Error('open');
  return result;
}
const yes = (b: boolean) => (b ? 'yes' : 'no');

// The text cache of x:f is an index when x:c/@t is s (CT_CellFormula,
// CT_Cell, ST_CellType, ECMA-376 Part 1, 18.3.1.40, 18.3.1.4 and 18.18.11).
// Replacing A1 also gives the reader a second lookup in the newer snapshot.
function committedString(gap: boolean) {
  const { store, snapshot } = open(
    buildXlsx({
      strings: ['old'],
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 0, { t: 's' }), c('B1', gap ? 1 : 0, { t: 's', f: 'A1' })]),
        },
      ],
    })
  );
  const prior = snapshotCellSource(snapshot)!;
  const before = prior.cell('S', 0, 1);
  const edit = store.transact([
    { op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'string', value: 'new' } },
  ]);
  if (!edit.ok) throw Error('commit');
  const next = captureSnapshot(store);
  if (!next.ok) throw Error('capture');
  const reuse = advanceNames(snapshot, next.snapshot, true);
  let visits = 0;
  if (reuse) {
    const steps = advanceSheetReader(snapshot, next.snapshot, 0, new Set([0]), () => visits++);
    let step = steps.next();
    while (!step.done) {
      visits++;
      step = steps.next();
    }
    if (!step.value) throw Error('transfer');
  }
  const after = snapshotCellSource(next.snapshot)!;
  const written = after.cell('S', 0, 0),
    original = prior.cell('S', 0, 0);
  const cache = after.cell('S', 0, 1);
  const saved = (cell: typeof cache) =>
    cell.kind !== 'formula'
      ? 'missing'
      : cell.stored === null
        ? 'unresolved'
        : cell.stored.kind === 'string' && cell.stored.text === 'old'
          ? 'old'
          : cell.stored.kind === 'string' && cell.stored.text === 'new'
            ? 'new'
            : 'other';
  return code([
    ['before', saved(before)],
    ['after', saved(cache)],
    ['reuse', yes(reuse)],
    ['keys', next.snapshot.work().keysSorted],
    ['work', yes(reuse ? visits === 1 : !visits)],
    [
      'values',
      yes(
        written.kind === 'string' &&
          written.text === 'new' &&
          original.kind === 'string' &&
          original.text === 'old'
      ),
    ],
  ]);
}

export async function revisionChecks(): Promise<Observation[]> {
  const results: Observation[] = [];
  for (const gap of [false, true]) {
    const check = 'workbook-read.source.committed.' + (gap ? 'unresolved' : 'known');
    for (const site of sites) {
      results.push(
        await runCase({
          id: site.id,
          check,
          adapter: 'server',
          state: 'active',
          role: gap ? 'control' : 'positive',
          input: { harness: 'workbook-source-update', source: loadedUpdateDigest, check, gap },
          expected: gap
            ? 'before-unresolved.after-new.reuse-no.keys-2.work-yes.values-yes'
            : 'before-old.after-old.reuse-yes.keys-0.work-yes.values-yes',
          run: async () => committedString(gap),
        })
      );
    }
  }
  return results;
}
