// Tests of the workbook save owner checks: the fixed subject list against the inventory, the
// records of `runChecks`, the fault controls, the harness identity and the redaction of evidence.
// Every input is a small synthetic workbook from the fixture builder; the core and server code
// runs in process, with supplied results and no evaluator or worker.
import { beforeAll, describe, expect, test } from 'bun:test';
import {
  copyFileSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
  type SourceTree,
} from '../../action-inventory/index.ts';
import { inputDigest } from '../supervisor/observe.ts';
import { COORDINATOR_CASES } from './coordinator-checks.ts';
import { FACADE_CASES } from './facade-checks.ts';
import { faultControls } from './faults.ts';
import { changedFamilies, currentDigests, HARNESS_FILES } from './harness.ts';
import { runChecks, type CheckResult } from './index.ts';
import { LEDGER_CASES } from './ledger-checks.ts';
import { RETRY_CASES } from './retry-checks.ts';
import { SAVE_CASES } from './save-checks.ts';
import {
  FIXED_SUBJECTS,
  LEDGER_DISPOSE,
  RESULTS_OF,
  SAVE_COPY,
  SAVE_PATH_SUBJECTS,
  SAVE_SERIALIZE,
  SHEET_PART,
  subjectProblems,
  WRITE_PARTS,
} from './subjects.ts';
import { WRITE_CASES, WRITE_IDENTITY } from './write-checks.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const OWN = 'scripts/bench/action-owners/workbook-save';
const LEDGER_FILE = 'packages/server/src/workbook-results/ledger.ts';
const CACHED_FILE = 'packages/core/src/store/store/cached-results.ts';
const DISPOSE_BODY = "      if (running) finish('lease-lost');\n      closed = true;";
const SHEET_READ = '  const index = sheetIndex(part);\n  if (index.problems.length > 0)';

/** The working tree with one file changed in memory; the file on disk keeps its bytes. */
function editedInventory(path: string, edit: (text: string) => string): Inventory {
  const base = workingTree(ROOT);
  const tree: SourceTree = {
    ...base,
    label: 'edited',
    read: (p) => {
      const text = base.read(p);
      return p === path && text !== undefined ? edit(text) : text;
    },
  };
  return buildInventory(tree);
}

/** The dispose body of the ledger with one statement more. */
const changedDispose = (t: string) => {
  expect(t.includes(DISPOSE_BODY)).toBe(true);
  return t.replace(DISPOSE_BODY, `${DISPOSE_BODY}\n      void 0;`);
};

let head: Inventory;
let core: CheckResult;
let full: CheckResult;

beforeAll(async () => {
  head = buildInventory(workingTree(ROOT));
  core = await runChecks(head, false);
  full = await runChecks(head, true);
}, 60_000);

/** The records that each case gives: one for each subject that it names. */
const ledgerRecords = LEDGER_CASES.length;
const writeRecords = WRITE_CASES.reduce((n, k) => n + k.ids.length, 0);
const saveRecords = SAVE_CASES.length * 3;
const retryRecords = RETRY_CASES.reduce((n, k) => n + k.ids.length, 0);
const pathRecords = [...COORDINATOR_CASES, ...FACADE_CASES].reduce((n, k) => n + k.ids.length, 0);

describe('fixed subjects', () => {
  test('the fixed list equals the inventory subjects of the scope', () => {
    expect(subjectProblems(head)).toEqual([]);
  });

  test('a removed sheet read and a new read of the scope each fail the list', () => {
    const removed = editedInventory(CACHED_FILE, (t) => {
      expect(t.includes(SHEET_READ)).toBe(true);
      return t.replace(
        SHEET_READ,
        '  const index = { problems: [], sheetData: undefined, cells: new Map() };\n  if (index.problems.length > 0)'
      );
    });
    const index = FIXED_SUBJECTS.findIndex((s) => s.id === SHEET_PART);
    expect(subjectProblems(removed)).toContainEqual({ code: 'missing', index });
    const added = editedInventory(CACHED_FILE, (t) =>
      t.replace(SHEET_READ, `  void sheetIndex(part);\n${SHEET_READ}`)
    );
    expect(subjectProblems(added)).toContainEqual({ code: 'uncovered', index: -1 });
  });

  test('a changed dispose body changes the fingerprint, so a record cannot bind to it', () => {
    const edited = editedInventory(LEDGER_FILE, changedDispose);
    expect(subjectsOf(edited).get(LEDGER_DISPOSE)!.fingerprint).not.toBe(
      subjectsOf(head).get(LEDGER_DISPOSE)!.fingerprint
    );
  });
});

describe('records', () => {
  test('without noncore adapters: the core subjects only, in every state', () => {
    expect(core.errors).toEqual([]);
    expect(core.records.length).toBe(writeRecords + ledgerRecords);
    expect(core.records.every((r) => r.adapter === 'core')).toBe(true);
    for (const id of [
      RESULTS_OF,
      SAVE_COPY,
      SAVE_SERIALIZE,
      ...SAVE_PATH_SUBJECTS.map((x) => x.id),
    ])
      expect(core.records.some((r) => r.subject.id === id)).toBe(false);
    for (const state of ['active', 'disposed'])
      expect(core.records.some((r) => r.subject.id === LEDGER_DISPOSE && r.state === state)).toBe(
        true
      );
  });

  test('every subject has every state and a control with another outcome, and no error', () => {
    expect(full.errors).toEqual([]);
    for (const s of FIXED_SUBJECTS) {
      const mine = full.records.filter((r) => r.subject.id === s.id);
      for (const state of s.states)
        expect(mine.some((r) => r.state === state && r.adapter === s.adapters[0])).toBe(true);
    }
    const cases = [
      ...WRITE_CASES.flatMap((k) => k.ids.map((id) => ({ ...k, id }))),
      ...SAVE_CASES.flatMap((k) =>
        [RESULTS_OF, SAVE_COPY, SAVE_SERIALIZE].map((id) => ({ ...k, id }))
      ),
      ...RETRY_CASES.flatMap((k) => k.ids.map((id) => ({ ...k, id }))),
      ...[...COORDINATOR_CASES, ...FACADE_CASES].flatMap((k) =>
        k.ids.map(([id]) => ({ ...k, id }))
      ),
      ...LEDGER_CASES.map((k) => ({ ...k, id: LEDGER_DISPOSE })),
    ];
    for (const { id } of FIXED_SUBJECTS) {
      const mine = cases.filter((k) => k.id === id);
      const positive = new Set(mine.filter((k) => k.role === 'positive').map((k) => k.expected));
      expect(mine.some((k) => k.role === 'control' && !positive.has(k.expected))).toBe(true);
    }
  });

  test('the touched part check is reached only by writes that change the package', () => {
    const parts = WRITE_CASES.filter((k) => k.ids.includes(WRITE_PARTS));
    expect(parts.length).toBe(5);
    expect(
      parts.every((k) => k.expected.startsWith('rev-1.') && !k.expected.endsWith('parts-0'))
    ).toBe(true);
  });

  test('every record verifies, binds to its head fingerprint and parses', () => {
    const subjects = subjectsOf(head);
    expect(full.records.length).toBe(
      writeRecords + saveRecords + retryRecords + pathRecords + ledgerRecords
    );
    for (const r of full.records) {
      expect([r.check, r.actual]).toEqual([r.check, r.expected]);
      expect(r.fingerprint).toBe(subjects.get(r.subject.id)!.fingerprint);
    }
    expect(parseEvidence({ schema: 1, records: full.records }).ok).toBe(true);
  });

  test('a head inventory that disagrees with the executed source gives no records for it', async () => {
    const drifted = editedInventory(LEDGER_FILE, changedDispose);
    const r = await runChecks(drifted, false);
    const index = FIXED_SUBJECTS.findIndex((s) => s.id === LEDGER_DISPOSE);
    expect(r.errors).toContain(`workbook-save.source-drift.${index}`);
    expect(r.records.some((x) => x.subject.id === LEDGER_DISPOSE)).toBe(false);
  });

  test('input digests and expected outcomes are stable between runs', async () => {
    const again = await runChecks(head, true);
    const key = (r: (typeof full.records)[number]) =>
      `${r.subject.id}|${r.check}|${r.inputDigest}|${r.expected}`;
    expect(again.records.map(key)).toEqual(full.records.map(key));
  });

  test('records and errors hold no path of the run', () => {
    const text = JSON.stringify([full.records, full.errors]);
    expect(text.includes(tmpdir())).toBe(false);
    expect(text.includes(ROOT)).toBe(false);
  });

  test('check IDs are unique, prefixed and fixed', () => {
    const ids = [
      ...WRITE_CASES,
      ...SAVE_CASES,
      ...RETRY_CASES,
      ...COORDINATOR_CASES,
      ...FACADE_CASES,
      ...LEDGER_CASES,
    ].map((k) => k.check);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every((id) => id.startsWith('workbook-save.'))).toBe(true);
  });
});

describe('fault controls', () => {
  test('every harness-only fault changes the outcome of its check', async () => {
    const results = await faultControls();
    expect(results.map((r) => r.control).sort()).toEqual([
      'coordinator-abort-skipped',
      'coordinator-close-skipped',
      'coordinator-delivery-abort-skipped',
      'coordinator-final-abort-skipped',
      'coordinator-queue-abort-skipped',
      'coordinator-wrong-close',
      'dispose-lease-instead',
      'dispose-save-skipped',
      'dispose-skipped',
      'dispose-twice-skipped',
      'facade-abort-skipped',
      'facade-close-skipped',
      'facade-wrong-signal',
      'retry-calc-unwrapped',
      'retry-end-skipped',
      'retry-limit-passed',
      'retry-metadata-absent',
      'save-calculation-skipped',
      'save-checkpoint-absent',
      'save-later-run-skipped',
      'save-other-checkpoint',
      'write-cell-absent',
      'write-flags-live-store',
      'write-live-store',
      'write-shared-out-of-range',
      'write-sheet-flag-unwrapped',
      'write-unnamed-formula-sheet',
      'write-wrong-sheet',
    ]);
    expect(results.filter((r) => !r.detected)).toEqual([]);
  }, 30_000);
});

describe('harness identity', () => {
  test('every module of this folder belongs to a family, and every listed file exists', () => {
    const listed = new Set(Object.values(HARNESS_FILES).flat());
    const own = readdirSync(import.meta.dir).filter(
      (n) => n.endsWith('.ts') && !n.endsWith('.test.ts') && n !== 'index.ts'
    );
    for (const name of own) expect(listed.has(`${OWN}/${name}`)).toBe(true);
    const now = currentDigests();
    expect([...now.keys()].sort() as string[]).toEqual(Object.keys(HARNESS_FILES).sort());
    expect(changedFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('save', '0'.repeat(64));
    expect(changedFamilies(now, moved, now)).toEqual(['save']);
  });

  test('a changed test host in a copy changes only the families that hash it', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-harness-save-'));
    try {
      for (const p of new Set(Object.values(HARNESS_FILES).flat())) {
        mkdirSync(dirname(join(dir, p)), { recursive: true });
        copyFileSync(join(ROOT, p), join(dir, p));
      }
      const before = currentDigests(dir);
      expect(before).toEqual(currentDigests());
      const host = join(dir, 'packages/server/src/workbook-results/__tests__/results-fixtures.ts');
      writeFileSync(host, `${readFileSync(host, 'utf8')}\n// changed\n`);
      const after = currentDigests(dir);
      for (const family of ['save', 'ledger', 'retry', 'faults'] as const)
        expect(after.get(family)).not.toBe(before.get(family));
      for (const family of ['write', 'coordinator', 'facade'] as const)
        expect(after.get(family)).toBe(before.get(family));
      // The writer host is hashed by the families that drive the supervisor only.
      const writer = join(dir, 'packages/server/src/supervisor/__tests__/writer-host.ts');
      writeFileSync(writer, `${readFileSync(writer, 'utf8')}\n// changed\n`);
      const later = currentDigests(dir);
      for (const family of ['coordinator', 'facade', 'faults'] as const)
        expect(later.get(family)).not.toBe(after.get(family));
      for (const family of ['write', 'save', 'ledger', 'retry'] as const)
        expect(later.get(family)).toBe(after.get(family));
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('a record digest covers the harness digest', () => {
    const k = WRITE_CASES[0]!;
    const input = (source: string) => ({
      harness: 'save-copy-store',
      source,
      book: k.book,
      results: k.results,
      check: k.check,
    });
    const record = full.records.find((r) => r.check === k.check)!;
    expect(record.inputDigest).toBe(inputDigest(k.check, input(WRITE_IDENTITY.digest)));
    expect(record.inputDigest).not.toBe(inputDigest(k.check, input('0'.repeat(64))));
  });
});
