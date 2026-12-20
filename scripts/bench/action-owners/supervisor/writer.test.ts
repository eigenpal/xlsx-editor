// Tests of the writer family of the supervisor owner (server task 2.3): the write preparation
// listener in the fixed lists, its records, its fault controls, and the harness identity of the
// writer families, which keeps the input digests of the earlier families.
import { beforeAll, describe, expect, test } from 'bun:test';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import {
  buildInventory,
  memoryTree,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import { ADDED_HARNESS_FILES, currentAddedDigests } from './added-harness.ts';
import { ALL_SUBJECTS } from './added-subjects.ts';
import { currentDigests, HARNESS_FILES } from './harness.ts';
import { withoutCalculationJoin } from '../workbook-read/calculation-sites.ts';
import { withoutSavePath } from '../workbook-save/subjects.ts';
import { runChecks, type CheckResult } from './index.ts';
import { inputDigest } from './observe.ts';
import { PREPARE_CASES, PREPARE_IDENTITY, REVISION } from './prepare-checks.ts';
import { readScope } from './source.ts';
import { writerFaultControls } from './writer-faults.ts';
import {
  changedWriterFamilies,
  currentWriterDigests,
  WRITER_HARNESS_FILES,
} from './writer-harness.ts';
import {
  PREPARE_LISTENER,
  SUPERVISOR_SUBJECTS,
  supervisorSubjectProblems,
  WRITER_SUBJECTS,
} from './writer-subjects.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const OWN = 'scripts/bench/action-owners/supervisor';
const PREPARE_FILE = 'packages/server/src/supervisor/writer-prepare.ts';
const LISTEN = "signal.addEventListener('abort', cancel, { once: true });";

let head: Inventory;
let full: CheckResult;

beforeAll(async () => {
  head = buildInventory(workingTree(ROOT));
  full = await runChecks(head, true);
}, 60_000);

function scopeInventory(path: string, edit: (text: string) => string): Inventory {
  const files = { ...readScope(ROOT).files };
  files[path] = edit(files[path]!);
  return buildInventory(memoryTree('edited', files));
}

describe('writer subjects', () => {
  test('the writer subjects follow the earlier lists, which keep their order', () => {
    expect(SUPERVISOR_SUBJECTS.slice(0, ALL_SUBJECTS.length)).toEqual([...ALL_SUBJECTS]);
    expect(SUPERVISOR_SUBJECTS.slice(ALL_SUBJECTS.length)).toEqual([...WRITER_SUBJECTS]);
    expect(supervisorSubjectProblems(withoutCalculationJoin(withoutSavePath(head)))).toEqual([]);
  });

  test('a removed preparation listener and a new one each fail the list', () => {
    const removed = scopeInventory(PREPARE_FILE, (t) => {
      expect(t.includes(LISTEN)).toBe(true);
      return t.replace(LISTEN, 'void cancel;');
    });
    expect(supervisorSubjectProblems(removed)).toContainEqual({
      code: 'missing',
      index: ALL_SUBJECTS.length,
    });
    const added = scopeInventory(PREPARE_FILE, (t) =>
      t.replace(LISTEN, `${LISTEN}\n  signal.addEventListener('abort', () => undefined);`)
    );
    expect(supervisorSubjectProblems(added)).toContainEqual({ code: 'uncovered', index: -1 });
  });
});

describe('writer records', () => {
  test('every state has a positive record, every record verifies, and controls differ', () => {
    expect(full.errors).toEqual([]);
    const mine = full.records.filter((r) => r.subject.id === PREPARE_LISTENER);
    expect(mine.map((r) => r.check).sort()).toEqual(PREPARE_CASES.map((k) => k.check).sort());
    for (const r of mine) expect([r.check, r.actual]).toEqual([r.check, r.expected]);
    for (const state of WRITER_SUBJECTS[0]!.states)
      expect(PREPARE_CASES.some((k) => k.role === 'positive' && k.state === state)).toBe(true);
    const positive = new Set(
      PREPARE_CASES.filter((k) => k.role === 'positive').map((k) => k.expected)
    );
    const controls = PREPARE_CASES.filter((k) => k.role === 'control');
    expect(controls.length).toBe(3);
    for (const k of controls) expect(positive.has(k.expected)).toBe(false);
  });

  test('without noncore adapters no writer record runs', async () => {
    const core = await runChecks(head, false);
    expect(core.records.some((r) => r.subject.id === PREPARE_LISTENER)).toBe(false);
  });

  test('a record digest covers the harness digest of the writer family', () => {
    const k = PREPARE_CASES[0]!;
    const input = (source: string) => ({
      harness: 'writer-prepare-port',
      source,
      revision: REVISION,
      check: k.check,
    });
    const record = full.records.find((r) => r.check === k.check)!;
    expect(record.inputDigest).toBe(inputDigest(k.check, input(PREPARE_IDENTITY.digest)));
    expect(record.inputDigest).not.toBe(inputDigest(k.check, input('0'.repeat(64))));
  });

  test('every writer fault control is detected', async () => {
    const results = await writerFaultControls(() => true);
    expect(results.map((r) => r.control).sort()).toEqual([
      'prepare-aborted-signal-copied',
      'prepare-reopen-signal-copied',
      'prepare-signal-copied',
    ]);
    expect(results.filter((r) => !r.detected)).toEqual([]);
    expect(await writerFaultControls((a) => a === 'core')).toEqual([]);
  });
});

describe('writer harness identity', () => {
  test('earlier families list no writer module; each writer family lists the earlier common set', () => {
    const writerModules = [
      `${OWN}/writer-subjects.ts`,
      `${OWN}/writer-harness.ts`,
      `${OWN}/writer-faults.ts`,
      `${OWN}/prepare-checks.ts`,
    ];
    const earlier = new Set([
      ...Object.values(HARNESS_FILES).flat(),
      ...Object.values(ADDED_HARNESS_FILES).flat(),
    ]);
    expect(writerModules.filter((p) => earlier.has(p))).toEqual([]);
    for (const paths of Object.values(WRITER_HARNESS_FILES))
      for (const p of [
        `${OWN}/observe.ts`,
        `${OWN}/subjects.ts`,
        `${OWN}/harness.ts`,
        `${OWN}/added-subjects.ts`,
        `${OWN}/added-harness.ts`,
        ...writerModules.slice(0, 2),
      ])
        expect(paths).toContain(p);
    const now = currentWriterDigests();
    expect(changedWriterFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('writer', '0'.repeat(64));
    expect(changedWriterFamilies(now, moved, now)).toEqual(['writer']);
  });

  test('a changed writer module moves only the writer families', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-harness-writer-'));
    try {
      const paths = new Set([
        ...Object.values(HARNESS_FILES).flat(),
        ...Object.values(ADDED_HARNESS_FILES).flat(),
        ...Object.values(WRITER_HARNESS_FILES).flat(),
      ]);
      for (const p of paths) {
        mkdirSync(dirname(join(dir, p)), { recursive: true });
        copyFileSync(join(ROOT, p), join(dir, p));
      }
      const first = currentDigests(dir);
      const added = currentAddedDigests(dir);
      const writer = currentWriterDigests(dir);
      const file = join(dir, `${OWN}/writer-subjects.ts`);
      writeFileSync(file, `${readFileSync(file, 'utf8')}\n// changed\n`);
      expect(currentDigests(dir)).toEqual(first);
      expect(currentAddedDigests(dir)).toEqual(added);
      for (const [family, digest] of currentWriterDigests(dir))
        expect([family, digest]).not.toEqual([family, writer.get(family)]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
