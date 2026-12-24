// Tests of the edit facade family of the workbook read owner: the shared subject IDs, the records
// of the edit facade checks, their fault controls, and the harness identity of the added families,
// which keeps the input digests of the first families.
import { beforeAll, describe, expect, test } from 'bun:test';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { buildInventory, workingTree, type Inventory } from '../../action-inventory/index.ts';
import { inputDigest } from '../supervisor/observe.ts';
import { ADDED_HARNESS_FILES, changedAddedFamilies, currentAddedDigests } from './added-harness.ts';
import { EDIT_CASES, EDIT_IDENTITY } from './edit-checks.ts';
import { signalFaults } from './calculation-checks.ts';
import { editFaultControls } from './edit-faults.ts';
import { harnessDigest } from '../supervisor/harness.ts';
import { HARNESS_FILES, type Family } from './harness.ts';
import { faultControls } from './faults.ts';
import { faultRuns } from './session-checks.ts';
import { runChecks, type CheckResult } from './table-areas-checks.ts';
import { ACCESS_RELEASE, FIXED_SUBJECTS, OPEN_FACTORY, OWNER_FORGOTTEN } from './subjects.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const OWN = 'scripts/bench/action-owners/workbook-read';

let head: Inventory;
let full: CheckResult;

beforeAll(async () => {
  head = buildInventory(workingTree(ROOT));
  full = await runChecks(head, true);
}, 60_000);

const SHARED = [OPEN_FACTORY, OWNER_FORGOTTEN, ACCESS_RELEASE];

describe('shared subjects', () => {
  test('the edit facade checks name the fixed subjects of the read facade calls', () => {
    const fixed = new Set(FIXED_SUBJECTS.map((s) => s.id));
    for (const id of SHARED) expect(fixed.has(id)).toBe(true);
    expect([...new Set(EDIT_CASES.map((k) => k.id))]).toEqual(SHARED);
    for (const id of SHARED) {
      const mine = full.records.filter((r) => r.subject.id === id);
      // The read facade cases keep their checks; the edit facade adds a positive and a control.
      for (const role of ['positive', 'control'] as const) {
        const checks = EDIT_CASES.filter((k) => k.id === id && k.role === role).map((k) => k.check);
        expect(checks.length).toBeGreaterThan(0);
        for (const check of checks) expect(mine.some((r) => r.check === check)).toBe(true);
      }
      expect(mine.some((r) => !r.check.startsWith('workbook-read.edit-facade.'))).toBe(true);
    }
  });
});

describe('edit facade records', () => {
  test('every case runs, verifies, and has a control with another outcome per subject', () => {
    expect(full.errors).toEqual([]);
    const mine = full.records.filter((r) => r.check.startsWith('workbook-read.edit-facade.'));
    expect(mine.map((r) => r.check).sort()).toEqual(EDIT_CASES.map((k) => k.check).sort());
    for (const r of mine) expect([r.check, r.actual]).toEqual([r.check, r.expected]);
    for (const id of SHARED) {
      const cases = EDIT_CASES.filter((k) => k.id === id);
      const positive = new Set(cases.filter((k) => k.role === 'positive').map((k) => k.expected));
      expect(cases.some((k) => k.role === 'control' && !positive.has(k.expected))).toBe(true);
    }
  });

  test('a record digest covers the harness digest of the edit family', () => {
    const k = EDIT_CASES[0]!;
    const input = (source: string) => ({
      harness: 'edit-facade-trusted-backend',
      source,
      uploadBytes: 4,
      check: k.check,
    });
    const record = full.records.find((r) => r.check === k.check)!;
    expect(record.inputDigest).toBe(inputDigest(k.check, input(EDIT_IDENTITY.digest)));
    expect(record.inputDigest).not.toBe(inputDigest(k.check, input('0'.repeat(64))));
  });

  test('every edit fault control is detected', async () => {
    const results = await editFaultControls();
    expect(results.map((r) => r.control).sort()).toEqual([
      'edit-generation-malformed',
      'edit-owner-kept',
      'edit-release-unreported',
    ]);
    expect(results.filter((r) => !r.detected)).toEqual([]);
  });

  test('the run of the owner includes the edit fault controls after the first controls', async () => {
    const names = (rs: readonly { control: string }[]) => rs.map((r) => r.control);
    const runs = await faultRuns();
    expect(names(runs)).toEqual([
      ...names(await faultControls()),
      ...names(await editFaultControls()),
      ...names(await signalFaults()),
    ]);
    expect(runs.filter((r) => !r.detected)).toEqual([]);
  });
});

describe('added harness identity', () => {
  test('the first families list no added module; each added family lists the first common set', () => {
    const added = [`${OWN}/added-harness.ts`, `${OWN}/edit-checks.ts`, `${OWN}/edit-faults.ts`];
    const first = new Set(Object.values(HARNESS_FILES).flat());
    expect(added.filter((p) => first.has(p))).toEqual([]);
    for (const paths of Object.values(ADDED_HARNESS_FILES))
      for (const p of [`${OWN}/subjects.ts`, `${OWN}/harness.ts`, added[0]!])
        expect(paths).toContain(p);
    const now = currentAddedDigests();
    expect(changedAddedFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('edit', '0'.repeat(64));
    expect(changedAddedFamilies(now, moved, now)).toEqual(['edit']);
  });

  test('a changed added module moves only the added families', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-harness-edit-'));
    try {
      const paths = new Set([
        ...Object.values(HARNESS_FILES).flat(),
        ...Object.values(ADDED_HARNESS_FILES).flat(),
      ]);
      for (const p of paths) {
        mkdirSync(dirname(join(dir, p)), { recursive: true });
        copyFileSync(join(ROOT, p), join(dir, p));
      }
      const firstOf = () =>
        (Object.keys(HARNESS_FILES) as Family[]).map((f) => harnessDigest(HARNESS_FILES[f], dir));
      const first = firstOf();
      const added = currentAddedDigests(dir);
      const own = join(dir, `${OWN}/added-harness.ts`);
      writeFileSync(own, `${readFileSync(own, 'utf8')}\n// changed\n`);
      expect(firstOf()).toEqual(first);
      for (const [family, digest] of currentAddedDigests(dir))
        expect([family, digest]).not.toEqual([family, added.get(family)]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
