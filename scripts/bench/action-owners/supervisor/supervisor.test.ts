// Tests of the supervisor owner checks: the fixed subject list against the inventory, the
// source binding, the records of `runChecks`, the fault controls, and the redaction of evidence.
// Every input is synthetic; the server code runs in process over in-memory links and the
// isolation owner's trusted in-memory host.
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
  memoryTree,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import { CAPSULE_CASES } from './capsule-checks.ts';
import { faultControls } from './faults.ts';
import { GATE_CASES } from './gate-checks.ts';
import { runChecks, type CheckResult } from './index.ts';
import { code, inputDigest } from './observe.ts';
import { REGION_CASES } from './region-checks.ts';
import { readScope, scopeFingerprints } from './source.ts';
import {
  CAPSULE_EXEC,
  CAPSULE_OPERATION,
  FIXED_SUBJECTS,
  SUPERVISOR_CLOSE,
  subjectProblems,
} from './subjects.ts';
import { SUPERVISOR_CASES } from './supervisor-checks.ts';
import { LINK_CASES, LINK_IDENTITY, LINK_LIMITS } from './worker-link-checks.ts';
import {
  changedFamilies,
  currentDigests,
  harnessDigest,
  HARNESS_FILES,
  type Family,
} from './harness.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const CAPSULE_FILE = 'packages/server/src/supervisor/capsule.ts';
const SUPERVISOR_FILE = 'packages/server/src/supervisor/supervisor.ts';

let head: Inventory;
let core: CheckResult;
let full: CheckResult;

beforeAll(async () => {
  head = buildInventory(workingTree(ROOT));
  core = await runChecks(head, false);
  full = await runChecks(head, true);
}, 60_000);

/** An inventory over the scope files only, with one file replaced in memory. */
function scopeInventory(path: string, edit: (text: string) => string): Inventory {
  const files = { ...readScope(ROOT).files };
  files[path] = edit(files[path]!);
  return buildInventory(memoryTree('edited', files));
}

describe('fixed subjects', () => {
  test('the fixed list equals the inventory subjects of the scope', () => {
    expect(subjectProblems(head)).toEqual([]);
  });

  test('a removed listener, a new listener and a new close path each fail the list', () => {
    const removed = scopeInventory(CAPSULE_FILE, (t) =>
      t.replace("op.signal.addEventListener('abort', onAbort, { once: true });", 'void onAbort;')
    );
    const idx = FIXED_SUBJECTS.findIndex((s) => s.id === CAPSULE_OPERATION);
    expect(subjectProblems(removed)).toContainEqual({ code: 'missing', index: idx });
    const added = scopeInventory(CAPSULE_FILE, (t) =>
      t.replace(
        '  #shutdown(): void {',
        "  watch(s: AbortSignal): void {\n    s.addEventListener('abort', () => undefined);\n  }\n\n  #shutdown(): void {"
      )
    );
    expect(subjectProblems(added)).toContainEqual({ code: 'uncovered', index: -1 });
  });
});

describe('source binding', () => {
  test('the scope inventory gives every fixed subject its head fingerprint', () => {
    const executed = scopeFingerprints(readScope(ROOT));
    const subjects = subjectsOf(head);
    for (const s of FIXED_SUBJECTS)
      expect(executed.get(s.id)).toBe(subjects.get(s.id)!.fingerprint);
  });

  test('a changed close body changes the fingerprint, so a record cannot bind to it', () => {
    const edited = scopeInventory(SUPERVISOR_FILE, (t) =>
      t.replace('this.#shutdown = true;', 'this.#shutdown = true;\n    void 0;')
    );
    expect(subjectsOf(edited).get(SUPERVISOR_CLOSE)!.fingerprint).not.toBe(
      subjectsOf(head).get(SUPERVISOR_CLOSE)!.fingerprint
    );
  });

  test('a head inventory that disagrees with the executed source gives no records for it', async () => {
    const drifted = scopeInventory(SUPERVISOR_FILE, (t) =>
      t.replace('this.#shutdown = true;', 'this.#shutdown = true;\n    void 0;')
    );
    const r = await runChecks(drifted, false);
    const index = FIXED_SUBJECTS.findIndex((s) => s.id === SUPERVISOR_CLOSE);
    expect(r.errors).toContain(`supervisor.source-drift.${index}`);
    expect(r.records.some((x) => x.subject.id === SUPERVISOR_CLOSE)).toBe(false);
  });
});

describe('records', () => {
  test('without browser: core subjects only, every state, every outcome verified', () => {
    expect(core.errors).toEqual([]);
    expect(core.records.every((r) => r.adapter === 'core')).toBe(true);
    for (const s of FIXED_SUBJECTS.filter((f) => f.adapters.includes('core')))
      for (const state of s.states)
        expect(core.records.some((r) => r.subject.id === s.id && r.state === state)).toBe(true);
    expect(core.records.filter((r) => r.actual !== r.expected)).toEqual([]);
  });

  test('with browser: every subject and state has a record, and the run reports no error', () => {
    expect(full.errors).toEqual([]);
    for (const s of FIXED_SUBJECTS)
      for (const adapter of s.adapters)
        for (const state of s.states)
          expect(
            full.records.some(
              (r) => r.subject.id === s.id && r.adapter === adapter && r.state === state
            )
          ).toBe(true);
    const parsed = parseEvidence({ schema: 1, records: full.records });
    expect(parsed.ok).toBe(true);
  });

  test('active-state cancellations and refused controls verify on every adapter', () => {
    for (const r of full.records.filter((x) => x.state === 'active'))
      expect([r.check, r.actual]).toEqual([r.check, r.expected]);
  });

  test('every record binds to the head fingerprint of its subject', () => {
    const subjects = subjectsOf(head);
    for (const r of full.records)
      expect(r.fingerprint).toBe(subjects.get(r.subject.id)!.fingerprint);
  });

  test('every outcome verifies, including released listeners after their scope ends', () => {
    expect(full.records.filter((r) => r.actual !== r.expected).map((r) => r.check)).toEqual([]);
  });

  test('input digests and expected outcomes are stable between runs', async () => {
    const again = await runChecks(head, false);
    const key = (r: (typeof core.records)[number]) => `${r.check}|${r.inputDigest}|${r.expected}`;
    expect(again.records.map(key)).toEqual(core.records.map(key));
  });

  test('records and errors hold no path of the run', () => {
    const text = JSON.stringify([full.records, full.errors]);
    expect(text.includes(tmpdir())).toBe(false);
    expect(text.includes(ROOT)).toBe(false);
    expect(text.includes('regions.bin')).toBe(false);
  });

  test('check IDs are unique, prefixed and fixed', () => {
    const ids = [
      ...CAPSULE_CASES,
      ...GATE_CASES,
      ...SUPERVISOR_CASES,
      ...REGION_CASES,
      ...LINK_CASES,
    ].map((k) => k.check);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every((id) => id.startsWith('supervisor.'))).toBe(true);
    expect(full.records.map((r) => r.check).sort()).toEqual([...ids].sort());
  });

  test('the two capsule consumer sites have their own records', () => {
    expect(full.records.filter((r) => r.subject.id === CAPSULE_OPERATION).length).toBe(5);
    expect(full.records.filter((r) => r.subject.id === CAPSULE_EXEC).length).toBe(5);
  });
});

describe('fault controls', () => {
  test('every harness-only fault changes the outcome of its check', async () => {
    const results = await faultControls(() => true);
    expect(results.map((r) => r.control).sort()).toEqual(
      [
        'capsule-close-ignored',
        'capsule-run-deaf',
        'listener-probe',
        'operation-drops-abort',
        'operation-pins-listener',
        'region-dispose-keeps-file',
        'run-drops-abort',
        'supervisor-close-report-only',
        'worker-link-close-ignored',
      ].sort()
    );
    expect(results.filter((r) => !r.detected)).toEqual([]);
  }, 30_000);
});

describe('outcome codes', () => {
  test('a code refuses text outside the fixed grammar', () => {
    expect(
      code([
        ['end', 'ok'],
        ['held', 0],
      ])
    ).toBe('end-ok.held-0');
    expect(() => code([['end', 'Not a token']])).toThrow();
    expect(() => code([['end', '../x']])).toThrow();
    expect(() => code([['n', -1]])).toThrow();
    expect(() => code(Array.from({ length: 12 }, () => ['facet', 'value'] as const))).toThrow();
  });

  test('an input digest covers the check ID and the bytes', () => {
    const a = inputDigest('supervisor.x', { b: new Uint8Array([1, 2]) });
    expect(a).toMatch(/^[0-9a-f]{64}$/);
    expect(inputDigest('supervisor.y', { b: new Uint8Array([1, 2]) })).not.toBe(a);
    expect(inputDigest('supervisor.x', { b: new Uint8Array([1, 3]) })).not.toBe(a);
  });
});

describe('harness identity', () => {
  const families = Object.keys(HARNESS_FILES) as Family[];

  test('every harness module of this folder belongs to a family, and every listed file exists', () => {
    const listed = new Set(Object.values(HARNESS_FILES).flat());
    const own = readdirSync(import.meta.dir).filter(
      (n) => n.endsWith('.ts') && !n.endsWith('.test.ts') && n !== 'index.ts' && n !== 'source.ts'
    );
    for (const name of own)
      expect(listed.has(`scripts/bench/action-owners/supervisor/${name}`)).toBe(true);
    for (const family of families) expect(() => harnessDigest(HARNESS_FILES[family])).not.toThrow();
  });

  test('a changed setting in a copy of a harness file changes its family digest', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-harness-check-'));
    try {
      const paths = HARNESS_FILES.link;
      for (const path of paths) {
        const to = join(dir, path);
        mkdirSync(dirname(to), { recursive: true });
        copyFileSync(join(ROOT, path), to);
      }
      expect(harnessDigest(paths, dir)).toBe(harnessDigest(paths, ROOT));
      const file = join(dir, 'scripts/bench/action-owners/supervisor/worker-link-checks.ts');
      writeFileSync(file, readFileSync(file, 'utf8').replace('nextOp: () => 1', 'nextOp: () => 2'));
      expect(harnessDigest(paths, dir)).not.toBe(harnessDigest(paths, ROOT));
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('a record digest covers the loaded harness digest of its family', () => {
    const k = LINK_CASES[0]!;
    const input = (source: string) => ({
      harness: 'worker-link-memory',
      source,
      limits: LINK_LIMITS,
      check: k.check,
    });
    const record = full.records.find((r) => r.check === k.check)!;
    expect(record.inputDigest).toBe(inputDigest(k.check, input(LINK_IDENTITY.digest)));
    expect(record.inputDigest).not.toBe(inputDigest(k.check, input('0'.repeat(64))));
  });

  test('the loaded digests equal the files now, and any disagreement names its family', () => {
    const now = currentDigests();
    expect(now.get('link')).toBe(LINK_IDENTITY.digest);
    expect(changedFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('gate', '0'.repeat(64));
    expect(changedFamilies(now, moved, now)).toEqual(['gate']);
    expect(changedFamilies(now, now, moved)).toEqual(['gate']);
    const missing = new Map(now);
    missing.delete('supervisor');
    expect(changedFamilies(missing, now, now)).toEqual(['supervisor']);
  });
});
