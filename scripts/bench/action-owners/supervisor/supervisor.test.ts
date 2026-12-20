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
import { CAPSULE_EXEC, CAPSULE_OPERATION, FIXED_SUBJECTS, SUPERVISOR_CLOSE } from './subjects.ts';
import {
  ADDED_SUBJECTS,
  ALL_SUBJECTS,
  allSubjectProblems,
  CHECKED_BY_READS,
  COMMAND_SINK,
  GATE_PROMISE,
  GATE_THENABLE,
  OPEN_SOURCE,
  OPEN_SOURCE_NEXT,
  OPEN_SOURCE_RETURN,
  UPLOAD_DISPOSE,
  UPLOAD_LISTENER,
} from './added-subjects.ts';
import {
  ADDED_HARNESS_FILES,
  changedAddedFamilies,
  currentAddedDigests,
  type AddedFamily,
} from './added-harness.ts';
import { addedFaultControls } from './added-faults.ts';
import { withoutCalculationJoin } from '../workbook-read/calculation-sites.ts';
import { withoutSavePath } from '../workbook-save/subjects.ts';
import { supervisorSubjectProblems } from './writer-subjects.ts';
import { WRITER_HARNESS_FILES } from './writer-harness.ts';
import { PREPARE_CASES } from './prepare-checks.ts';
import { SUPERVISOR_CASES } from './supervisor-checks.ts';
import { UPLOAD_CASES, UPLOAD_IDENTITY } from './upload-checks.ts';
import { COMMAND_CASES, COMMAND_IDENTITY } from './command-checks.ts';
import { FIXED_SUBJECTS as READ_SUBJECTS } from '../workbook-read/subjects.ts';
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
  test('the fixed lists equal the inventory subjects of the scope', () => {
    // The abort listeners of a supervised save belong to the workbook save owner.
    const own = withoutCalculationJoin(withoutSavePath(head));
    expect(supervisorSubjectProblems(own)).toEqual([]);
    // The earlier lists alone leave only the write preparation listener uncovered.
    expect(allSubjectProblems(own)).toEqual([{ code: 'uncovered', index: -1 }]);
    // Without the claim, the save listeners of the scope are uncovered here.
    expect(supervisorSubjectProblems(head).length).toBeGreaterThan(0);
  });

  test('the added subjects follow the first list, which keeps its order and its subjects', () => {
    expect(ALL_SUBJECTS.slice(0, FIXED_SUBJECTS.length)).toEqual([...FIXED_SUBJECTS]);
    expect(ALL_SUBJECTS.slice(FIXED_SUBJECTS.length)).toEqual([...ADDED_SUBJECTS]);
    const first = new Set(FIXED_SUBJECTS.map((s) => s.id));
    expect(ADDED_SUBJECTS.some((s) => first.has(s.id))).toBe(false);
  });

  test('sites that the read owner checks are named there once, never here', () => {
    const own = new Set(ALL_SUBJECTS.map((s) => s.id));
    const read = new Set(READ_SUBJECTS.map((s) => s.id));
    expect(CHECKED_BY_READS.length).toBe(2);
    for (const id of CHECKED_BY_READS) {
      expect(own.has(id)).toBe(false);
      expect(read.has(id)).toBe(true);
      expect(subjectsOf(head).has(id)).toBe(true);
    }
    const dropped = READ_SUBJECTS.filter((s) => s.id !== CHECKED_BY_READS[0]);
    const problems = allSubjectProblems(head, dropped);
    expect(problems).toContainEqual({ code: 'unclaimed', index: 0 });
    expect(problems).toContainEqual({ code: 'uncovered', index: -1 });
  });

  test('a removed listener, a new listener and a new close path each fail the list', () => {
    const removed = scopeInventory(CAPSULE_FILE, (t) =>
      t.replace("op.signal.addEventListener('abort', onAbort, { once: true });", 'void onAbort;')
    );
    const idx = FIXED_SUBJECTS.findIndex((s) => s.id === CAPSULE_OPERATION);
    expect(allSubjectProblems(removed)).toContainEqual({ code: 'missing', index: idx });
    const added = scopeInventory(CAPSULE_FILE, (t) =>
      t.replace(
        '  #shutdown(): void {',
        "  watch(s: AbortSignal): void {\n    s.addEventListener('abort', () => undefined);\n  }\n\n  #shutdown(): void {"
      )
    );
    expect(allSubjectProblems(added)).toContainEqual({ code: 'uncovered', index: -1 });
  });
});

describe('source binding', () => {
  test('the scope inventory gives every fixed subject its head fingerprint', () => {
    const executed = scopeFingerprints(readScope(ROOT));
    const subjects = subjectsOf(head);
    for (const s of ALL_SUBJECTS) expect(executed.get(s.id)).toBe(subjects.get(s.id)!.fingerprint);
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
    for (const s of ALL_SUBJECTS.filter((f) => f.adapters.includes('core')))
      for (const state of s.states)
        expect(core.records.some((r) => r.subject.id === s.id && r.state === state)).toBe(true);
    expect(core.records.filter((r) => r.actual !== r.expected)).toEqual([]);
  });

  test('with browser: every subject and state has a record, and the run reports no error', () => {
    expect(full.errors).toEqual([]);
    for (const s of ALL_SUBJECTS)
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
      ...UPLOAD_CASES,
      ...COMMAND_CASES,
      ...PREPARE_CASES,
    ].map((k) => k.check);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every((id) => id.startsWith('supervisor.'))).toBe(true);
    expect(full.records.map((r) => r.check).sort()).toEqual([...ids].sort());
  });

  test('the two capsule consumer sites have their own records', () => {
    expect(full.records.filter((r) => r.subject.id === CAPSULE_OPERATION).length).toBe(5);
    expect(full.records.filter((r) => r.subject.id === CAPSULE_EXEC).length).toBe(5);
  });

  test('the upload deadline route, its listener and the source factory have their own records', () => {
    const count = (id: string, adapter: string) =>
      full.records.filter((r) => r.subject.id === id && r.adapter === adapter).length;
    expect(count(UPLOAD_DISPOSE, 'core')).toBe(3);
    expect(count(UPLOAD_LISTENER, 'server')).toBe(5);
    expect(count(OPEN_SOURCE, 'server')).toBe(2);
    expect(core.records.some((r) => r.subject.id === UPLOAD_DISPOSE)).toBe(true);
    expect(core.records.some((r) => r.subject.id === UPLOAD_LISTENER)).toBe(false);
  });

  test('the iterator calls of the source and the sink calls each have a positive and a refusal', () => {
    for (const id of [
      OPEN_SOURCE_NEXT,
      OPEN_SOURCE_RETURN,
      COMMAND_SINK,
      GATE_PROMISE,
      GATE_THENABLE,
    ]) {
      const mine = full.records.filter((r) => r.subject.id === id);
      expect(mine.map((r) => r.subject.kind)).toEqual(mine.map(() => 'dynamic'));
      expect(mine.length).toBe(2);
      expect(new Set(mine.map((r) => r.expected)).size).toBe(2);
      expect(core.records.some((r) => r.subject.id === id)).toBe(false);
    }
    const refused = full.records.find((r) => r.check === 'supervisor.command-sink.active.refused');
    expect(refused?.actual).toBe('missing-invalid-command.throws-invalid-command.calls-0');
  });

  test('a dispose leaves an abort to the state check only: the step settles with its work', () => {
    const r = full.records.find(
      (x) => x.check === 'supervisor.upload-deadline.dispose.active.pending'
    );
    expect(r?.actual.startsWith('early-no.step-ended.refusal-closed.')).toBe(true);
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

  test('every added fault changes the outcome of its check', async () => {
    const results = await addedFaultControls(() => true);
    expect(results.map((r) => r.control).sort()).toEqual(
      [
        'gate-thenable-stripped',
        'sink-methods-copied',
        'source-methods-unbound',
        'upload-dispose-skipped',
        'upload-listener-kept',
      ].sort()
    );
    expect(results.filter((r) => !r.detected)).toEqual([]);
    const core = await addedFaultControls((adapter) => adapter === 'core');
    expect(core.map((r) => r.control)).toEqual(['upload-dispose-skipped']);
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
    const listed = new Set([
      ...Object.values(HARNESS_FILES).flat(),
      ...Object.values(ADDED_HARNESS_FILES).flat(),
      ...Object.values(WRITER_HARNESS_FILES).flat(),
    ]);
    const own = readdirSync(import.meta.dir).filter(
      (n) => n.endsWith('.ts') && !n.endsWith('.test.ts') && n !== 'index.ts' && n !== 'source.ts'
    );
    for (const name of own)
      expect(listed.has(`scripts/bench/action-owners/supervisor/${name}`)).toBe(true);
    for (const family of families) expect(() => harnessDigest(HARNESS_FILES[family])).not.toThrow();
    for (const family of Object.keys(ADDED_HARNESS_FILES) as AddedFamily[])
      expect(() => harnessDigest(ADDED_HARNESS_FILES[family])).not.toThrow();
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

  test('the added families are checked the same way, apart from the first ones', () => {
    const now = currentAddedDigests();
    expect(now.get('upload')).toBe(UPLOAD_IDENTITY.digest);
    expect(now.get('command')).toBe(COMMAND_IDENTITY.digest);
    expect(changedAddedFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('command', '0'.repeat(64));
    expect(changedAddedFamilies(now, moved, now)).toEqual(['command']);
    const missing = new Map(now);
    missing.delete('upload');
    expect(changedAddedFamilies(missing, now, now)).toEqual(['upload']);
    // The first families never list an added module, and each added family lists every file of
    // the first families' common set.
    const addedModules = [
      `${OWN}/added-subjects.ts`,
      `${OWN}/added-harness.ts`,
      `${OWN}/added-faults.ts`,
      `${OWN}/upload-checks.ts`,
      `${OWN}/command-checks.ts`,
    ];
    const firstFiles = new Set(Object.values(HARNESS_FILES).flat());
    expect(addedModules.filter((path) => firstFiles.has(path))).toEqual([]);
    for (const paths of Object.values(ADDED_HARNESS_FILES))
      for (const path of [...LEGACY_COMMON, `${OWN}/added-subjects.ts`, `${OWN}/added-harness.ts`])
        expect(paths).toContain(path);
  });
});

/** The first owner modules that every family hashes, as the base lists them. */
const OWN = 'scripts/bench/action-owners/supervisor';
const LEGACY_COMMON = [`${OWN}/observe.ts`, `${OWN}/subjects.ts`, `${OWN}/harness.ts`];

/**
 * Pin all 32 original cases. The six close cases use a host that now supplies the
 * memory counters of a running worker. Their outcomes stay the same. A change to
 * any other host input must still fail, including during the host transition.
 */
const LEGACY: readonly (readonly [string, string, string, string, string, string])[] = [
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.operation:adapter.addEventListener:1',
    'supervisor.capsule.operation.active.cancel',
    'server',
    'active',
    'end-cancelled.added-1.unpaired-1',
    '1ae6ae4ea1295d89e114932cfffebb80a29825a29fe70e92e8031d7527dfd0e8',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.operation:adapter.addEventListener:1',
    'supervisor.capsule.operation.active.pre-aborted',
    'server',
    'active',
    'end-cancelled.added-0.unpaired-1',
    '96bf368ddab10d15ea827647649b400b707a9e2a5ba36bd681a9fbe7f57202a4',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.operation:adapter.addEventListener:1',
    'supervisor.capsule.operation.inactive.late-abort',
    'server',
    'inactive',
    'end-ok.reply-ok.effect-none.held-0',
    '0172d8fa85063662b14401bf6caf6f61e7ef9e27fc9ffed3ccddd2fd75290617',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.operation:adapter.addEventListener:1',
    'supervisor.capsule.operation.reopened.cancel',
    'server',
    'reopened',
    'prior-none.end-cancelled.unpaired-1',
    '671252b80f73186b98ef4afe6750261d779d51d94069130aeb4d90a9b5314301',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.operation:adapter.addEventListener:1',
    'supervisor.capsule.operation.disposed.close',
    'server',
    'disposed',
    'end-closed.effect-none.held-0.next-closed.next-added-0',
    'e811b0e0671e7a59e5e122f060827f88099ed3bca10dc7f79cc502952ef98982',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.#run:adapter.addEventListener:1',
    'supervisor.capsule.run.active.cancel',
    'server',
    'active',
    'calls-1.handler-aborted.end-cancelled.reply-refused',
    '3762326f7bb4685545932c3653b87c0ec2d3218cd1625e44c4837c37a6b84358',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.#run:adapter.addEventListener:1',
    'supervisor.capsule.run.active.pre-aborted',
    'server',
    'active',
    'calls-0.handler-none.end-cancelled.reply-refused',
    'ab40306a4d1f107ab1d6f51b56671b2696a7490c0df4c5b0d297c3514f0461e4',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.#run:adapter.addEventListener:1',
    'supervisor.capsule.run.inactive.late-abort',
    'server',
    'inactive',
    'end-ok.reply-ok.effect-none.handler-clear.held-0',
    'd619fe79f8734052511d49388d04196463649c3523ceecc102f99152fc959914',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.#run:adapter.addEventListener:1',
    'supervisor.capsule.run.reopened.cancel',
    'server',
    'reopened',
    'prior-none.handler-aborted.end-cancelled.reply-refused',
    'f074d69f0fe4bf54021bec2f12d2bf1374962eb9b8771efbb3b8e820255fd1d9',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule.ts#CapsuleState.#run:adapter.addEventListener:1',
    'supervisor.capsule.run.disposed.close',
    'server',
    'disposed',
    'handler-aborted.end-cancelled.effect-none.held-0',
    '8138a9b119c2ffba443ee9a3c23c6360ba82f05bd850c55d95646397d595e336',
  ],
  [
    'lifecycle:server/CapsuleState:close>CapsuleState.close',
    'supervisor.capsule.close.active.waiting',
    'core',
    'active',
    'wait-closed.req-connection-closed.why-local-close.next-closed',
    '3f1fe1e3a80cead1d506b6affdfecd98a9805aba19a7e1956d667575acb1b2fd',
  ],
  [
    'lifecycle:server/CapsuleState:close>CapsuleState.close',
    'supervisor.capsule.close.active.peer-first',
    'core',
    'active',
    'wait-closed.why-peer-close.close-ok.next-closed',
    'd882130098e6d149fbcfc2de9091256c3f2ea7fe55b68a5f607d235d457f95c4',
  ],
  [
    'lifecycle:server/CapsuleState:close>CapsuleState.close',
    'supervisor.capsule.close.disposed.again',
    'core',
    'disposed',
    'again-ok.count-same.record-same.why-local-close.next-closed',
    'd4a9694f0d684941789c1cdb8a3a9fa58ae00f94320af0614342723442bce556',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule-payload.ts#capsuleRun:adapter.addEventListener:1',
    'supervisor.capsule-run.active.input-end',
    'server',
    'active',
    'ready-yes.added-1.run-0.done-2.exit-0.held-0',
    '12d625620fbbeceb94973357d60ecfeb095dd2812f2447b2c65ace06d071d99d',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule-payload.ts#capsuleRun:adapter.addEventListener:1',
    'supervisor.capsule-run.active.mode-refused',
    'server',
    'active',
    'ready-no.added-0.run-throw.done-1.exit-1',
    '75e7bfdce6540d481912cc6d9034e4dd9509a7d817924b38d025f7374e164350',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule-payload.ts#capsuleRun:adapter.addEventListener:1',
    'supervisor.capsule-run.active.single-job-refused',
    'server',
    'active',
    'ready-no.added-0.run-throw.done-1.exit-1',
    '626121aca0e5e5c3698ab539e9d14af812fddf45fed512b530ed682401a40d4b',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule-payload.ts#capsuleRun:adapter.addEventListener:1',
    'supervisor.capsule-run.inactive.link-ended',
    'server',
    'inactive',
    'ready-yes.run-0.done-0.exit-0.late-none.held-0',
    'b9a6fd8b5beaac1e3759176dc94ccfccd9bc2a7856ea70d67ce5340df2e28b99',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule-payload.ts#capsuleRun:adapter.addEventListener:1',
    'supervisor.capsule-run.reopened.second-gate',
    'server',
    'reopened',
    'prior-none.ready-yes.run-0.done-2.exit-0.held-0',
    'aacc43c92a06ab02cb851b8186acb321dcdbb0f48b3d657ffd5925bb2aae167c',
  ],
  [
    'consumer:packages/server/src/supervisor/capsule-payload.ts#capsuleRun:adapter.addEventListener:1',
    'supervisor.capsule-run.disposed.after-exit',
    'server',
    'disposed',
    'late-none.exits-1.held-0',
    '0893f31feda53405265ca608fbe119a09d671b7121cd086e6f3a409b9d8900d9',
  ],
  [
    'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close',
    'supervisor.workbook-supervisor.close.active.running',
    'core',
    'active',
    'res-1.jobs-1.unver-0.end-cancelled.shut-yes.w-0.reap-clean',
    '9cdecc493e373a9abbe32a0046d0aa92979773ef2a060e4394058a6e8ed0d622',
  ],
  [
    'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close',
    'supervisor.workbook-supervisor.close.active.handed-off',
    'core',
    'active',
    'res-1.keep-0.kib-0.slots-0.w-0.reap-clean',
    'c6f97e0cf162dd3cd6fc3d46a41d9ffc9e1524c13b5f0ceca47f55442bb81397',
  ],
  [
    'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close',
    'supervisor.workbook-supervisor.close.active.handoff-refused',
    'core',
    'active',
    'res-1.keep-1.kib-4.slots-0.w-0.reap-clean',
    'fa04b405704e90a8fdb585d0f19a2ff9ac20b54eb49dbbaf4824550c8ab9ab7d',
  ],
  [
    'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close',
    'supervisor.workbook-supervisor.close.active.idle',
    'core',
    'active',
    'res-0.jobs-0.unver-0.launch-0.reap-clean',
    'cb0d4964485b147ddd36e40160e848cffd00fca73ef1441ee53b5e4034537a32',
  ],
  [
    'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close',
    'supervisor.workbook-supervisor.close.active.group-remains',
    'core',
    'active',
    'res-1.jobs-0.unver-1',
    'b8d5b0848f48335dfae046a8ebd185f4f31e9fad42c272f67a6046f2acca345f',
  ],
  [
    'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close',
    'supervisor.workbook-supervisor.close.disposed.again',
    'core',
    'disposed',
    'promise-same.report-same.submit-closed.open-closed.launch-same',
    '9a4d044dae35b44971956590b6649cafed9ddb00aa9d34d3603d004261c33ad5',
  ],
  [
    'lifecycle:server/openWorkerLink:close@object>connection.value.close()',
    'supervisor.worker-link.close.active.local',
    'core',
    'active',
    'reserved-yes.why-peer-close.lost-0.budget-0.peer-closed.port-0',
    'd2664074a35eec692f51c696efc4ded28e20d360906ad2672042da02a75a3367',
  ],
  [
    'lifecycle:server/openWorkerLink:close@object>connection.value.close()',
    'supervisor.worker-link.close.active.peer-first',
    'core',
    'active',
    'lost-1.after-1.budget-0',
    '235b28f0708aea8c0b0903a8efc71f7402424541293568d1f1393a85519f262f',
  ],
  [
    'lifecycle:server/openWorkerLink:close@object>connection.value.close()',
    'supervisor.worker-link.close.active.no-link',
    'core',
    'active',
    'opened-no.budget-0',
    '0b678d1166d1b69a5b39e27829e9754a581bdfe894a8d10200206ed3392ef583',
  ],
  [
    'lifecycle:server/openWorkerLink:close@object>connection.value.close()',
    'supervisor.worker-link.close.disposed.again',
    'core',
    'disposed',
    'again-ok.lost-0.budget-same.releases-1',
    '76e569ec66ee924eeb75339fa501cf492892cb7104b45c2d8ff43c7dfc867bc1',
  ],
  [
    'lifecycle:server/FileRegionStore:dispose>FileRegionStore.dispose',
    'supervisor.region-store.dispose.active.after-io',
    'core',
    'active',
    'trip-equal.layout-kept.file-removed.write-closed.read-closed',
    '96a27b12290aad801666c7e6be86d858254db87761118cf1ef0ea4d64086f4f1',
  ],
  [
    'lifecycle:server/FileRegionStore:dispose>FileRegionStore.dispose',
    'supervisor.region-store.dispose.active.file-gone',
    'core',
    'active',
    'dispose-rejected.again-ok.file-absent.sync-closed',
    'ecb4787d2d22aabb0482c43155a68c7699df42cde4f319bf86f071edf63a9794',
  ],
  [
    'lifecycle:server/FileRegionStore:dispose>FileRegionStore.dispose',
    'supervisor.region-store.dispose.disposed.again',
    'core',
    'disposed',
    'again-ok.file-absent.dir-0.sync-closed',
    '1fc783a4d84aee3c3502401474ea2c20e92c6d4ec4140989729071261d69a0b2',
  ],
];

describe('the records of the first families', () => {
  test('keep their subjects, checks, states, expected outcomes and input digests', () => {
    expect(LEGACY.length).toBe(32);
    for (const [id, check, adapter, state, expected, digest] of LEGACY) {
      const r = full.records.find((x) => x.check === check && x.adapter === adapter);
      expect([check, r?.subject.id, r?.state, r?.expected, r?.actual]).toEqual([
        check,
        id,
        state,
        expected,
        expected,
      ]);
      expect([check, r?.inputDigest]).toEqual([check, digest]);
    }
    const first = new Set(FIXED_SUBJECTS.map((s) => s.id));
    expect(full.records.filter((r) => first.has(r.subject.id)).length).toBe(LEGACY.length);
  });

  test('a changed added module changes only the added families; a first module changes both', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-harness-added-'));
    try {
      const paths = new Set([
        ...Object.values(HARNESS_FILES).flat(),
        ...Object.values(ADDED_HARNESS_FILES).flat(),
      ]);
      for (const path of paths) {
        const to = join(dir, path);
        mkdirSync(dirname(to), { recursive: true });
        copyFileSync(join(ROOT, path), to);
      }
      const first = currentDigests(dir);
      const added = currentAddedDigests(dir);
      expect(first).toEqual(currentDigests());
      expect(added).toEqual(currentAddedDigests());
      // An added subject module: every added family moves, no first family does.
      const subjectsFile = join(dir, `${OWN}/added-subjects.ts`);
      writeFileSync(subjectsFile, `${readFileSync(subjectsFile, 'utf8')}\n// changed\n`);
      expect(currentDigests(dir)).toEqual(first);
      for (const [family, digest] of currentAddedDigests(dir))
        expect([family, digest]).not.toEqual([family, added.get(family)]);
      // A first family module: that family moves, no other first family, and no added family.
      const before = currentAddedDigests(dir);
      const capsule = join(dir, `${OWN}/capsule-checks.ts`);
      writeFileSync(capsule, `${readFileSync(capsule, 'utf8')}\n// changed\n`);
      expect(currentDigests(dir).get('capsule')).not.toBe(first.get('capsule'));
      expect(currentDigests(dir).get('gate')).toBe(first.get('gate'));
      expect(currentAddedDigests(dir)).toEqual(before);
      // The common subject list: every family moves, the first and the added.
      const common = join(dir, `${OWN}/subjects.ts`);
      writeFileSync(common, `${readFileSync(common, 'utf8')}\n// changed\n`);
      for (const [family, digest] of currentDigests(dir))
        expect([family, digest]).not.toEqual([family, first.get(family)]);
      const moved = currentAddedDigests(dir);
      for (const family of Object.keys(ADDED_HARNESS_FILES) as AddedFamily[])
        expect(moved.get(family)).not.toBe(added.get(family));
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
