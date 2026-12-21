// Tests of the workbook write owner checks: the fixed subject list against the inventory, the
// records of `runChecks`, the fault controls, the harness identity and the redaction of evidence.
// Every input is a small synthetic workbook from the fixture builder, or a synthetic command; the
// server code runs in process with an in-memory journal region.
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
import { faultControls } from './faults.ts';
import { changedFamilies, currentDigests, HARNESS_FILES } from './harness.ts';
import { runChecks, type CheckResult } from './index.ts';
import {
  FIXED_SUBJECTS,
  HANDLERS_CLOSE,
  RECEIPT_CLOSE,
  subjectProblems,
  WRITER_INDEX,
  WRITER_SUBSCRIBE,
} from './subjects.ts';
import { WINDOW_CASES, WINDOW_IDENTITY } from './window-checks.ts';
import {
  RESULT_DISPOSE,
  RESULT_SUBSCRIBE,
  RESULTS,
  CALCULATION_CASES,
  CALCULATION_FILES,
  calculationFaults,
} from './calculation-checks.ts';
import { WRITER_CASES } from './writer-checks.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const OWN = 'scripts/bench/action-owners/workbook-write';
const WINDOW_FILE = 'packages/server/src/workbook-command/window.ts';
const WRITER_FILE = 'packages/server/src/workbook-writer/writer.ts';
const SUBSCRIBE_CALL = 'const unsubscribe = opened.subscribe((change) => {';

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

let head: Inventory;
let core: CheckResult;
let full: CheckResult;

beforeAll(async () => {
  head = buildInventory(workingTree(ROOT));
  core = await runChecks(head, false);
  full = await runChecks(head, true);
}, 60_000);

describe('fixed subjects', () => {
  test('the fixed list equals the inventory subjects of the scope', () => {
    expect(subjectProblems(head)).toEqual([]);
  });

  test('a removed subscription and a new close path each fail the list', () => {
    const removed = editedInventory(WRITER_FILE, (t) => {
      expect(t.includes(SUBSCRIBE_CALL)).toBe(true);
      return t.replace(SUBSCRIBE_CALL, 'const unsubscribe = ((change: unknown) => {');
    });
    const index = FIXED_SUBJECTS.findIndex((s) => s.id === WRITER_SUBSCRIBE);
    expect(subjectProblems(removed)).toContainEqual({ code: 'missing', index });
    const added = editedInventory(WINDOW_FILE, (t) =>
      t.replace(
        '  close(): void {',
        '  dispose(): void {\n    this.close();\n  }\n\n  close(): void {'
      )
    );
    expect(subjectProblems(added)).toContainEqual({ code: 'uncovered', index: -1 });
  });

  test('a changed close body changes the fingerprint, so a record cannot bind to it', () => {
    const edited = editedInventory(WINDOW_FILE, (t) =>
      t.replace('    this.#closed = true;', '    this.#closed = true;\n    void 0;')
    );
    expect(subjectsOf(edited).get(RECEIPT_CLOSE)!.fingerprint).not.toBe(
      subjectsOf(head).get(RECEIPT_CLOSE)!.fingerprint
    );
  });
});

describe('records', () => {
  test('without noncore adapters: the core routes only, in every state', () => {
    expect(core.errors).toEqual([]);
    expect(core.records.every((r) => r.adapter === 'core')).toBe(true);
    for (const id of [RECEIPT_CLOSE, HANDLERS_CLOSE, RESULT_DISPOSE])
      for (const state of ['active', 'disposed'])
        expect(core.records.some((r) => r.subject.id === id && r.state === state)).toBe(true);
  });

  test('every subject has every state and a control with another outcome, and no error', () => {
    expect(full.errors).toEqual([]);
    for (const s of [...FIXED_SUBJECTS, ...RESULTS]) {
      const mine = full.records.filter((r) => r.subject.id === s.id);
      for (const state of s.states)
        expect(mine.some((r) => r.state === state && r.adapter === s.adapters[0])).toBe(true);
    }
    const cases = [
      ...WINDOW_CASES.map((k) => ({ ...k, id: RECEIPT_CLOSE })),
      ...WRITER_CASES,
      ...CALCULATION_CASES,
    ];
    for (const id of [
      RECEIPT_CLOSE,
      HANDLERS_CLOSE,
      WRITER_SUBSCRIBE,
      WRITER_INDEX,
      RESULT_DISPOSE,
      RESULT_SUBSCRIBE,
    ]) {
      const mine = cases.filter((k) => k.id === id);
      const positive = new Set(mine.filter((k) => k.role === 'positive').map((k) => k.expected));
      expect(mine.some((k) => k.role === 'control' && !positive.has(k.expected))).toBe(true);
    }
  });

  test('every record verifies, binds to its head fingerprint and parses', () => {
    const subjects = subjectsOf(head);
    expect(full.records.length).toBe(
      WINDOW_CASES.length + WRITER_CASES.length + CALCULATION_CASES.length
    );
    for (const r of full.records) {
      expect([r.check, r.actual]).toEqual([r.check, r.expected]);
      expect(r.fingerprint).toBe(subjects.get(r.subject.id)!.fingerprint);
    }
    expect(parseEvidence({ schema: 1, records: full.records }).ok).toBe(true);
  });

  test('a head inventory that disagrees with the executed source gives no records for it', async () => {
    const drifted = editedInventory(WINDOW_FILE, (t) =>
      t.replace('    this.#closed = true;', '    this.#closed = true;\n    void 0;')
    );
    const r = await runChecks(drifted, false);
    const index = FIXED_SUBJECTS.findIndex((s) => s.id === RECEIPT_CLOSE);
    expect(r.errors).toContain(`workbook-write.source-drift.${index}`);
    expect(r.records.some((x) => x.subject.id === RECEIPT_CLOSE)).toBe(false);
  });

  test('input digests and expected outcomes are stable between runs', async () => {
    const again = await runChecks(head, true);
    const key = (r: (typeof full.records)[number]) => `${r.check}|${r.inputDigest}|${r.expected}`;
    expect(again.records.map(key)).toEqual(full.records.map(key));
  });

  test('records and errors hold no path of the run', () => {
    const text = JSON.stringify([full.records, full.errors]);
    expect(text.includes(tmpdir())).toBe(false);
    expect(text.includes(ROOT)).toBe(false);
  });

  test('check IDs are unique, prefixed and fixed', () => {
    const ids = [...WINDOW_CASES, ...WRITER_CASES, ...CALCULATION_CASES].map((k) => k.check);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every((id) => id.startsWith('workbook-write.'))).toBe(true);
  });
});

describe('fault controls', () => {
  test('every harness-only fault changes the outcome of its check', async () => {
    const results = [...(await faultControls()), ...(await calculationFaults())];
    expect(results.map((r) => r.control).sort()).toEqual([
      'calculation-commit-skipped',
      'calculation-dispose-skipped',
      'handlers-close-skipped',
      'window-close-skipped',
      'window-twice-skipped',
      'writer-abandon-skipped',
      'writer-commit-skipped',
      'writer-reopen-commit-skipped',
      'writer-snapshot-unread',
    ]);
    expect(results.filter((r) => !r.detected)).toEqual([]);
  }, 30_000);
});

describe('harness identity', () => {
  test('every module of this folder belongs to a family, and every listed file exists', () => {
    const listed = new Set([...Object.values(HARNESS_FILES).flat(), ...CALCULATION_FILES]);
    const own = readdirSync(import.meta.dir).filter(
      (n) => n.endsWith('.ts') && !n.endsWith('.test.ts') && n !== 'index.ts'
    );
    for (const name of own) expect(listed.has(`${OWN}/${name}`)).toBe(true);
    const now = currentDigests();
    expect([...now.keys()].sort() as string[]).toEqual(Object.keys(HARNESS_FILES).sort());
    expect(changedFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('writer', '0'.repeat(64));
    expect(changedFamilies(now, moved, now)).toEqual(['writer']);
  });

  test('a changed setting or test host in a copy changes only the families that hash it', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-harness-write-'));
    try {
      for (const p of new Set(Object.values(HARNESS_FILES).flat())) {
        mkdirSync(dirname(join(dir, p)), { recursive: true });
        copyFileSync(join(ROOT, p), join(dir, p));
      }
      const before = currentDigests(dir);
      expect(before).toEqual(currentDigests());
      const host = join(dir, 'packages/server/src/workbook-writer/__tests__/harness.ts');
      writeFileSync(host, `${readFileSync(host, 'utf8')}\n// changed\n`);
      const after = currentDigests(dir);
      expect(after.get('writer')).not.toBe(before.get('writer'));
      expect(after.get('window')).toBe(before.get('window'));
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('a record digest covers the harness digest', () => {
    const k = WINDOW_CASES[0]!;
    const input = (source: string) => ({ harness: 'receipt-window', source, check: k.check });
    const record = full.records.find((r) => r.check === k.check)!;
    expect(record.inputDigest).toBe(inputDigest(k.check, input(WINDOW_IDENTITY.digest)));
    expect(record.inputDigest).not.toBe(inputDigest(k.check, input('0'.repeat(64))));
  });
});
