// Tests of the workbook read owner checks: the fixed subject list against the inventory, the
// records of `runChecks`, the fault controls, the harness identity and the redaction of evidence.
// Every input is a committed generated fixture or a workbook that the fixture builder generates;
// the server code runs in process over the supervisor owner's in-memory fake executor.
import { beforeAll, describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
  type SourceTree,
} from '../../action-inventory/index.ts';
import { siteProblems } from '../reports/index.ts';
import { inputDigest } from '../supervisor/observe.ts';
import { faultControls } from './faults.ts';
import { changedFamilies, currentDigests, HARNESS_FILES } from './harness.ts';
import { ADDED_HARNESS_FILES } from './added-harness.ts';
import { TABLE_AREA_FILES, movedTableDetected } from './table-areas-checks.ts';
import {
  FIXED_SUBJECTS,
  subjectProblems,
  ANNOTATION_FILES,
  wrongItemDetected,
  runChecks,
  type CheckResult,
} from './annotation-checks.ts';
import { UPDATE_HARNESS_FILES, loadedUpdateDigest, updateDigest } from './revision-checks.ts';
import { HOST, JOIN, SESSION } from './calculation-sites.ts';
import { SIGNAL_HARNESS_FILES, signalFaults } from './calculation-checks.ts';
import { withoutSavePath } from '../workbook-save/subjects.ts';
import { READ_CASES } from './read-checks.ts';
import { UPLOAD_CASES } from './upload-checks.ts';
import { buildXlsx } from '../../../fixtures/builder.ts';
import { itemsWorkbook } from '../../../fixtures/items-catalog.ts';
import {
  ITEMS_PATH,
  SOURCE_CASES,
  SOURCE_IDENTITY,
  pageItemCache,
  pageItems,
} from './source-checks.ts';
import { routeCounts } from './package-route.ts';
import {
  ACCESS_RELEASE,
  OPEN_CAPTURE,
  OPEN_CHECK,
  OPEN_FACTORY,
  OPEN_LISTEN,
  HOST_GATE,
  OWNER_FORGOTTEN,
  PAGE_ITEM_VALUE,
  PAGE_STRINGS,
  PAGE_VALUE,
  REPORT_BOOK,
  REPORT_STRINGS,
  SHEET_INDEX,
  SUBMIT_VIEW,
  UPLOAD_GUARD,
  UPLOAD_NEXT,
  UPLOAD_RETURN,
} from './subjects.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const SNAPSHOT = 'packages/server/src/workbook-source/snapshot.ts';
const SHEET_INDEX_CALL = '? sheetIndex(part) : null;';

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
    // The abort listeners of a supervised save belong to the workbook save owner.
    expect(subjectProblems(withoutSavePath(head))).toEqual([]);
    expect(subjectProblems(head).length).toBeGreaterThan(0);
  });

  test('only the two checked server callers can reach the report preview on their paths', () => {
    expect(siteProblems(head)).toEqual([]);
    for (const id of [REPORT_BOOK, REPORT_STRINGS]) {
      const site = head.consumers.find((c) => c.id === id)!;
      const changed = head.consumers.map((c) => (c.id === id ? { ...c, via: c.via.slice(1) } : c));
      expect(siteProblems({ ...head, consumers: changed })).toContain(
        'reports: the workbook read reaches the report preview another way'
      );
      const added = [...head.consumers, { ...site, id: `${id}2` }];
      expect(siteProblems({ ...head, consumers: added })).toContain(
        'reports: a report preview site has no check'
      );
    }
  });

  test('a removed read site and a changed read site each fail the list or the binding', () => {
    const index = FIXED_SUBJECTS.findIndex((s) => s.id === SHEET_INDEX);
    const removed = editedInventory(SNAPSHOT, (t) => {
      expect(t.includes(SHEET_INDEX_CALL)).toBe(true);
      return t.replace(SHEET_INDEX_CALL, '? null : null;');
    });
    expect(subjectProblems(removed)).toContainEqual({ code: 'missing', index });
    const changed = editedInventory(SNAPSHOT, (t) =>
      t.replace(SHEET_INDEX_CALL, `${SHEET_INDEX_CALL.slice(0, -1)} ?? null;`)
    );
    const before = subjectsOf(head).get(SHEET_INDEX)!.fingerprint;
    expect(subjectsOf(changed).get(SHEET_INDEX)?.fingerprint).not.toBe(before);
  });
});

describe('records', () => {
  test('without noncore adapters the owner runs nothing and reports only list problems', () => {
    expect(core.records).toEqual([]);
    expect(core.errors).toEqual([]);
  });

  test('every record verifies, binds to its head fingerprint and parses', () => {
    const subjects = subjectsOf(head);
    expect(full.records.length).toBeGreaterThan(0);
    for (const r of full.records) {
      expect([r.check, r.actual]).toEqual([r.check, r.expected]);
      expect(r.fingerprint).toBe(subjects.get(r.subject.id)!.fingerprint);
    }
    expect(parseEvidence({ schema: 1, records: full.records }).ok).toBe(true);
  });

  test('every subject has every required state and a control, and the run has no error', () => {
    for (const s of FIXED_SUBJECTS) {
      const mine = full.records.filter((r) => r.subject.id === s.id);
      for (const state of s.states) expect(mine.some((r) => r.state === state)).toBe(true);
    }
    expect(full.errors).toEqual([]);
  });

  test('each listener site has its own records in each state', () => {
    for (const id of [SUBMIT_VIEW, OPEN_LISTEN, UPLOAD_GUARD]) {
      const states = full.records.filter((r) => r.subject.id === id).map((r) => r.state);
      expect([...new Set(states)].sort()).toEqual(['active', 'disposed', 'inactive', 'reopened']);
    }
  });

  test('each calculation cancellation site has all four states and rejects a missing stop', async () => {
    for (const id of [SESSION, HOST, JOIN]) {
      const mine = full.records.filter((r) => r.subject.id === id);
      expect(mine.map((r) => r.state)).toEqual([
        'active',
        'active',
        'inactive',
        'reopened',
        'disposed',
        'inactive',
      ]);
      expect(mine.every((r) => r.actual === r.expected)).toBe(true);
    }
    expect(await signalFaults()).toEqual([
      { control: 'skip-calculation-close', detected: true },
      { control: 'skip-calculation-abort', detected: true },
    ]);
  });

  test('each reflective call site has a positive and a control with another outcome', () => {
    for (const id of [
      HOST_GATE,
      OWNER_FORGOTTEN,
      OPEN_FACTORY,
      ACCESS_RELEASE,
      UPLOAD_NEXT,
      UPLOAD_RETURN,
    ]) {
      const mine = full.records.filter((r) => r.subject.id === id);
      expect(mine.map((r) => r.subject.kind)).toEqual(mine.map(() => 'dynamic'));
      expect(new Set(mine.map((r) => r.expected)).size).toBeGreaterThan(1);
    }
  });

  test('a close before and after the restore launch differ only by the worker and the close', () => {
    const facets = (check: string) =>
      new Map(
        full.records
          .find((r) => r.check === check)!
          .actual.split('.')
          .map((f) => [f.slice(0, f.lastIndexOf('-')), f.slice(f.lastIndexOf('-') + 1)])
      );
    const early = facets('workbook-read.activate.active.close-restoring');
    const late = facets('workbook-read.activate.active.close-launched');
    expect([early.get('starts'), early.get('closes')]).toEqual(['1', '1']);
    expect([late.get('starts'), late.get('closes')]).toEqual(['2', '0']);
    for (const key of ['read', 'opens', 'abort', 'views', 'clean'])
      expect(early.get(key)).toBe(late.get(key));
  });

  test('a host gate stops the worker or the view that runs without it', () => {
    const actual = (check: string) => full.records.find((r) => r.check === check)!.actual;
    const g = 'workbook-read.host-gate.active';
    expect(actual(`${g}.open-revoked`)).toContain('.starts-1.');
    expect(actual(`${g}.open-no-gate`)).toContain('.starts-2.');
    expect(actual(`${g}.view-revoked`)).toContain('.views-0.');
    expect(actual(`${g}.view-no-gate`)).toContain('.views-1.');
  });

  test('the open counts run end to end, for a new open and a recovery, and in the reader', () => {
    for (const id of [OPEN_CHECK, OPEN_CAPTURE]) {
      const checks = full.records.filter((r) => r.subject.id === id).map((r) => r.check);
      expect(checks).toContain('workbook-read.open-counts.active.new');
      expect(checks).toContain('workbook-read.open-counts.active.recover');
      expect(checks).toContain('workbook-read.open-counts.active.not-a-package');
      expect(checks).toContain('workbook-read.source.open.counts');
    }
  });

  test('the three value reads of a page each have a page check and a refused page', () => {
    for (const id of [PAGE_STRINGS, PAGE_ITEM_VALUE, PAGE_VALUE]) {
      const checks = full.records.filter((r) => r.subject.id === id).map((r) => r.check);
      expect(checks).toContain('workbook-read.source.page.items');
      expect(checks).toContain('workbook-read.source.page.too-large');
    }
  });

  test('input digests and expected outcomes are stable between runs', async () => {
    const again = await runChecks(head, true);
    const key = (r: (typeof full.records)[number]) =>
      `${r.subject.id}|${r.check}|${r.inputDigest}|${r.expected}|${r.actual}`;
    expect(again.records.map(key)).toEqual(full.records.map(key));
  });

  test('records and errors hold no path of the run', () => {
    const text = JSON.stringify([full.records, full.errors]);
    expect(text.includes(tmpdir())).toBe(false);
    expect(text.includes(ROOT)).toBe(false);
    expect(text.includes('items-manual')).toBe(false);
  });

  test('check IDs are unique per subject, prefixed and fixed', () => {
    const ids = [SOURCE_CASES, READ_CASES, UPLOAD_CASES].flatMap((cases) =>
      cases.map((k) => k.check)
    );
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.every((id) => id.startsWith('workbook-read.'))).toBe(true);
    const keys = full.records.map((r) => `${r.subject.id}|${r.check}`);
    expect(new Set(keys).size).toBe(keys.length);
  });
});

describe('fault controls', () => {
  test('a table that a session edit moved cannot keep the rows of the file', () => {
    expect(movedTableDetected()).toBe(true);
  });

  test('the same base text cannot conceal a different shared reading', () => {
    expect(wrongItemDetected()).toBe(true);
  });
  test('every harness-only fault changes the outcome of its check', async () => {
    const results = await faultControls();
    expect(results.map((r) => r.control).sort()).toEqual([
      'cell-source-changed-result',
      'markup-removed',
      'open-gate-dropped',
      'open-signal-deaf',
      'owner-answer-dropped',
      'page-changed-result',
      'proof-wrong-value',
      'release-check-dropped',
      'route-extra-element',
      'setup-signal-deaf',
      'upload-signal-deaf',
      'view-drops-cancel',
      'view-gate-dropped',
    ]);
    expect(results.filter((r) => !r.detected)).toEqual([]);
  }, 30_000);
});

describe('count route', () => {
  test('the route refuses bytes that are no package, and counts a package that reads', () => {
    expect(routeCounts(new Uint8Array(64))).toBeNull();
    const route = routeCounts(new Uint8Array(readFileSync(join(ROOT, ITEMS_PATH))));
    expect(route).not.toBeNull();
    expect(route!.entries).toBeGreaterThan(0);
    expect(route!.expandedBytes).toBeGreaterThan(0);
  });
});

describe('the page matches the stored values and formula positions', () => {
  const workbook = itemsWorkbook();
  const sheet = workbook.sheets[0]!;
  const bytes = (rows: string) => buildXlsx({ ...workbook, sheets: [{ ...sheet, rows }] });

  test('the original page and both reads of its strings match', () => {
    expect(pageItems(bytes(sheet.rows))).toContain('values-yes');
    expect(pageItemCache(bytes(sheet.rows))).toContain('same-yes');
  });

  // x:c/@t (CT_Cell, ST_CellType) and x:f (CT_CellFormula) are independent of
  // the displayed x:v (ECMA-376 Part 1, 18.3.1.4, 18.18.11, 18.3.1.40, 18.3.1.96).
  for (const [label, rows] of [
    ['numeric total stored as text', sheet.rows.replace('<c r="D4">', '<c r="D4" t="str">')],
    [
      'formula moved with both caches intact',
      sheet.rows.replace('<f>B2*C2</f>', '').replace('<c r="C2">', '<c r="C2"><f>2+3</f>'),
    ],
  ] as const) {
    test(label, () => {
      expect(rows).not.toBe(sheet.rows);
      const changed = bytes(rows);
      expect(pageItems(changed)).toContain('cells-13.values-no.formulas-3');
      expect(pageItemCache(changed)).toContain('same-no');
    });
  }
});

describe('harness identity', () => {
  test('every module of this folder belongs to a family, and every listed file exists', () => {
    const listed = new Set([
      ...Object.values(HARNESS_FILES).flat(),
      ...Object.values(ADDED_HARNESS_FILES).flat(),
      ...UPDATE_HARNESS_FILES,
      ...SIGNAL_HARNESS_FILES,
      ...TABLE_AREA_FILES,
      ...ANNOTATION_FILES,
    ]);
    const own = readdirSync(import.meta.dir).filter(
      (n) => n.endsWith('.ts') && !n.endsWith('.test.ts') && n !== 'index.ts'
    );
    for (const name of own)
      expect(listed.has(`scripts/bench/action-owners/workbook-read/${name}`)).toBe(true);
    expect(loadedUpdateDigest).toMatch(/^[a-f0-9]{64}$/);
    expect(updateDigest()).toEqual(loadedUpdateDigest);
    const now = currentDigests();
    expect([...now.keys()].sort() as string[]).toEqual(Object.keys(HARNESS_FILES).sort());
    expect(changedFamilies(now, now, now)).toEqual([]);
    const moved = new Map(now);
    moved.set('read', '0'.repeat(64));
    expect(changedFamilies(now, moved, now)).toEqual(['read']);
  });

  test('a record digest covers the harness digest and the fixture bytes', () => {
    const k = SOURCE_CASES.find((c) => c.check === 'workbook-read.source.page.items')!;
    const bytes = new Uint8Array(readFileSync(join(ROOT, ITEMS_PATH)));
    const input = (source: string, fixture: Uint8Array) => ({
      harness: 'workbook-source-direct',
      source,
      fixture,
      check: k.check,
    });
    const record = full.records.find((r) => r.check === k.check)!;
    expect(record.inputDigest).toBe(inputDigest(k.check, input(SOURCE_IDENTITY.digest, bytes)));
    expect(record.inputDigest).not.toBe(inputDigest(k.check, input('0'.repeat(64), bytes)));
    const changed = bytes.slice();
    changed[changed.length - 1] ^= 1;
    expect(record.inputDigest).not.toBe(
      inputDigest(k.check, input(SOURCE_IDENTITY.digest, changed))
    );
  });
});
