// Tests of the isolation owner checks: the fixed table, the ordinal binding, the drift checks,
// the evidence mapping, harness-only fault controls, and one full executed run against the
// working inventory.

import { beforeAll, describe, expect, test } from 'bun:test';
import { cpSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import {
  buildInventory,
  compareCoverage,
  workingTree,
  subjectsOf,
  type Inventory,
} from '../../action-inventory/index.ts';
import { decodeRecords } from './harness/isolation.ts';
import {
  LINK_KEYS,
  leakyLink,
  observeActive,
  observeDisposed,
  observeInactive,
} from './harness/transport.ts';
import {
  boundRun,
  runChecks,
  runHarness,
  selectedChecks,
  subjectProblems,
  toEvidence,
} from './index.ts';
import { eventsOf, ordinalProblems } from './ordinals.ts';
import { CHECKS, LISTENERS, ROUTES, SITES, statesOf } from './sites.ts';
import { BIND_DIRS, HARNESS_DIRS, readScope, type ScopeSource } from './source.ts';

const ROOT = join(import.meta.dir, '../../../..');
const OUTCOME = /^[a-z0-9][a-z0-9.\-]{0,63}$/;
const read = (path: string): string | undefined => {
  try {
    return readFileSync(join(ROOT, path), 'utf8');
  } catch {
    return undefined;
  }
};

let head: Inventory;
beforeAll(() => {
  head = buildInventory(workingTree(ROOT));
});

describe('the fixed table', () => {
  test('has unique, prefixed check IDs and valid expected codes', () => {
    const ids = CHECKS.map((c) => c.check);
    expect(new Set(ids).size).toBe(ids.length);
    for (const c of CHECKS) {
      expect(c.check.startsWith('isolation.')).toBe(true);
      expect(OUTCOME.test(c.expected)).toBe(true);
      expect(SITES.some((s) => s.id === c.subject)).toBe(true);
    }
  });

  test('has a positive check for every required state and a second outcome per site', () => {
    for (const site of SITES) {
      const mine = CHECKS.filter((c) => c.subject === site.id);
      for (const state of statesOf(site))
        expect(mine.some((c) => c.state === state && c.role === 'positive')).toBe(true);
      expect(new Set(mine.map((c) => c.expected)).size).toBeGreaterThan(1);
    }
  });
});

describe('the ordinal binding', () => {
  test('every listed listener registers its listed event', () => {
    expect(ordinalProblems(SITES, read)).toEqual([]);
  });

  test('a reordered listener fails', () => {
    const file = LISTENERS.linkData.listener?.file ?? '';
    const text = read(file) ?? '';
    const swapped = text
      .replace("readable.on('data', onData);", '@@')
      .replace("readable.on('end', onEnd);", "readable.on('data', onData);")
      .replace('@@', "readable.on('end', onEnd);");
    expect(swapped).not.toBe(text);
    expect(eventsOf(swapped, 'nodeStreamLink', 'on')?.slice(0, 2)).toEqual(['end', 'data']);
    const problems = ordinalProblems(SITES, (p) => (p === file ? swapped : read(p)));
    expect(problems).toContain('isolation.event-moved ' + LISTENERS.linkData.id);
    expect(ordinalProblems(SITES, (p) => (p === file ? 'export {}' : read(p)))).toContain(
      'isolation.unit-missing ' + LISTENERS.linkData.id
    );
  });
});

describe('the drift checks', () => {
  test('the working inventory matches the fixed list', () => {
    expect(subjectProblems(head)).toEqual([]);
  });

  test('an unlisted, a missing or a changed subject fails without a path', () => {
    const extra = {
      ...head,
      consumers: [
        ...head.consumers,
        {
          ...head.consumers.find((c) => c.id === LISTENERS.linkData.id)!,
          id: 'consumer:packages/server/src/transport/link.ts#nodeStreamLink:editor.on:7',
        },
      ],
    };
    const missing = {
      ...head,
      consumers: head.consumers.filter((c) => c.id !== LISTENERS.gateEnd.id),
    };
    const changed = {
      ...head,
      consumers: head.consumers.map((c) =>
        c.id === LISTENERS.hostDrain.id ? { ...c, adapters: ['core' as const] } : c
      ),
    };
    const problems = [
      ...subjectProblems(extra),
      ...subjectProblems(missing),
      ...subjectProblems(changed),
    ];
    expect(problems.some((p) => p.startsWith('isolation.unlisted-subject d:'))).toBe(true);
    expect(problems).toContain('isolation.subject-missing gateEnd');
    expect(problems).toContain('isolation.subject-shape hostDrain');
    for (const p of problems) expect(p.includes('/')).toBe(false);
  });
});

describe('the evidence mapping', () => {
  const specs = selectedChecks(['core']);
  const digest = 'a'.repeat(64);
  const rows = specs.map((c) => ({ check: c.check, actual: c.expected, input: digest }));

  test('maps verified rows to records of the current fingerprint', () => {
    const r = toEvidence(head, specs, rows, 'b'.repeat(64));
    expect(r.errors).toEqual([]);
    expect(r.records).toHaveLength(specs.length);
    for (const rec of r.records) expect(rec.adapter).toBe('core');
  });

  test('names missing, failed, invalid, duplicate and unexpected rows', () => {
    const bad = [
      { ...rows[0]!, actual: 'other' },
      { ...rows[1]!, actual: 'Not A Code' },
      rows[2]!,
      rows[2]!,
      { check: 'isolation.unknown.active', actual: 'x', input: digest },
    ];
    const r = toEvidence(head, specs, bad, 'b'.repeat(64));
    expect(r.errors).toContain(`isolation.check-failed ${rows[0]!.check}`);
    expect(r.errors).toContain(`isolation.check-failed ${rows[1]!.check}`);
    expect(r.errors).toContain(`isolation.duplicate-check ${rows[2]!.check}`);
    expect(r.errors).toContain('isolation.unexpected-check');
    expect(r.errors).toContain(`isolation.check-missing ${rows[3]!.check}`);
    expect(r.records.find((x) => x.check === rows[1]!.check)?.actual).toBe('invalid-outcome');
  });
});

describe('the source binding', () => {
  const LINK = 'packages/server/src/transport/link.ts';

  test('the harness digest enters every input digest', () => {
    const specs = selectedChecks(['core']);
    const rows = specs.map((c) => ({ check: c.check, actual: c.expected, input: 'a'.repeat(64) }));
    const a = toEvidence(head, specs, rows, 'b'.repeat(64)).records;
    const b = toEvidence(head, specs, rows, 'c'.repeat(64)).records;
    expect(a).toHaveLength(specs.length);
    a.forEach((r, i) => expect(r.inputDigest).not.toBe(b[i]!.inputDigest));
  });

  test('a head whose owned text differs from the disk runs nothing', async () => {
    const working = workingTree(ROOT);
    const changed = working.read(LINK)!.replace('writable.destroy();', 'void 0;');
    expect(changed).not.toBe(working.read(LINK));
    const changedHead = buildInventory({
      ...working,
      read: (p: string) => (p === LINK ? changed : working.read(p)),
    });
    const id = ROUTES.streamLinkDestroy.id;
    expect(subjectsOf(changedHead).get(id)?.fingerprint).not.toBe(
      subjectsOf(head).get(id)?.fingerprint
    );
    let ran = false;
    const r = await boundRun(changedHead, false, ROOT, async () => {
      ran = true;
      return { rows: [], errors: [] };
    });
    expect(ran).toBe(false);
    expect(r.records).toEqual([]);
    expect(r.errors).toContain('isolation.source-drift streamLinkDestroy');
  });

  test('a change of an owned or harness file during the run refuses every record', async () => {
    const root = mkdtempSync(join(tmpdir(), 'isolation-bind-'));
    try {
      for (const dir of [...BIND_DIRS, ...HARNESS_DIRS]) {
        mkdirSync(dirname(join(root, dir)), { recursive: true });
        cpSync(join(ROOT, dir), join(root, dir), { recursive: true });
      }
      const specs = selectedChecks(['core']);
      const rows = specs.map((c) => ({
        check: c.check,
        actual: c.expected,
        input: 'a'.repeat(64),
      }));
      for (const path of [LINK, `${HARNESS_DIRS[0]}/host.ts`]) {
        const original = readFileSync(join(root, path), 'utf8');
        const r = await boundRun(head, false, root, async () => {
          writeFileSync(join(root, path), `${original}\n// changed\n`);
          return { rows, errors: [] };
        });
        writeFileSync(join(root, path), original);
        expect(r).toEqual({ records: [], errors: ['isolation.source-changed'] });
      }
      // The same runner without a change binds every row.
      const ok = await boundRun(head, false, root, async () => ({ rows, errors: [] }));
      expect(ok.errors).toEqual([]);
      expect(ok.records).toHaveLength(specs.length);
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  test('the bundle loads owned and harness files from the snapshots only', async () => {
    const source = readScope(ROOT);
    const harness = readScope(ROOT, HARNESS_DIRS);
    const drop = (s: ScopeSource, path: string): ScopeSource => {
      const files = { ...s.files };
      delete files[path];
      return { files, digest: s.digest };
    };
    const missing = await runHarness([], drop(source, LINK), harness);
    expect(missing.errors).toEqual(['isolation.harness-build']);
    // A snapshot that differs from the disk decides what runs: here the end line is wrong.
    const main = `${HARNESS_DIRS[0]}/main.ts`;
    const edited: ScopeSource = {
      files: {
        ...harness.files,
        [main]: harness.files[main]!.replace('{ end: sink.rows.length }', '{ end: -1 }'),
      },
      digest: harness.digest,
    };
    expect(edited.files[main]).not.toBe(harness.files[main]);
    expect((await runHarness([], source, edited)).errors).toEqual(['isolation.harness-incomplete']);
    expect((await runHarness([], source, harness)).errors).toEqual([]);
  }, 60_000);
});

describe('harness-only fault controls', () => {
  test('a link that keeps its listeners fails the inactive and disposed observations', async () => {
    for (const key of LINK_KEYS) {
      const want = (state: string) =>
        CHECKS.find((c) => c.check === `isolation.stream-link.${key}.${state}`)!.expected;
      expect(await observeInactive(key, leakyLink)).not.toBe(want('inactive'));
      expect(await observeDisposed(key, leakyLink)).not.toBe(want('disposed'));
      expect(await observeActive(key)).toBe(want('active'));
    }
  });

  test('the gate record reader refuses a cut record', () => {
    expect(decodeRecords(Uint8Array.of(1, 0, 0, 0, 2, 0x50))).toBeNull();
    expect(decodeRecords(Uint8Array.of(1, 0, 0, 0, 2, 0x50, 0x33))).toEqual([
      { tag: 1, text: 'P3' },
    ]);
  });
});

describe('an executed run', () => {
  test(
    'verifies every owned subject, and runs only the core group without a browser',
    async () => {
      const full = await runChecks(head, true);
      expect(full.errors).toEqual([]);
      expect(full.records).toHaveLength(CHECKS.length);
      for (const r of full.records) {
        expect(r.actual).toBe(r.expected);
        for (const v of [r.check, r.inputDigest, r.expected, r.actual])
          expect(v).not.toContain('/');
      }
      const report = compareCoverage({ head, evidence: full.records, now: '2026-12-19' });
      for (const site of SITES)
        expect(report.subjects.find((s) => s.id === site.id)?.status).toBe('verified');

      const core = await runChecks(head, false);
      expect(core.errors).toEqual([]);
      expect(core.records).toHaveLength(selectedChecks(['core']).length);
      for (const r of core.records) expect(r.adapter).toBe('core');
    },
    { timeout: 120_000 }
  );
});
