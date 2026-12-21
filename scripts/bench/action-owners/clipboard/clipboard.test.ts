// The clipboard checks: the core checks run on every call, both hosts run their grid checks with
// `browser`, each of the seven subjects gets verified records in each required adapter and state,
// and drift, a missing observation, a faulty editor, an undetected fault and a bad probe output
// each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';
import {
  analyzedPath,
  buildInventory,
  compareCoverage,
  memoryTree,
  parseEvidence,
  PATHSPECS,
  subjectsOf,
  verify,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import {
  clipboardBook,
  clipboardChecks,
  coreChecks,
  FAULT_BODIES,
  HOSTS,
  pageChecks,
  readProbe,
} from './cases.ts';
import { runCoreChecks, type MakeEditor } from './core-cases.ts';
import { bindRows, detected, outcomeCode, runChecks, type ClipboardRow } from './index.ts';
import { CLIPBOARD_SUBJECTS, subjectDrift } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');

/** The inventory of the files on disk: the paths that the working tree lists, read directly. */
function diskInventory(): Inventory {
  const files: Record<string, string> = {};
  const walk = (dir: string) => {
    for (const name of readdirSync(dir)) {
      if (name === 'node_modules') continue;
      const path = join(dir, name);
      if (statSync(path).isDirectory()) walk(path);
      else if (analyzedPath(relative(ROOT, path)))
        files[relative(ROOT, path)] = readFileSync(path, 'utf8');
    }
  };
  for (const spec of PATHSPECS) {
    const path = join(ROOT, spec);
    if (statSync(path).isDirectory()) walk(path);
    else files[spec] = readFileSync(path, 'utf8');
  }
  return buildInventory(memoryTree('working', files));
}

let inventory: Inventory | undefined;
const head = () => (inventory ??= diskInventory());

const COPY = CLIPBOARD_SUBJECTS.find((s) => s.key === 'copy')!;
const SET_MODE = CLIPBOARD_SUBJECTS.find((s) => s.key === 'setMode')!;

/** Each check of `checks` observed its expected value. */
const passing = (checks = clipboardChecks()): ClipboardRow[] =>
  checks.map((check) => ({ check, actual: check.expected, input: clipboardBook() }));

describe('runChecks', () => {
  let full: { records: OutcomeEvidence[]; errors: string[] };
  beforeAll(async () => {
    full = await runChecks(head(), true);
  }, 300_000);

  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head(), false);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(coreChecks().length);
    expect(records.every((r) => r.adapter === 'core' && r.actual === r.expected)).toBe(true);
    const subjects = subjectsOf(head());
    for (const key of ['attach', 'setMode'] as const) {
      const s = CLIPBOARD_SUBJECTS.find((x) => x.key === key)!;
      const mine = records.filter((r) => r.subject.id === s.id);
      expect(verify(subjects.get(s.id)!, mine).state).toBe('verified');
    }
  }, 120_000);

  test('verifies every subject in each required adapter and state', () => {
    expect(full.errors).toEqual([]);
    expect(full.records).toHaveLength(clipboardChecks().length);
    expect(parseEvidence({ schema: 1, records: full.records }).ok).toBe(true);
    const subjects = subjectsOf(head());
    for (const s of CLIPBOARD_SUBJECTS) {
      const current = subjects.get(s.id)!;
      const mine = full.records.filter((r) => r.subject.id === s.id);
      expect(mine.every((r) => r.fingerprint === current.fingerprint)).toBe(true);
      expect(verify(current, mine).state).toBe('verified');
      for (const a of s.adapters)
        for (const state of s.states) {
          const pair = mine.filter((r) => r.adapter === a && r.state === state);
          expect(new Set(pair.map((r) => r.expected)).size).toBeGreaterThanOrEqual(2);
        }
    }
  });

  test('the records turn the seven changed subjects verified in the coverage comparison', () => {
    const report = compareCoverage({ head: head(), evidence: full.records, now: '2026-12-20' });
    const status = new Map(report.subjects.map((s) => [s.id, s.status]));
    for (const s of CLIPBOARD_SUBJECTS) expect(status.get(s.id)).toBe('verified');
    expect(report.findings.filter((f) => f.code === 'obsolete-evidence')).toEqual([]);
  });

  test('records hold no workbook value and no path, and every input digest differs', () => {
    const text = JSON.stringify(full.records);
    for (const word of ['12345', '"42"', ROOT, 'home']) expect(text).not.toContain(word);
    expect(new Set(full.records.map((r) => r.inputDigest)).size).toBe(full.records.length);
    expect(new Set(full.records.map((r) => r.check)).size).toBe(full.records.length);
  });
});

describe('bindRows', () => {
  test('a subject that the inventory lacks or changed gets an error and no record', () => {
    const inv = head();
    const without = { ...inv, routes: inv.routes.filter((r) => r.id !== COPY.id) };
    expect(subjectDrift(without).errors).toEqual(['clipboard: missing subject copy']);
    const lost = bindRows(without, passing(), ['core', ...HOSTS]);
    expect(lost.records.some((r) => r.subject.id === COPY.id)).toBe(false);
    expect(lost.errors).toContain('clipboard: missing subject copy');
    const changed = {
      ...inv,
      routes: inv.routes.map((r) =>
        r.id === COPY.id ? { ...r, states: ['editable' as const] } : r
      ),
    };
    const moved = bindRows(changed, passing(), ['core', ...HOSTS]);
    expect(moved.errors).toContain('clipboard: changed adapters or states copy');
    expect(moved.records.some((r) => r.subject.id === COPY.id)).toBe(false);
  });

  test('a missing observation fails its check and its subject', () => {
    const rows = passing().map((row) =>
      row.check.subject === 'copy' &&
      row.check.runtime === 'react' &&
      row.check.state === 'editable'
        ? { ...row, actual: undefined }
        : row
    );
    const { records, errors } = bindRows(head(), rows, ['core', ...HOSTS]);
    expect(errors).toContain('clipboard: missing copy react/editable');
    const missed = records.filter(
      (r) => r.subject.id === COPY.id && r.adapter === 'react' && r.state === 'editable'
    );
    expect(missed.length).toBeGreaterThan(0);
    expect(missed.every((r) => r.actual === 'missing')).toBe(true);
    const current = subjectsOf(head()).get(COPY.id)!;
    expect(
      verify(
        current,
        records.filter((r) => r.subject.id === COPY.id)
      ).state
    ).toBe('failed');
  });

  test('one outcome per state is not enough', () => {
    const rows = passing().filter(
      (row) => row.check.subject !== 'setMode' || row.check.body === 'setMode.to-view'
    );
    const { errors } = bindRows(head(), rows, ['core']);
    expect(errors).toContain('clipboard: no other outcome for setMode core/editable');
    expect(errors.filter((e) => e.includes(' react/') || e.includes(' vue/'))).toEqual([]);
  });

  test('every subject has a positive and a control check in each required pair', () => {
    for (const s of CLIPBOARD_SUBJECTS)
      for (const a of s.adapters)
        for (const state of s.states) {
          const mine = clipboardChecks().filter(
            (k) => k.subject === s.key && k.runtime === a && k.state === state
          );
          expect(mine.some((k) => k.role === 'positive')).toBe(true);
          expect(mine.some((k) => k.role === 'control')).toBe(true);
        }
    expect(SET_MODE.adapters).toEqual(['core']);
  });
});

describe('faults', () => {
  test('a fault run with no observation detects nothing', () => {
    const want = { taken: true };
    expect(detected(undefined, want)).toBe(false);
    expect(detected(null, want)).toBe(false);
    expect(detected({ taken: true }, want)).toBe(false);
    expect(detected({ taken: false }, want)).toBe(true);
    expect(outcomeCode(undefined)).toBe('missing');
  });

  test('every fault names checks of each host that exist', () => {
    for (const host of HOSTS) {
      const bodies = new Set(pageChecks(host).map((k) => k.body));
      for (const list of Object.values(FAULT_BODIES))
        for (const body of list) expect(bodies.has(body)).toBe(true);
    }
  });

  /**
   * An editor whose `name` silently does nothing (`setMode`), or whose second attach keeps the
   * first host (`attach`): a fault that the core checks must detect. The method is replaced on
   * the real instance, so the engine's own registries still find the editor.
   */
  const withFault =
    (name: 'setMode' | 'attach'): MakeEditor =>
    (options) => {
      const e: XlsxEditorInstance = createXlsxEditor(options);
      if (name === 'setMode') e.setMode = () => true;
      else {
        const attach = e.attach.bind(e);
        let attached = false;
        e.attach = (host) => {
          if (!attached) attach(host);
          attached = true;
        };
      }
      return e;
    };

  test('a silent setMode changes the outcome of each of its checks', async () => {
    const rows = await runCoreChecks(
      withFault('setMode'),
      coreChecks().filter((k) => k.subject === 'setMode')
    );
    const changed = rows
      .filter((r) => detected(r.actual, r.check.expected))
      .map((r) => r.check.body);
    expect(changed.sort()).toEqual(['setMode.round-trip-refuses-paste', 'setMode.to-view']);
  }, 120_000);

  test('an attach that keeps the first host changes the outcome of the reattach checks', async () => {
    const rows = await runCoreChecks(
      withFault('attach'),
      coreChecks().filter((k) => k.subject === 'attach')
    );
    const changed = rows
      .filter((r) => detected(r.actual, r.check.expected))
      .map((r) => r.check.body);
    expect(changed.sort()).toEqual(['attach.moves-surface', 'attach.press-reattached']);
  }, 120_000);
});

describe('readProbe', () => {
  const line = (v: unknown) => JSON.stringify(v);
  const ok = (observed: Record<string, unknown>) =>
    line({ schema: 1, host: 'react', observed, faults: { drop: {}, cancelText: {} } });

  test('reads only the fixed checks of its host', () => {
    const [first] = pageChecks('react');
    const run = readProbe('react', ok({ [first!.check]: first!.expected }));
    expect(run.errors).toEqual([]);
    expect(run.observed[first!.check]).toEqual(first!.expected);
  });

  test('rejects another shape, a failure, another host, and an unknown check', () => {
    expect(readProbe('react', 'not json').errors).toEqual([
      'clipboard: react probe output is not JSON',
    ]);
    expect(readProbe('react', line({ schema: 1, error: 'probe-failed' })).errors).toEqual([
      'clipboard: react probe failed',
    ]);
    expect(readProbe('vue', ok({})).errors).toEqual([
      'clipboard: vue probe output has another shape',
    ]);
    expect(readProbe('react', line({ schema: 2 })).errors).toEqual([
      'clipboard: react probe output has another shape',
    ]);
    const extra = readProbe('react', ok({ 'clipboard.vue.copy.editable.grid-write': {} }));
    expect(extra.errors).toEqual(['clipboard: react probe output has an unknown check']);
    expect(Object.keys(extra.observed)).toEqual([]);
    const proto = readProbe(
      'react',
      '{"schema":1,"host":"react","observed":{"__proto__":{"x":1}},"faults":{"drop":{},"cancelText":{}}}'
    );
    expect(Object.getPrototypeOf(proto.observed)).toBe(null);
    expect(Object.keys(proto.observed)).toEqual([]);
  });
});
