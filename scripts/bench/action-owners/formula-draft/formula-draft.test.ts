// The formula draft checks: the core checks and both hosts run, each subject gets verified records
// for each of its adapters and states, and drift, a missing observation, a fault that changes
// nothing, and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  compareCoverage,
  subjectsOf,
  verify,
  type Inventory,
} from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { allChecks, coreChecks, FAULTS, hostChecks } from './cases.ts';
import { CUTS, patchedFiles, patchSource } from './cuts.ts';
import { readProbe } from './host-run.ts';
import { bindRows, runChecks, type DraftRow } from './index.ts';
import { DRAFT_SUBJECTS, subjectDrift, subjectOf } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let head: Inventory;
beforeAll(() => {
  head = diskInventory(ROOT);
}, 60_000);

/** Rows that observe what each check expects, with each fault detected. */
const passing = (): DraftRow[] =>
  allChecks().map((check) => ({
    check,
    actual: check.expected,
    faults: Object.fromEntries(check.faults.map((f) => [f, 'changed'])),
  }));
const bind = (rows: DraftRow[], inv = head) => bindRows(inv, rows, 'input');
/** The handler that holds the key binding `id`. */
const siteOf = (id: string) =>
  id.slice('dynamic:'.length).replace(/(?:@typed)?:unresolved-.*$/, '');

describe('runChecks', () => {
  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(records.map((r) => r.check)).toEqual(coreChecks().map((k) => k.check));
  }, 120_000);

  test('verifies each subject for each of its adapters and states', async () => {
    const { records, errors } = await runChecks(head, true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(allChecks().length);
    expect(new Set(records.map((r) => r.inputDigest)).size).toBe(records.length);
    const subjects = subjectsOf(head);
    const report = compareCoverage({ head, evidence: records, now: '2026-12-23' });
    for (const s of DRAFT_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id);
      expect(verify(subjects.get(s.id)!, mine)).toMatchObject({ state: 'verified', missing: [] });
      expect(report.subjects.find((r) => r.id === s.id)?.status).toBe('verified');
    }
    expect(JSON.stringify(records)).not.toContain(ROOT);
  }, 600_000);
});

describe('the checks', () => {
  test('each has its own name, a required state and a fault', () => {
    const checks = allChecks();
    expect(new Set(checks.map((k) => k.check)).size).toBe(checks.length);
    for (const k of checks) {
      const s = subjectOf(k.subject);
      expect([k.check, s?.runtimes.includes(k.runtime), s?.states.includes(k.state)]).toEqual([
        k.check,
        true,
        true,
      ]);
      expect([k.check, k.faults.length > 0]).toEqual([k.check, true]);
    }
    expect([...new Set(checks.flatMap((k) => k.faults))].sort()).toEqual([...FAULTS].sort());
  });

  test('each key guard has the listener, the input and a cut of its own call as faults', () => {
    const pinned = DRAFT_SUBJECTS.filter((s) => s.source !== undefined).map((s) => s.key);
    // The dismissal names its key, so it has a cut and no pinned source (the next test).
    const { 'escape-list-dismiss': _, ...guards } = CUTS;
    expect(Object.keys(guards).sort()).toEqual([...pinned].sort());
    for (const [key, cuts] of Object.entries(guards)) {
      const own = allChecks().filter((k) => k.subject === key);
      for (const k of own) expect([k.check, k.faults]).toEqual([k.check, ['deaf', 'swap', 'cut']]);
      expect([key, new Set(own.map((k) => k.cut))]).toEqual([key, new Set(cuts)]);
    }
    for (const k of allChecks())
      expect([k.check, k.faults.includes('cut')]).toEqual([k.check, k.cut !== undefined]);
  });

  // The same handler takes the key and reads the draft again, so a dead listener shows too little.
  test('each dismissal of an open list has a cut of its own call', () => {
    for (const host of ['react', 'vue'] as const) {
      const own = hostChecks(host).filter((k) => k.subject === 'escape-list-dismiss');
      const id = `formula-draft.${host}.escape-list-dismiss`;
      expect(own.map((k) => [k.check, k.faults, k.cut])).toEqual([
        [`${id}.editable.bar`, ['deaf', 'swap', 'cut'], 'dismiss'],
        // A read-only field has no list, so there is no call to cut.
        [`${id}.read-only.bar`, ['swap'], undefined],
        [`${id}.editable.other-sheet`, ['deaf', 'swap', 'cut'], 'dismiss'],
      ]);
    }
  });

  test('each of the bindings of the two handlers has its own checks', () => {
    const names = (key: string) =>
      hostChecks('vue')
        .filter((k) => k.subject === key)
        .map((k) => k.check.split('.').pop());
    const site = (key: string) => subjectOf(key)!.id.split('#').slice(1).join('#');
    expect([site('shown-pick'), names('shown-pick')]).toEqual([
      'FormulaDraft.#key:unresolved-key-binding:1',
      ['enter-commits', 'f4-changes'],
    ]);
    expect([site('list-caret'), names('list-caret')]).toEqual([
      'FormulaDraft.#key:unresolved-key-binding:2',
      ['arrow-left', 'refused-left'],
    ]);
    expect([site('draft-guards'), names('draft-guards')]).toEqual([
      'FormulaDraft.#key:unresolved-key-binding:3',
      [
        'undo-stop',
        'undo-pick',
        'cell-pick',
        'refused-up',
        'f1-help',
        'f4-reference',
        'other-sheet',
        'f4-unseen',
        'stop-repeats',
        'range-tab',
      ],
    ]);
    expect([site('formula-keys'), names('formula-keys')]).toEqual([
      'FormulaDraft.#formulaKey@typed:unresolved-key-binding:1',
      ['choose', 'switch', 'visit'],
    ]);
    expect([site('escape-guards'), names('escape-guards')]).toEqual([
      'FormulaDraft.#escapePick:unresolved-key-binding:1',
      ['released', 'stop-repeats', 'dismiss-formula'],
    ]);
    expect([site('cell-arrow'), names('cell-arrow')]).toEqual([
      'CellEditor.#onKey:unresolved-key-binding:2',
      ['arrow-commits'],
    ]);
    expect([site('offer-fix'), names('offer-fix')]).toEqual([
      'ClosingOffer.#key:unresolved-key-binding:1',
      ['two-marks', 'one-mark'],
    ]);
    expect([site('offer-stop'), names('offer-stop')]).toEqual([
      'ClosingOffer.listen@typed:unresolved-key-binding:1',
      ['no-commit', 'no-cancel-bar', 'no-cancel-cell'],
    ]);
    expect([site('offer-key'), names('offer-key')]).toEqual([
      'ClosingOffer.listen@typed:unresolved-key-binding:2',
      ['composing-bar', 'composing-cell'],
    ]);
  });

  test('both hosts run the same checks of the shared routes', () => {
    const names = (host: 'react' | 'vue') =>
      hostChecks(host)
        .filter((k) => subjectOf(k.subject)?.runtimes.length === 2)
        .map((k) => [k.check.replace(`.${host}.`, '.'), k.expected]);
    expect(names('react')).toEqual(names('vue'));
  });

  test('an editable field and a read-only one have different answers', () => {
    // A stored formula shows its marks in both modes, so that hover has one answer.
    for (const s of DRAFT_SUBJECTS.filter(
      (one) => one.states.includes('read-only') && one.key !== 'text-hover'
    )) {
      const answers = (state: string) =>
        hostChecks('vue')
          .filter((k) => k.subject === s.key && k.state === state)
          .map((k) => JSON.stringify(k.expected));
      const readOnly = answers('read-only');
      expect([s.key, readOnly.length > 0]).toEqual([s.key, true]);
      expect(answers('editable').filter((a) => readOnly.includes(a))).toEqual([]);
    }
  });
});

describe('bindRows', () => {
  const id = 'formula-draft.vue.press.editable.stored';

  test('a missing or another observation fails, and its record shows it', () => {
    const rows = passing().map((r) => (r.check.check === id ? { ...r, actual: undefined } : r));
    const bound = bind(rows);
    expect(bound.errors).toEqual(['formula-draft: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    const other = passing().map((r) => (r.check.check === id ? { ...r, actual: {} } : r));
    expect(bind(other).errors).toEqual(['formula-draft: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    for (const faults of [{}, { deaf: passing().find((r) => r.check.check === id)!.actual }]) {
      const rows = passing().map((r) => (r.check.check === id ? { ...r, faults } : r));
      expect(bind(rows).errors).toEqual(['formula-draft: undetected deaf ' + id]);
    }
  });

  test('a cut that leaves the answer, or did not run, fails', () => {
    for (const k of allChecks().filter((one) => one.cut)) {
      const others = { deaf: 'changed', swap: 'changed' };
      for (const faults of [others, { ...others, cut: k.expected }]) {
        const rows = passing().map((r) => (r.check.check === k.check ? { ...r, faults } : r));
        expect(bind(rows).errors).toEqual(['formula-draft: undetected cut ' + k.check]);
      }
    }
  });

  test('a subject that drifted gets no record', () => {
    const gone = subjectOf('press')!.id;
    const drifted = { ...head, routes: head.routes.filter((r) => r.id !== gone) };
    expect(subjectDrift(drifted).errors).toEqual(['formula-draft: missing subject press']);
    const bound = bind(passing(), drifted);
    expect(bound.records.some((r) => r.subject.id === gone)).toBe(false);
    expect(bound.errors).toEqual(['formula-draft: missing subject press']);
    const changed = {
      ...head,
      routes: head.routes.map((r) => (r.id === gone ? { ...r, adapters: ['react' as const] } : r)),
    };
    expect(subjectDrift(changed).errors).toEqual([
      'formula-draft: changed kind, adapters or states press',
    ]);
  });

  // An ordinal names a position, so another binding of the same handler can take the ID.
  test('a key guard whose ID names another binding gets no record', () => {
    const pinned = DRAFT_SUBJECTS.filter((s) => s.source !== undefined);
    expect(pinned.map((s) => s.key)).toEqual([
      'shown-pick',
      'list-caret',
      'cell-show',
      'cell-arrow',
      'cell-guards',
      'draft-guards',
      'escape-guards',
      'formula-keys',
      'offer-fix',
      'offer-stop',
      'offer-key',
    ]);
    for (const s of pinned) {
      // The key handler of the offer has one such binding, so its other one is in the listener.
      const site =
        s.key === 'formula-keys' || s.key === 'escape-guards'
          ? siteOf(subjectOf('draft-guards')!.id)
          : s.key === 'offer-fix'
            ? siteOf(subjectOf('offer-key')!.id)
            : siteOf(s.id);
      const other = head.dynamic.find((d) => d.id !== s.id && d.site === site)!;
      const moved = {
        ...head,
        dynamic: head.dynamic.map((d) =>
          d.id === s.id ? { ...d, fingerprint: other.fingerprint } : d
        ),
      };
      const bound = bind(passing(), moved);
      expect(bound.errors).toEqual(['formula-draft: changed source ' + s.key]);
      expect(bound.records.some((r) => r.subject.id === s.id)).toBe(false);
      const gone = { ...head, dynamic: head.dynamic.filter((d) => d.id !== s.id) };
      expect(bind(passing(), gone).errors).toEqual(['formula-draft: missing subject ' + s.key]);
    }
  });

  test('a read of the stored cells that the pick lost, or shares, gets no record', () => {
    for (const key of [
      'edge-facts',
      'edge-index',
      'range-lines',
      'range-index',
      'column-lines',
      'column-index',
    ]) {
      const { id } = subjectOf(key)!;
      const gone = { ...head, consumers: head.consumers.filter((c) => c.id !== id) };
      const bound = bind(passing(), gone);
      expect(bound.errors).toEqual(['formula-draft: missing subject ' + key]);
      expect(bound.records.some((r) => r.subject.id === id)).toBe(false);
      const states = ['active', 'inactive'] as const;
      const more = {
        ...head,
        consumers: head.consumers.map((c) => (c.id === id ? { ...c, states } : c)),
      };
      expect(bind(passing(), more).errors).toEqual([
        'formula-draft: changed kind, adapters or states ' + key,
      ]);
    }
  });
});

describe('the cuts', () => {
  const textOf = (file: string) => readFileSync(join(ROOT, file), 'utf8');

  test('each cut is in one source, and no cut is in more', () => {
    const texts = patchedFiles().map((file) => patchSource(file, textOf(file)));
    const found = texts.flatMap((t) => [...t.matchAll(/\bcut\('(\w+)'\)/g)].map((m) => m[1]!));
    expect(found.sort()).toEqual(Object.values(CUTS).flat().sort());
  });

  test('a changed source has no cut', () => {
    for (const file of patchedFiles()) {
      expect(() => patchSource(file, '')).toThrow('does not match the source');
      expect(() => patchSource(file, textOf(file).repeat(2))).toThrow('does not match the source');
    }
    expect(() => patchSource('other.ts', '')).toThrow('no cut for the source');
  });
});

describe('readProbe', () => {
  const checks = hostChecks('vue');
  const observed = Object.fromEntries(checks.map((k) => [k.check, k.expected]));
  const faults = Object.fromEntries(
    checks.map((k) => [k.check, Object.fromEntries(k.faults.map((f) => [f, 'changed']))])
  );
  const line = (v: object) =>
    JSON.stringify({ schema: 1, host: 'vue', observed, faults, ...v }) + '\n';
  const errorsOf = (text: string) => readProbe('vue', text).errors;

  test('reads the fixed checks of a probe line', () => {
    expect(readProbe('vue', line({}))).toEqual({ observed, faults, errors: [] });
  });

  test('refuses other output with a constant code', () => {
    expect(errorsOf('no json')).toEqual(['formula-draft: vue probe output is not JSON']);
    expect(errorsOf(line({ error: 'x' }))).toEqual(['formula-draft: vue probe failed']);
    for (const other of [{ host: 'react' }, { observed: [] }, { faults: null }, { schema: 2 }])
      expect(errorsOf(line(other))).toEqual(['formula-draft: vue probe output has another shape']);
    const unknown = ['formula-draft: vue probe output has an unknown check'];
    expect(errorsOf(line({ observed: { ...observed, injected: 1 } }))).toEqual(unknown);
    const first = checks[0]!.check;
    expect(errorsOf(line({ faults: { ...faults, [first]: { injected: 1 } } }))).toEqual(unknown);
  });
});
