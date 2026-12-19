// The coverage comparison: coverage only from verified outcomes at the current fingerprint,
// known gaps against new omissions, lost coverage and checks, changed inputs and expectations,
// exemptions, obsolete evidence, an unavailable base, the impact set, and untrusted evidence.

import { describe, expect, test } from 'bun:test';

import { compareCoverage } from './coverage.ts';
import { parseEvidence, parseExemptions } from './evidence.ts';
import { affectedSubjects, subjectsInPaths } from './impact.ts';
import { sha256 } from './redact.ts';
import { BASE, full, inventoryOf, pass } from './test-fixtures.ts';
import type { CoverageReport, Exemption, OutcomeEvidence } from './types.ts';

const NOW = '2026-12-19';
const MENU_BOLD = 'menu:CHROME_MENUS/format:font.bold';
const KEY_BOLD = 'key:core/handleKey:Mod+B>host.toggle(bold)';
const PANEL = 'consumer:packages/react/src/Panel.tsx#Panel:store.index:1';

const status = (r: CoverageReport, id: string) => r.subjects.find((s) => s.id === id)?.status;
const codes = (r: CoverageReport) =>
  r.findings.filter((f) => f.severity === 'fail').map((f) => `${f.code}:${f.subject}`);

const base = inventoryOf('base');

describe('coverage from verified outcomes only', () => {
  test('every required adapter and state must pass at the current fingerprint', () => {
    const some = [
      pass(base, MENU_BOLD, 'react', 'editable'),
      pass(base, MENU_BOLD, 'vue', 'editable'),
    ];
    const r = compareCoverage({ head: base, base, evidence: some, baseEvidence: some, now: NOW });
    expect(status(r, MENU_BOLD)).toBe('incomplete');
    expect(r.subjects.find((s) => s.id === MENU_BOLD)!.missing).toEqual([
      'react/read-only',
      'vue/read-only',
    ]);
    const all = full(base, MENU_BOLD);
    expect(
      status(
        compareCoverage({ head: base, base, evidence: all, baseEvidence: all, now: NOW }),
        MENU_BOLD
      )
    ).toBe('verified');
  });

  test('a recorded run with another outcome is a failure, not coverage', () => {
    const bad = full(base, MENU_BOLD).map((e, i) => (i === 0 ? { ...e, actual: 'refused' } : e));
    const r = compareCoverage({ head: base, base, evidence: bad, baseEvidence: [], now: NOW });
    expect(status(r, MENU_BOLD)).toBe('failed');
    expect(codes(r)).toContain(`failed-outcome:${MENU_BOLD}`);
    expect(r.verdict).toBe('fail');
  });

  test('without evidence every existing subject is a visible known gap and the verdict passes', () => {
    const r = compareCoverage({ head: base, base, evidence: [], baseEvidence: [], now: NOW });
    expect(r.verdict).toBe('pass');
    expect(r.totals.verified).toBe(0);
    expect(r.totals['known-gap']).toBe(r.subjects.length);
  });
});

describe('new routes and consumers', () => {
  const grid = BASE['packages/core/src/editor/grid-keys.ts']!.replace(
    "  if (e.key === 'Delete')",
    "  if (mod && e.key === 'k') return (done(), host.toggle('bold'));\n  if (e.key === 'Delete')"
  );
  const head = inventoryOf('head', { 'packages/core/src/editor/grid-keys.ts': grid });

  test('a new shortcut for a command that a menu case verifies is a new omission', () => {
    const evidence = [...full(base, MENU_BOLD), ...full(base, KEY_BOLD)];
    const headEvidence = [...full(head, MENU_BOLD), ...full(head, KEY_BOLD)];
    const r = compareCoverage({
      head,
      base,
      evidence: headEvidence,
      baseEvidence: evidence,
      now: NOW,
    });
    expect(status(r, MENU_BOLD)).toBe('verified');
    expect(status(r, KEY_BOLD)).toBe('verified');
    expect(status(r, 'key:core/handleKey:Mod+K>host.toggle(bold)')).toBe('new-omission');
    expect(codes(r)).toEqual(['new-omission:key:core/handleKey:Mod+K>host.toggle(bold)']);
  });

  test('evidence for the same action through another route does not cover the new route', () => {
    const reused = full(head, KEY_BOLD).map((e) => ({
      ...e,
      subject: { kind: 'route' as const, id: 'key:core/handleKey:Mod+K>host.toggle(bold)' },
    }));
    const r = compareCoverage({ head, base, evidence: reused, baseEvidence: [], now: NOW });
    expect(status(r, 'key:core/handleKey:Mod+K>host.toggle(bold)')).toBe('changed-unverified');
  });

  test('a new panel consumer of an existing read is reported until a check covers its states', () => {
    const panel2 = `
import { cellCount } from '@xlsx-editor.dev/core';
export function Pane(props: { part: unknown }) { return <span>{cellCount(props.part)}</span>; }
`;
    const withPane = inventoryOf('head', { 'packages/react/src/Pane.tsx': panel2 });
    const id = 'consumer:packages/react/src/Pane.tsx#Pane:store.index:1';
    let r = compareCoverage({ head: withPane, base, evidence: [], baseEvidence: [], now: NOW });
    expect(codes(r)).toEqual([`new-omission:${id}`]);
    r = compareCoverage({
      head: withPane,
      base,
      evidence: [pass(withPane, id, 'react', 'active')],
      baseEvidence: [],
      now: NOW,
    });
    expect(status(r, id)).toBe('new-omission');
    expect(r.subjects.find((s) => s.id === id)!.missing).toEqual(['react/inactive']);
    r = compareCoverage({
      head: withPane,
      base,
      evidence: full(withPane, id),
      baseEvidence: [],
      now: NOW,
    });
    expect(status(r, id)).toBe('verified');
    expect(r.verdict).toBe('pass');
  });

  test('a new dynamic site fails until a probe or a reviewed exemption covers it', () => {
    const dyn = inventoryOf('head', {
      'packages/core/src/editor/pick.ts': `
import * as store from '../store/index-read.ts';
export function pick(k: string) { return (store as Record<string, () => unknown>)[k]!(); }
`,
    });
    const id = 'dynamic:packages/core/src/editor/pick.ts#pick:computed-member-call:1';
    expect(
      codes(compareCoverage({ head: dyn, base, evidence: [], baseEvidence: [], now: NOW }))
    ).toEqual([`new-dynamic-site:${id}`]);
    const probe = pass(dyn, id, 'core', 'active', 'probe.pick');
    expect(
      status(
        compareCoverage({ head: dyn, base, evidence: [probe], baseEvidence: [], now: NOW }),
        id
      )
    ).toBe('verified');
  });
});

describe('changes to covered subjects', () => {
  test('removing both a verified subject and its checks cannot erase the coverage loss', () => {
    const head = inventoryOf('head', {
      'packages/react/src/Panel.tsx': null,
      'packages/core/src/editor/chrome-menus.ts': BASE[
        'packages/core/src/editor/chrome-menus.ts'
      ]!.replace("item('font.bold', 'Mod+B'), ", ''),
    });
    const old = [...full(base, PANEL), ...full(base, MENU_BOLD)];
    const result = compareCoverage({ head, base, evidence: [], baseEvidence: old, now: NOW });
    expect(result.verdict).toBe('fail');
    expect(codes(result).sort()).toEqual(old.map((r) => 'lost-check:' + r.subject.id).sort());
    // Removing a previously untested route still gives an informational finding.
    const gaps = compareCoverage({ head, base, evidence: [], baseEvidence: [], now: NOW });
    expect(gaps.verdict).toBe('pass');
    const removed = gaps.findings.filter((f) => f.code === 'removed-subject');
    expect(removed.map((f) => f.subject)).toEqual(expect.arrayContaining([PANEL, MENU_BOLD]));
    expect(removed.every((f) => f.severity === 'info')).toBe(true);
  });

  test('a binding change removes the old route, makes its evidence obsolete and adds a new omission', () => {
    const grid = BASE['packages/core/src/editor/grid-keys.ts']!.replace('{ b: ', '{ k: ');
    const head = inventoryOf('head', { 'packages/core/src/editor/grid-keys.ts': grid });
    const old = full(base, KEY_BOLD);
    const r = compareCoverage({ head, base, evidence: old, baseEvidence: old, now: NOW });
    expect(codes(r).sort()).toEqual(
      [
        // The shared key table changed, so the unverified italic shortcut changed with it.
        'changed-unverified:key:core/handleKey:Mod+I>host.toggle(italic)',
        `new-omission:key:core/handleKey:Mod+K>host.toggle(bold)`,
        ...old.map(() => `obsolete-evidence:${KEY_BOLD}`),
      ].sort()
    );
    expect(r.findings.filter((f) => f.code === 'removed-subject').map((f) => f.subject)).toEqual([
      KEY_BOLD,
    ]);
  });

  test('a changed helper body turns verified coverage into changed-unverified', () => {
    const commands = BASE['packages/core/src/editor/commands.ts']!.replace(
      'editor.toggle(which);',
      'editor.toggle(which.trim());'
    );
    const head = inventoryOf('head', { 'packages/core/src/editor/commands.ts': commands });
    const ev = full(base, 'toolbar:font.bold');
    const r = compareCoverage({ head, base, evidence: ev, baseEvidence: ev, now: NOW });
    expect(status(r, 'toolbar:font.bold')).toBe('changed-unverified');
    expect(affectedSubjects(base, head).ids).toEqual(
      expect.arrayContaining(['toolbar:font.bold', 'toolbar:font.italic', MENU_BOLD])
    );
  });

  test('a changed subject of a known gap fails as changed-unverified until a check covers it', () => {
    const commands = BASE['packages/core/src/editor/commands.ts']!.replace(
      'editor.toggle(which);',
      'editor.toggle(which.trim());'
    );
    const head = inventoryOf('head', { 'packages/core/src/editor/commands.ts': commands });
    const fp = (inv: typeof base, id: string) => inv.routes.find((x) => x.id === id)!.fingerprint;
    expect(fp(head, 'toolbar:font.italic')).not.toBe(fp(base, 'toolbar:font.italic'));
    expect(fp(head, KEY_BOLD)).toBe(fp(base, KEY_BOLD));
    // No base evidence: italic is a known gap on the base and its subject changed.
    for (const baseEvidence of [[], undefined]) {
      const r = compareCoverage({ head, base, evidence: [], baseEvidence, now: NOW });
      expect(status(r, 'toolbar:font.italic')).toBe('changed-unverified');
      expect(codes(r)).toContain('changed-unverified:toolbar:font.italic');
      expect(status(r, KEY_BOLD)).toBe('known-gap');
      expect(codes(r)).not.toContain(`changed-unverified:${KEY_BOLD}`);
      expect(r.verdict).toBe('fail');
    }
    // At the new fingerprint every required adapter and state must pass.
    const ev = (
      [
        'toolbar:font.italic',
        'toolbar:font.bold',
        MENU_BOLD,
        'menu:CHROME_MENUS/format:font.italic',
      ] as const
    ).flatMap((id) => full(head, id));
    let r = compareCoverage({ head, base, evidence: ev, baseEvidence: [], now: NOW });
    expect(status(r, 'toolbar:font.italic')).toBe('verified');
    expect(codes(r).filter((c) => c.startsWith('changed-unverified'))).toEqual([]);
    const part = [pass(head, 'toolbar:font.italic', 'react', 'editable')];
    r = compareCoverage({ head, base, evidence: part, baseEvidence: [], now: NOW });
    expect(status(r, 'toolbar:font.italic')).toBe('changed-unverified');
    expect(codes(r)).toContain('changed-unverified:toolbar:font.italic');
    expect(r.verdict).toBe('fail');
    // A reviewed exemption still covers the changed gap.
    r = compareCoverage({
      head,
      base,
      evidence: [],
      baseEvidence: [],
      exemptions: [
        {
          scope: 'toolbar:font.italic',
          allows: 'missing-coverage',
          reason: 'probe pending',
          owner: 'editor team',
          reviewBy: '2027-01-31',
        },
      ],
      now: NOW,
    });
    expect(status(r, 'toolbar:font.italic')).toBe('exempt');
  });

  test('lost coverage, a lost check, a changed input and a changed expectation each fail', () => {
    const ev = [
      ...full(base, MENU_BOLD),
      ...full(base, PANEL),
      ...full(base, KEY_BOLD, 'case.key'),
    ];
    const lost = ev.filter((e) => e.subject.id !== PANEL);
    let r = compareCoverage({ head: base, base, evidence: lost, baseEvidence: ev, now: NOW });
    expect(status(r, PANEL)).toBe('lost-coverage');
    expect(codes(r)).toContain(`lost-check:${PANEL}`);
    const input = ev.map((e) =>
      e.subject.id === MENU_BOLD ? { ...e, inputDigest: sha256('other').slice(0, 32) } : e
    );
    r = compareCoverage({ head: base, base, evidence: input, baseEvidence: ev, now: NOW });
    expect(codes(r).filter((c) => c.startsWith('changed-input')).length).toBe(4);
    const expectation = ev.map((e) =>
      e.subject.id === KEY_BOLD ? { ...e, expected: 'refused', actual: 'refused' } : e
    );
    r = compareCoverage({ head: base, base, evidence: expectation, baseEvidence: ev, now: NOW });
    expect(codes(r).filter((c) => c.startsWith('changed-expectation')).length).toBe(4);
    expect(status(r, KEY_BOLD)).toBe('verified');
  });

  test('two answers for one check conflict', () => {
    const ev = full(base, MENU_BOLD);
    const r = compareCoverage({
      head: base,
      base,
      evidence: [...ev, { ...ev[0]!, actual: 'refused', expected: 'refused' }],
      baseEvidence: ev,
      now: NOW,
    });
    expect(codes(r)).toContain(`duplicate-evidence:${MENU_BOLD}`);
  });
});

describe('exemptions', () => {
  const ex = (o: Partial<Exemption> = {}): Exemption => ({
    scope: PANEL,
    allows: 'missing-coverage',
    reason: 'pane probe lands next',
    owner: 'editor team',
    reviewBy: '2027-01-31',
    ...o,
  });
  const grow = inventoryOf('head', {
    'packages/react/src/Pane.tsx': `import { cellCount } from '@xlsx-editor.dev/core';\nexport function Pane(p: { part: unknown }) { return <i>{cellCount(p.part)}</i>; }\n`,
  });
  const PANE = 'consumer:packages/react/src/Pane.tsx#Pane:store.index:1';

  test('a valid exemption covers a new gap and stays visible as exempt', () => {
    const r = compareCoverage({
      head: grow,
      base,
      evidence: [],
      baseEvidence: [],
      exemptions: [ex({ scope: PANE })],
      now: NOW,
    });
    expect(status(r, PANE)).toBe('exempt');
    expect(r.verdict).toBe('pass');
  });

  test('an exemption past review, without a subject or with another fingerprint is stale', () => {
    const fp = grow.consumers.find((c) => c.id === PANE)!.fingerprint;
    for (const stale of [
      ex({ scope: PANE, reviewBy: NOW }),
      ex({ scope: 'consumer:packages/react/src/Gone.tsx*' }),
      ex({ scope: PANE, fingerprint: sha256('older') }),
    ]) {
      const r = compareCoverage({
        head: grow,
        base,
        evidence: [],
        baseEvidence: [],
        exemptions: [stale],
        now: NOW,
      });
      expect(codes(r)).toContain(`stale-exemption:${stale.scope}`);
      expect(r.verdict).toBe('fail');
    }
    const r = compareCoverage({
      head: grow,
      base,
      evidence: [],
      baseEvidence: [],
      exemptions: [ex({ scope: PANE, fingerprint: fp })],
      now: NOW,
    });
    expect(r.verdict).toBe('pass');
  });
});

describe('base availability and completeness', () => {
  test('without a base, relative checks are unavailable and absolute failures still fail', () => {
    let r = compareCoverage({ head: base, evidence: [], now: NOW });
    expect(r.base).toEqual({ status: 'unavailable', reason: 'no-base-inventory' });
    expect(r.verdict).toBe('incomplete');
    expect(r.totals.unverified).toBe(r.subjects.length);
    const bad = full(base, MENU_BOLD).map((e) => ({ ...e, actual: 'refused' }));
    r = compareCoverage({
      head: base,
      base: { unavailable: 'base-build-failed' },
      evidence: bad,
      now: NOW,
    });
    expect(r.verdict).toBe('fail');
  });

  test('without base evidence the verdict is incomplete, never a pass', () => {
    expect(compareCoverage({ head: base, base, evidence: [], now: NOW }).verdict).toBe(
      'incomplete'
    );
  });

  test('an incomplete head inventory fails; an incomplete base is unavailable', () => {
    const partial = {
      ...base,
      complete: false,
      skipped: [{ path: 'packages/core/src/x.ts', reason: 'unreadable' as const }],
    };
    expect(
      codes(compareCoverage({ head: partial, base, evidence: [], baseEvidence: [], now: NOW }))
    ).toContain('incomplete-inventory:base');
    const r = compareCoverage({
      head: base,
      base: partial,
      evidence: [],
      baseEvidence: [],
      now: NOW,
    });
    expect(r.base).toEqual({ status: 'unavailable', reason: 'base-incomplete' });
  });

  test('the impact set never assumes an empty set', () => {
    expect(affectedSubjects(undefined, base)).toMatchObject({ all: true, reasons: ['no-base'] });
    expect(affectedSubjects(base, base)).toMatchObject({ all: false, ids: [] });
    const dyn = inventoryOf('head', {
      'packages/core/src/editor/pick.ts': `import * as s from '../store/index-read.ts';\nexport function pick(k: string) { return (s as Record<string, () => void>)[k]!(); }\n`,
    });
    expect(affectedSubjects(base, dyn)).toMatchObject({ all: true, reasons: ['dynamic-site'] });
    const byPath = subjectsInPaths(base, ['packages/core/src/editor/commands.ts']);
    expect(byPath.ids).toEqual([
      'menu:CHROME_MENUS/format:font.bold',
      'menu:CHROME_MENUS/format:font.italic',
      'toolbar:font.bold',
      'toolbar:font.italic',
    ]);
    expect(subjectsInPaths(base, ['packages/core/src/editor/grid-keys.ts']).all).toBe(true);
  });
});

describe('untrusted evidence and exemption files', () => {
  const good = (e: OutcomeEvidence) => ({ schema: 1, records: [e] });
  const rec = pass(base, MENU_BOLD, 'react', 'editable');

  test('a valid file parses', () => {
    expect(parseEvidence(good(rec))).toEqual({ ok: true, records: [rec] });
  });

  test('unknown fields, bad identifiers and injected text are rejected without echoing them', () => {
    const cases: unknown[] = [
      { schema: 2, records: [] },
      { schema: 1, records: [rec], extra: true },
      good({ ...rec, check: '$(rm -rf /)' }),
      good({ ...rec, check: '/home/example/input' }),
      good({ ...rec, check: '../private' }),
      good({ ...rec, check: 'https://example.org/input' }),
      good({ ...rec, check: 'folder/input' }),
      good({ ...rec, subject: { kind: 'route', id: 'key:core/foo:Enter>run(/home/a)' } }),
      good({ ...rec, subject: { kind: 'route', id: '/home/someone/secret' } }),
      good({ ...rec, fingerprint: 'not-a-digest' }),
      good({ ...rec, adapter: 'other' as never }),
      good({ ...rec, actual: '<b>ok</b>' }),
      { schema: 1, records: [{ ...rec, __proto__: { polluted: 1 }, note: 'x' }] },
      { schema: 1, records: [{ ...rec, constructor: 'x' }] },
    ];
    for (const c of cases) {
      const out = parseEvidence(c);
      expect(out.ok).toBe(false);
      const text = JSON.stringify(out);
      for (const bad of ['rm -rf', '/home/someone', '<b>', 'polluted'])
        expect(text).not.toContain(bad);
    }
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  test('exemptions need a reason, an owner, a review date and a bounded scope', () => {
    const ok = {
      scope: 'key:core/handleKey:*',
      allows: 'missing-coverage',
      reason: 'probe pending',
      owner: 'team',
      reviewBy: '2027-02-01',
    };
    expect(parseExemptions({ schema: 1, exemptions: [ok] }).ok).toBe(true);
    for (const bad of [
      { ...ok, scope: '*' },
      { ...ok, scope: 'key*' },
      { ...ok, scope: 'key:*:x' },
      { ...ok, scope: 'folder/input' },
      { ...ok, scope: 'key:core/../input' },
      { ...ok, scope: '/home/example/input' },
      { ...ok, scope: 'https://example.org/input' },
      { ...ok, reason: 'short' },
      { ...ok, reviewBy: '2027-02-30' },
      { ...ok, owner: '<script>' },
      { scope: ok.scope, allows: ok.allows, reason: ok.reason, owner: ok.owner },
    ])
      expect(parseExemptions({ schema: 1, exemptions: [bad] }).ok).toBe(false);
  });
});
