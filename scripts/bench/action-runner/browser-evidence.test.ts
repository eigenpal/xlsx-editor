// The browser route evidence: the mapping from a route run to inventory evidence fails closed on
// a missing, duplicate, relabeled or failed row, an undetected or absent control, and a missing or
// ambiguous inventory route; the bounded child stops its whole process tree. Every run here is a
// fake suite: no test starts a browser, a page server or the real route checks.

import { afterAll, describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { INVENTORY_SCHEMA, type Inventory, type RouteEntry } from '../action-inventory/index.ts';
import { sha256 } from '../action-inventory/redact.ts';
import {
  CONTROL_CASES,
  ROUTE_CASES,
  ROUTE_GAPS,
  ROUTE_STATES,
  detectedOutcome,
  expectedOutcome,
  type RouteCase,
} from '../action-routes/cases.ts';
import { rowFaults } from '../action-routes/consistency.ts';
import { ROUTE_SCHEMA, type RouteState } from '../action-routes/types.ts';
import { routeInputDigest } from '../action-routes/workbooks.ts';
import {
  browserEvidence,
  chordKey,
  evidenceFromRun,
  outcomeToken,
  type BrowserEvidence as BrowserEvidenceResult,
  type BrowserEvidenceOptions,
} from './browser-evidence.ts';

type Json = Record<string, unknown>;

const fp = (s: string): string => sha256(`fingerprint:${s}`);

function route(
  id: string,
  source: RouteEntry['source'],
  action: string,
  binding: string,
  context: string,
  more: Partial<RouteEntry> = {}
): RouteEntry {
  return {
    id,
    source,
    action,
    binding,
    context,
    when: [],
    owner: 'packages/core/src/editor/x.ts#x',
    handlers: [],
    adapters: ['react', 'vue'],
    states: ['editable', 'read-only'],
    fingerprint: fp(id),
    ...more,
  };
}

/** The routes that the cases exercise, in the inventory's form, with one save key route. */
const ROUTES: RouteEntry[] = [
  route('toolbar:font.bold', 'toolbar', 'slot:font.bold', 'font.bold', 'toolbar'),
  route('toolbar:history.undo', 'toolbar', 'slot:history.undo', 'history.undo', 'toolbar'),
  route('toolbar:history.redo', 'toolbar', 'slot:history.redo', 'history.redo', 'toolbar'),
  route('toolbar:file.save', 'toolbar', 'slot:file.save', 'file.save', 'toolbar'),
  route(
    'key:core/handleGridKey:Mod+B>host.toggleFormat(bold)',
    'key',
    'host.toggleFormat(bold)',
    'Mod+B',
    'core/handleGridKey'
  ),
  route(
    'key:core/handleGridKey:Mod+Z>host.undo()',
    'key',
    'host.undo()',
    'Mod+Z',
    'core/handleGridKey'
  ),
  route(
    'key:core/handleGridKey:Mod+Y>host.redo()',
    'key',
    'host.redo()',
    'Mod+Y',
    'core/handleGridKey'
  ),
  route(
    'key:core/handleGridKey:Mod+Shift+Z>host.redo()',
    'key',
    'host.redo()',
    'Mod+Shift+Z',
    'core/handleGridKey'
  ),
  route(
    'key:core/listenSaveKey:Mod+S>listenSaveKey.save()',
    'key',
    'listenSaveKey.save()',
    'Mod+S',
    'core/listenSaveKey'
  ),
  // Decoys: the same chord in another context, and a guarded grid binding.
  route(
    'key:react/SheetTabsPart/onTabKeyDown:Mod+Z>host.undo()',
    'key',
    'host.undo()',
    'Mod+Z',
    'react/SheetTabsPart/onTabKeyDown'
  ),
  route(
    'key:core/handleGridKey:Mod+B?band>host.toggleFormat(bold)',
    'key',
    'host.toggleFormat(bold)',
    'Mod+B',
    'core/handleGridKey',
    { when: ['band'] }
  ),
  route(
    'menu:CHROME_MENUS/format:font.bold',
    'menu',
    'slot:font.bold',
    'Mod+B',
    'menu/CHROME_MENUS/format'
  ),
];

function inventory(routes: RouteEntry[] = ROUTES, more: Partial<Inventory> = {}): Inventory {
  return {
    schema: INVENTORY_SCHEMA,
    revision: 'working',
    treeDigest: sha256('tree'),
    files: 1,
    complete: true,
    routes,
    consumers: [],
    dynamic: [],
    warnings: [],
    readers: [],
    skipped: [],
    ...more,
  };
}

/**
 * The caller state and listener work that a correct dispatch of `c` in `state` shows with the
 * outcome `actual`, in the shape of `run.ts`. The values follow a real run of both adapters.
 */
function observed(state: RouteState, c: RouteCase, actual: string): { caller: Json; work: Json } {
  const history = c.intent === 'undo' || c.intent === 'redo';
  const before = c.intent === 'undo' ? 1 : c.intent === 'redo' ? 2 : 0;
  const moved =
    actual === 'duplicate'
      ? 2
      : ['applied', 'reverted', 'reapplied', 'stale', 'wrong-change'].includes(actual)
        ? 1
        : 0;
  const refusal = actual.startsWith('refused:') ? actual.slice('refused:'.length) : null;
  const canUndoBefore = c.intent === 'undo';
  const canRedoBefore = c.intent === 'redo';
  const toggles = c.source === 'toolbar' && c.intent === 'toggle-bold';
  return {
    caller: {
      mode: state === 'read-only' ? 'view' : 'edit',
      protectedSheet: state === 'protected',
      slotEnabled: c.source === 'toolbar' ? actual !== 'disabled' : null,
      slotPressedBefore: toggles ? false : null,
      slotPressedAfter: toggles ? moved === 1 : null,
      revisionBefore: before,
      revisionAfter: before + moved,
      canUndoBefore,
      canRedoBefore,
      canUndoAfter: moved > 0 ? actual !== 'reverted' : canUndoBefore,
      canRedoAfter: moved > 0 ? actual === 'reverted' : canRedoBefore,
      refusal,
      gridFocused: c.source === 'key' ? true : null,
    },
    work: {
      subscribeCalls:
        (history && moved > 0 ? 2 : moved) + (refusal || actual === 'edit-opened' ? 1 : 0),
      changeEvents: moved,
      selectionEvents: 0,
      rejectionEvents: refusal ? 1 : 0,
      saveCallbacks: actual === 'saved' ? 1 : 0,
      requests: 0,
      settleMs: 300,
    },
  };
}

/** A complete, passing route run in the shape of `run.ts --json`. */
function passingRun(): Json {
  const results: Json[] = [];
  for (const adapter of ['react', 'vue'])
    for (const state of ROUTE_STATES) {
      const cases = [...ROUTE_CASES, ...(state === 'editable' ? CONTROL_CASES : [])];
      for (const c of cases) {
        const expected = expectedOutcome(state, c);
        const actual = c.control ? detectedOutcome(c)! : expected;
        results.push({
          adapter,
          state,
          check: c.check,
          action: c.action,
          source: c.source,
          binding: c.binding,
          expected,
          actual,
          inputDigest: routeInputDigest(state, c),
          control: c.control,
          ...observed(state, c, actual),
        });
      }
    }
  return {
    schema: ROUTE_SCHEMA,
    revision: 'abcdef012345+dirty',
    browser: '1.0',
    results,
    failures: [],
    undetectedControls: [],
    gaps: ROUTE_GAPS.map((g) => ({ ...g })),
  };
}

const rows = (run: Json): Json[] => run.results as Json[];
const find = (run: Json, adapter: string, state: string, check: string): Json =>
  rows(run).find((r) => r.adapter === adapter && r.state === state && r.check === check)!;

describe('evidenceFromRun', () => {
  test('maps every route row to its inventory route at the current fingerprint', () => {
    const out = evidenceFromRun(passingRun(), inventory());
    expect(out.errors).toEqual([]);
    expect(out.records).toHaveLength(2 * ROUTE_STATES.length * ROUTE_CASES.length);
    const bold = out.records.find(
      (r) => r.check === 'route.bold.key' && r.adapter === 'vue' && r.state === 'editable'
    )!;
    expect(bold.subject).toEqual({
      kind: 'route',
      id: 'key:core/handleGridKey:Mod+B>host.toggleFormat(bold)',
    });
    expect(bold.fingerprint).toBe(fp('key:core/handleGridKey:Mod+B>host.toggleFormat(bold)'));
    expect(bold.expected).toBe('applied');
    expect(bold.actual).toBe('applied');
    // The alternative redo chord maps to its own route.
    const alt = out.records.find((r) => r.check === 'route.redo.key-alt')!;
    expect(alt.subject.id).toBe('key:core/handleGridKey:Mod+Shift+Z>host.redo()');
    // The run's gaps stay visible.
    expect(out.gaps).toContain('routes: */missing-module/* no-optional-module-exists');
  });

  test('never maps a control row, and never emits a decoy route', () => {
    const out = evidenceFromRun(passingRun(), inventory());
    expect(out.records.some((r) => r.check.startsWith('control.'))).toBe(false);
    const ids = new Set(out.records.map((r) => r.subject.id));
    expect(ids.has('key:react/SheetTabsPart/onTabKeyDown:Mod+Z>host.undo()')).toBe(false);
    expect(ids.has('key:core/handleGridKey:Mod+B?band>host.toggleFormat(bold)')).toBe(false);
    expect(ids.has('menu:CHROME_MENUS/format:font.bold')).toBe(false);
  });

  test('carries a refusal as a digest token, equal for equal codes', () => {
    const out = evidenceFromRun(passingRun(), inventory());
    const refused = out.records.find(
      (r) => r.check === 'route.bold.key' && r.state === 'read-only'
    )!;
    expect(refused.expected).toBe(outcomeToken('refused:view-mode'));
    expect(refused.expected).toMatch(/^v-[0-9a-f]{16}$/);
    expect(refused.actual).toBe(refused.expected);
    expect(JSON.stringify(out)).not.toContain('view-mode');
  });

  test('does not carry the revision or the browser label of the run', () => {
    const text = JSON.stringify(evidenceFromRun(passingRun(), inventory()));
    expect(text).not.toContain('abcdef012345');
    expect(text).not.toContain('dirty');
  });

  test('fails closed on an omitted control', () => {
    const run = passingRun();
    run.results = rows(run).filter(
      (r) => !(r.adapter === 'react' && r.check === 'control.wrong-outcome')
    );
    const out = evidenceFromRun(run, inventory());
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('routes: missing row react/editable/control.wrong-outcome');
  });

  test('fails closed on an undetected control', () => {
    const run = passingRun();
    const row = find(run, 'vue', 'editable', 'control.stale-assertion');
    row.actual = row.expected;
    const out = evidenceFromRun(run, inventory());
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('routes: undetected control vue/editable/control.stale-assertion');
  });

  test('fails closed when the run lists an undetected control or a failure', () => {
    const a = passingRun();
    a.undetectedControls = ['react/control.hidden-consumer'];
    expect(evidenceFromRun(a, inventory()).errors).toContain(
      'routes: undetected control react/control.hidden-consumer'
    );
    const b = passingRun();
    b.failures = ['vue/protected/route.bold.key:error'];
    const out = evidenceFromRun(b, inventory());
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('routes: failed vue/protected/route.bold.key:error');
  });

  test('fails closed on a failed route row that the run did not list', () => {
    const run = passingRun();
    find(run, 'react', 'protected', 'route.bold.toolbar').actual = 'applied';
    const out = evidenceFromRun(run, inventory());
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('routes: failed react/protected/route.bold.toolbar');
  });

  test('requires every adapter and every state', () => {
    const noVue = passingRun();
    noVue.results = rows(noVue).filter((r) => r.adapter !== 'vue');
    const a = evidenceFromRun(noVue, inventory());
    expect(a.records).toEqual([]);
    expect(a.errors).toContain('routes: missing row vue/editable/route.bold.toolbar');
    const noState = passingRun();
    noState.results = rows(noState).filter((r) => r.state !== 'disconnected');
    const b = evidenceFromRun(noState, inventory());
    expect(b.records).toEqual([]);
    expect(b.errors).toContain('routes: missing row react/disconnected/route.save.key');
  });

  test('rejects a duplicate row, an extra row and a control in another state', () => {
    const dup = passingRun();
    rows(dup).push({ ...find(dup, 'react', 'editable', 'route.bold.key') });
    expect(evidenceFromRun(dup, inventory()).errors).toContain(
      'routes: duplicate row react/editable/route.bold.key'
    );
    const extra = passingRun();
    rows(extra).push({
      ...find(extra, 'react', 'editable', 'route.bold.key'),
      check: 'route.extra',
    });
    expect(
      evidenceFromRun(extra, inventory()).errors.some((e) => /is not a required row/.test(e))
    ).toBe(true);
    const moved = passingRun();
    rows(moved).push({
      ...find(moved, 'react', 'editable', 'control.missing-shortcut'),
      state: 'protected',
    });
    const out = evidenceFromRun(moved, inventory());
    expect(out.records).toEqual([]);
    expect(out.errors.some((e) => /is not a required row/.test(e))).toBe(true);
  });

  test('rejects a row that changed its route, its control or its expectation', () => {
    for (const change of [
      { binding: 'Mod+Alt+b' },
      { action: 'host.redo()' },
      { source: 'toolbar' },
      { control: 'wrong-outcome' },
      { expected: 'no-effect', actual: 'no-effect' },
    ]) {
      const run = passingRun();
      Object.assign(find(run, 'react', 'editable', 'route.bold.key'), change);
      const out = evidenceFromRun(run, inventory());
      expect(out.records).toEqual([]);
      expect(out.errors.length).toBeGreaterThan(0);
    }
  });

  test('fails closed on a missing inventory route', () => {
    const out = evidenceFromRun(
      passingRun(),
      inventory(ROUTES.filter((r) => r.action !== 'listenSaveKey.save()'))
    );
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('inventory: no route for route.save.key (key Mod+s)');
  });

  test('fails closed on an ambiguous inventory route', () => {
    const twin = route('toolbar:font.bold#2', 'toolbar', 'slot:font.bold', 'font.bold', 'toolbar');
    const out = evidenceFromRun(passingRun(), inventory([...ROUTES, twin]));
    expect(out.records).toEqual([]);
    expect(out.errors).toContain(
      'inventory: more than one route for route.bold.toolbar (toolbar font.bold)'
    );
  });

  test('maps the save key only in its own context', () => {
    const out = evidenceFromRun(passingRun(), inventory());
    expect(out.records.find((r) => r.check === 'route.save.key')!.subject.id).toBe(
      'key:core/listenSaveKey:Mod+S>listenSaveKey.save()'
    );
    const inGrid = ROUTES.map((r) =>
      r.action === 'listenSaveKey.save()'
        ? {
            ...r,
            id: 'key:core/handleGridKey:Mod+S>listenSaveKey.save()',
            context: 'core/handleGridKey',
          }
        : r
    );
    const moved = evidenceFromRun(passingRun(), inventory(inGrid));
    expect(moved.records).toEqual([]);
    expect(moved.errors).toContain('inventory: no route for route.save.key (key Mod+s)');
    const menu = evidenceFromRun(
      passingRun(),
      inventory([
        ...ROUTES.filter((r) => r.action !== 'listenSaveKey.save()'),
        route(
          'menu:CHROME_MENUS/file:file.save',
          'menu',
          'listenSaveKey.save()',
          'Mod+S',
          'core/listenSaveKey'
        ),
      ])
    );
    expect(menu.records).toEqual([]);
    expect(menu.errors).toContain('inventory: no route for route.save.key (key Mod+s)');
  });

  test('does not map a key row to the same chord outside the grid', () => {
    const out = evidenceFromRun(
      passingRun(),
      inventory(ROUTES.filter((r) => r.id !== 'key:core/handleGridKey:Mod+Z>host.undo()'))
    );
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('inventory: no route for route.undo.key (key Mod+z)');
  });

  test('fails closed when the inventory route does not list the adapter', () => {
    const reactOnly = ROUTES.map((r) =>
      r.id === 'toolbar:file.save' ? { ...r, adapters: ['react' as const] } : r
    );
    const out = evidenceFromRun(passingRun(), inventory(reactOnly));
    expect(out.records).toEqual([]);
    expect(out.errors).toContain(
      'inventory: route for route.save.toolbar does not list adapter vue'
    );
  });

  test('keeps a required pair that the run cannot verify visible as a gap', () => {
    const wide = ROUTES.map((r) =>
      r.id === 'toolbar:file.save' ? { ...r, states: [...r.states, 'active' as const] } : r
    );
    const out = evidenceFromRun(passingRun(), inventory(wide, { complete: false }));
    expect(out.errors).toEqual([]);
    expect(out.gaps).toContain('routes: unverified toolbar:file.save react/active');
    expect(out.gaps.some((g) => g.startsWith('inventory: incomplete'))).toBe(true);
  });

  test('rejects malformed runs without echoing their values', () => {
    const cases: [string, (run: Json) => void][] = [
      ['schema', (r) => void (r.schema = 2)],
      ['extra field', (r) => void (r.note = 'x')],
      ['row field', (r) => void (rows(r)[0]!.path = '/home/x')],
      ['adapter', (r) => void (rows(r)[0]!.adapter = 'core')],
      ['digest', (r) => void (rows(r)[0]!.inputDigest = 'not hex /home/secret')],
      ['check', (r) => void (rows(r)[0]!.check = 'secret workbook text')],
      ['long code', (r) => void (rows(r)[0]!.actual = 'x'.repeat(500))],
      ['gap', (r) => void ((r.gaps as Json[])[0]!.reason = 'secret workbook text')],
      ['failures', (r) => void (r.failures = 'secret')],
    ];
    for (const [, mutate] of cases) {
      const run = passingRun();
      mutate(run);
      const out = evidenceFromRun(run, inventory());
      expect(out.records).toEqual([]);
      expect(out.errors.length).toBeGreaterThan(0);
      const text = JSON.stringify(out);
      expect(text).not.toContain('secret');
      expect(text).not.toContain('/home');
    }
    for (const bad of [null, [], 'text', 7])
      expect(evidenceFromRun(bad, inventory()).records).toEqual([]);
    expect(evidenceFromRun(passingRun(), { ...inventory(), schema: 9 } as never).errors).toEqual([
      'inventory: unsupported schema',
    ]);
  });

  test('an unsafe failure ID leaves as its index only', () => {
    const run = passingRun();
    run.failures = ['secret workbook text'];
    const out = evidenceFromRun(run, inventory());
    expect(out.errors).toContain('routes: failed failures[0]');
    expect(JSON.stringify(out)).not.toContain('secret');
  });
});

describe('evidenceFromRun checks the caller, the work, the input and the controls', () => {
  /** Mutates one copy of a passing run and requires a closed result with `error`. */
  function rejects(mutate: (run: Json) => void, error: string | RegExp): BrowserEvidenceResult {
    const run = passingRun();
    mutate(run);
    const out = evidenceFromRun(run, inventory());
    expect(out.records).toEqual([]);
    if (typeof error === 'string') expect(out.errors).toContain(error);
    else expect(out.errors.some((e) => error.test(e))).toBe(true);
    return out;
  }

  test('the passing fixture is consistent row by row', () => {
    for (const r of rows(passingRun())) {
      const c = [...ROUTE_CASES, ...CONTROL_CASES].find((x) => x.check === r.check)!;
      expect(
        rowFaults(r.state as RouteState, c, r.actual as string, r.caller as never, r.work as never)
      ).toEqual([]);
    }
  });

  test('rejects empty, partial, extra and out-of-range caller and work objects', () => {
    rejects((r) => {
      for (const x of rows(r)) {
        x.caller = {};
        x.work = {};
      }
    }, 'routes: results[0].caller invalid');
    rejects((r) => void delete (rows(r)[0]!.caller as Json).gridFocused, /caller invalid/);
    rejects((r) => void ((rows(r)[0]!.caller as Json).note = 1), /caller invalid/);
    rejects((r) => void ((rows(r)[0]!.caller as Json).mode = 'edit-ish'), /caller invalid/);
    rejects((r) => void ((rows(r)[0]!.caller as Json).revisionAfter = -1), /caller invalid/);
    rejects((r) => void ((rows(r)[0]!.caller as Json).refusal = '/home/x'), /caller invalid/);
    rejects((r) => void ((rows(r)[0]!.work as Json).subscribeCalls = -17), /work invalid/);
    rejects((r) => void ((rows(r)[0]!.work as Json).changeEvents = 1.5), /work invalid/);
    rejects((r) => void ((rows(r)[0]!.work as Json).settleMs = Infinity), /work invalid/);
    rejects((r) => void ((rows(r)[0]!.work as Json).requests = '0'), /work invalid/);
  });

  test('rejects a caller state that does not match the state of the case', () => {
    rejects(
      (r) => void ((find(r, 'react', 'read-only', 'route.save.key').caller as Json).mode = 'edit'),
      'routes: row react/read-only/route.save.key inconsistent mode'
    );
    rejects(
      (r) =>
        void ((find(r, 'vue', 'protected', 'route.undo.key').caller as Json).protectedSheet =
          false),
      'routes: row vue/protected/route.undo.key inconsistent protection'
    );
    rejects(
      (r) =>
        void ((find(r, 'react', 'editable', 'route.redo.key-alt').caller as Json).gridFocused =
          false),
      'routes: row react/editable/route.redo.key-alt inconsistent grid-unfocused'
    );
    rejects(
      (r) =>
        void ((find(r, 'react', 'editable', 'route.undo.toolbar').caller as Json).gridFocused =
          true),
      'routes: row react/editable/route.undo.toolbar inconsistent focus-on-toolbar'
    );
    rejects(
      (r) =>
        void ((find(r, 'vue', 'editable', 'route.redo.key').caller as Json).canRedoBefore = false),
      'routes: row vue/editable/route.redo.key inconsistent no-redo-before'
    );
  });

  test('rejects listener work and revisions that do not explain the outcome', () => {
    rejects((r) => {
      const row = find(r, 'react', 'editable', 'route.bold.key');
      (row.caller as Json).revisionAfter = (row.caller as Json).revisionBefore;
      (row.work as Json).changeEvents = 0;
    }, 'routes: row react/editable/route.bold.key inconsistent revision');
    rejects(
      (r) => void ((find(r, 'react', 'editable', 'route.bold.key').work as Json).changeEvents = 3),
      'routes: row react/editable/route.bold.key inconsistent change-events'
    );
    rejects(
      (r) => void ((find(r, 'vue', 'editable', 'route.save.key').work as Json).saveCallbacks = 2),
      'routes: row vue/editable/route.save.key inconsistent save-callbacks'
    );
    rejects(
      (r) =>
        void ((find(r, 'vue', 'editable', 'route.bold.toolbar').work as Json).saveCallbacks = 1),
      'routes: row vue/editable/route.bold.toolbar inconsistent save-callbacks'
    );
    rejects(
      (r) =>
        void ((find(r, 'react', 'disconnected', 'route.save.toolbar').work as Json).requests = 1),
      'routes: row react/disconnected/route.save.toolbar inconsistent requests'
    );
    rejects(
      (r) => void ((find(r, 'react', 'editable', 'route.save.toolbar').work as Json).requests = 1),
      'routes: row react/editable/route.save.toolbar inconsistent requests'
    );
    rejects(
      (r) =>
        void ((find(r, 'react', 'read-only', 'route.bold.key').caller as Json).refusal = 'locked'),
      'routes: row react/read-only/route.bold.key inconsistent refusal'
    );
    rejects(
      (r) =>
        void ((find(r, 'react', 'read-only', 'route.bold.key').work as Json).rejectionEvents = 0),
      'routes: row react/read-only/route.bold.key inconsistent rejection-events'
    );
    rejects(
      (r) =>
        void ((find(r, 'vue', 'read-only', 'route.bold.toolbar').caller as Json).slotEnabled =
          true),
      'routes: row vue/read-only/route.bold.toolbar inconsistent slot-enabled'
    );
    rejects(
      (r) =>
        void ((find(r, 'vue', 'editable', 'route.bold.toolbar').caller as Json).slotPressedAfter =
          false),
      'routes: row vue/editable/route.bold.toolbar inconsistent slot-pressed'
    );
    rejects(
      (r) =>
        void ((find(r, 'react', 'editable', 'route.undo.key').caller as Json).canRedoAfter = false),
      'routes: row react/editable/route.undo.key inconsistent history'
    );
  });

  test('a control detects its fault only with the exact code of that fault', () => {
    rejects(
      (r) => void (find(r, 'react', 'editable', 'control.stale-assertion').actual = 'absent'),
      'routes: undetected control react/editable/control.stale-assertion'
    );
    rejects(
      (r) => void (find(r, 'vue', 'editable', 'control.missing-shortcut').actual = 'no-effect'),
      'routes: undetected control vue/editable/control.missing-shortcut'
    );
  });

  test('a row must carry the digest of its own input, chord included', () => {
    rejects((r) => {
      const alt = find(r, 'react', 'editable', 'route.redo.key-alt');
      alt.inputDigest = find(r, 'react', 'editable', 'route.redo.key').inputDigest;
    }, 'routes: row react/editable/route.redo.key-alt changed its input');
    rejects(
      (r) => void (find(r, 'vue', 'protected', 'route.bold.key').inputDigest = sha256('other')),
      'routes: row vue/protected/route.bold.key changed its input'
    );
  });

  test('accepts only the known gaps, all of them, once, and never echoes a gap', () => {
    const leak = rejects(
      (r) => void ((r.gaps as Json[])[0]!.reason = '/home/example/private/input.xlsx'),
      'routes: gaps[0] is not a known gap'
    );
    expect(JSON.stringify(leak)).not.toContain('/home');
    expect(JSON.stringify(leak)).not.toContain('private');
    rejects(
      (r) => void (r.gaps as Json[]).push({ scope: 'route/*', reason: 'not-ready' }),
      'routes: gaps[3] is not a known gap'
    );
    rejects(
      (r) => void (r.gaps as Json[]).push({ ...(r.gaps as Json[])[1]! }),
      'routes: gaps[3] repeats a gap'
    );
    rejects(
      (r) => void (r.gaps = (r.gaps as Json[]).slice(1)),
      'routes: the run omits the gap */missing-module/* no-optional-module-exists'
    );
  });

  test('a listed failure or control ID that names no required row leaves as its index', () => {
    const out = rejects((r) => {
      r.failures = ['/home/example/private', 'react/editable/route.bold.key:inconsistent'];
      r.undetectedControls = ['/home/example/x', 'vue/control.hidden-consumer'];
    }, 'routes: failed failures[0]');
    expect(out.errors).toContain('routes: failed react/editable/route.bold.key:inconsistent');
    expect(out.errors).toContain('routes: undetected control undetectedControls[0]');
    expect(out.errors).toContain('routes: undetected control vue/control.hidden-consumer');
    expect(JSON.stringify(out)).not.toContain('/home');
  });
});

describe('outcome and chord forms', () => {
  test('a safe code stays, any other code becomes a stable digest token', () => {
    expect(outcomeToken('applied')).toBe('applied');
    expect(outcomeToken('no-effect')).toBe('no-effect');
    expect(outcomeToken('slot-count:2')).toMatch(/^v-[0-9a-f]{16}$/);
    expect(outcomeToken('refused:locked')).not.toBe(outcomeToken('refused:view-mode'));
    // A code that looks like a digest token cannot collide with one.
    const t = outcomeToken('refused:locked');
    expect(outcomeToken(t)).not.toBe(t);
  });

  test('a letter key compares without case, modifiers as written', () => {
    expect(chordKey('Mod+b')).toBe('Mod+B');
    expect(chordKey('Mod+Shift+z')).toBe('Mod+Shift+Z');
    expect(chordKey('Mod+F2')).toBe('Mod+F2');
    expect(chordKey('Mod+shift+z')).not.toBe(chordKey('Mod+Shift+Z'));
  });
});

// ---- The bounded child, with fake suites -------------------------------------------------------

const dir = mkdtempSync(join(tmpdir(), 'browser-evidence-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

function fakeSuite(name: string, body: string): string[] {
  const path = join(dir, `${name}.ts`);
  writeFileSync(path, body);
  return [process.execPath, path];
}

const quiet = (
  command: string[],
  more: Partial<BrowserEvidenceOptions> = {}
): BrowserEvidenceOptions => ({
  command,
  stderr: 'ignore',
  ...more,
});

/** True while `pid` runs. A zombie does not run. Linux only. */
function running(pid: number): boolean {
  try {
    const stat = readFileSync(`/proc/${pid}/stat`, 'utf8');
    return stat.slice(stat.lastIndexOf(')') + 2, stat.lastIndexOf(')') + 3) !== 'Z';
  } catch {
    return false;
  }
}

async function gone(pids: number[], ms = 3_000): Promise<boolean> {
  const end = Date.now() + ms;
  while (Date.now() < end) {
    if (pids.every((p) => !running(p))) return true;
    await Bun.sleep(50);
  }
  return false;
}

const linux = process.platform === 'linux';

describe('browserEvidence with a fake suite', () => {
  test('maps a passing run that the child writes', async () => {
    const data = join(dir, 'pass.json');
    writeFileSync(data, JSON.stringify(passingRun()));
    const command = fakeSuite(
      'pass',
      `process.stdout.write(await Bun.file(${JSON.stringify(data)}).text());`
    );
    const out = await browserEvidence(dir, inventory(), quiet(command));
    expect(out.errors).toEqual([]);
    expect(out.records).toHaveLength(2 * ROUTE_STATES.length * ROUTE_CASES.length);
  });

  test('a failing exit status fails closed, even with a valid document', async () => {
    const data = join(dir, 'exit1.json');
    writeFileSync(data, JSON.stringify(passingRun()));
    const command = fakeSuite(
      'exit1',
      `process.stdout.write(await Bun.file(${JSON.stringify(data)}).text()); process.exit(1);`
    );
    const out = await browserEvidence(dir, inventory(), quiet(command));
    expect(out.records).toEqual([]);
    expect(out.errors).toContain('routes: exit status 1');
  });

  test('a fault of the suite fails closed without echoing its output', async () => {
    const notJson = await browserEvidence(
      dir,
      inventory(),
      quiet(fakeSuite('text', `process.stdout.write('secret /home/x'); process.exit(2);`))
    );
    expect(notJson.records).toEqual([]);
    expect(notJson.errors).toEqual(['routes: exit status 2', 'routes: the output is not JSON']);
    const silent = await browserEvidence(dir, inventory(), quiet(fakeSuite('silent', '')));
    expect(silent.errors).toEqual(['routes: no output']);
    const absent = await browserEvidence(dir, inventory(), quiet([join(dir, 'no-such-binary')]));
    expect(absent.records).toEqual([]);
    expect(absent.errors).toContain('routes: the suite did not start');
    const big = await browserEvidence(
      dir,
      inventory(),
      quiet(fakeSuite('big', `process.stdout.write('x'.repeat(4096));`), { maxStdoutBytes: 1024 })
    );
    expect(big.records).toEqual([]);
    expect(big.errors).toContain('routes: the output passed its limit');
  });

  test('refuses a root without the route suite', async () => {
    const out = await browserEvidence(dir, inventory());
    expect(out).toEqual({ records: [], errors: ['routes: the route suite is missing'], gaps: [] });
  });

  test.skipIf(!linux)(
    'a timeout stops the child and every descendant',
    async () => {
      const pids = join(dir, 'hang.pids');
      const command = fakeSuite(
        'hang',
        `import { spawn } from 'node:child_process';
const same = spawn('sleep', ['60'], { stdio: 'ignore' });
const own = spawn('sleep', ['60'], { stdio: 'ignore', detached: true });
await Bun.write(${JSON.stringify(pids)}, JSON.stringify([process.pid, same.pid, own.pid]));
await Bun.sleep(60_000);`
      );
      const started = Date.now();
      const out = await browserEvidence(dir, inventory(), quiet(command, { timeoutMs: 1_500 }));
      expect(Date.now() - started).toBeLessThan(15_000);
      expect(out.records).toEqual([]);
      expect(out.errors).toContain('routes: the run passed its time limit');
      const list = JSON.parse(readFileSync(pids, 'utf8')) as number[];
      expect(list).toHaveLength(3);
      expect(await gone(list)).toBe(true);
    },
    20_000
  );

  test.skipIf(!linux)(
    'a child that ends leaves no descendant in its group',
    async () => {
      const pids = join(dir, 'orphan.pids');
      const data = join(dir, 'orphan.json');
      writeFileSync(data, JSON.stringify(passingRun()));
      const command = fakeSuite(
        'orphan',
        `import { spawn } from 'node:child_process';
const left = spawn('sleep', ['60'], { stdio: 'ignore' });
left.unref();
await Bun.write(${JSON.stringify(pids)}, JSON.stringify([left.pid]));
process.stdout.write(await Bun.file(${JSON.stringify(data)}).text());
process.exit(0);`
      );
      const out = await browserEvidence(dir, inventory(), quiet(command));
      expect(out.errors).toEqual([]);
      const list = JSON.parse(readFileSync(pids, 'utf8')) as number[];
      expect(await gone(list)).toBe(true);
    },
    20_000
  );

  test.skipIf(!linux)(
    'a descendant that holds the output open fails the run',
    async () => {
      const pids = join(dir, 'held.pids');
      const command = fakeSuite(
        'held',
        `import { spawn } from 'node:child_process';
const held = spawn('sleep', ['60'], { stdio: ['ignore', 'inherit', 'ignore'], detached: true });
held.unref();
await Bun.write(${JSON.stringify(pids)}, JSON.stringify([held.pid]));
process.exit(0);`
      );
      const out = await browserEvidence(dir, inventory(), quiet(command));
      expect(out.records).toEqual([]);
      expect(out.errors).toContain('routes: a descendant kept the output open');
      // The test stops what it started: the descendant left its group on purpose.
      for (const pid of JSON.parse(readFileSync(pids, 'utf8')) as number[])
        spawnSync('kill', ['-9', String(pid)]);
    },
    20_000
  );
});
