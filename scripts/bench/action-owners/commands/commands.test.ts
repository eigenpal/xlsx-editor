// Tests of the command checks (`index.ts`): the hand-written subject list against the inventory
// of the working tree, the case list against each subject's adapters and states, the core cases
// on the real editor with their fault controls, the read counters (`instrument.ts`), the port
// check, and the record binding. Each core fault wraps a real editor in this test only. No source
// file changes.
//
// The adapter cases need a browser. They run when `XLSX_COMMAND_CHECKS_BROWSER=1`, with fault
// controls of two kinds: a stub of one read in the page (`fault`), and a case that leaves out or
// adds one step. Each fault must fail the check that it targets.

import { describe, expect, test } from 'bun:test';
import { createServer } from 'node:net';
import { readFileSync } from 'node:fs';
import {
  buildInventory,
  subjectsOf as inventorySubjects,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { COMMAND_CASES, type CommandCase } from './cases.ts';
import { CORE_CASES } from './core-cases.ts';
import { runCases, type MakeEditor } from './core-rig.ts';
import type { RouteCase } from './route-cases.ts';
import { bindRecords, inputDigest, outcomeOf, type CaseSpec } from './evidence.ts';
import { evidenceOf, runChecks } from './index.ts';
import { ANCHORS, COMMANDS_SOURCE, anchorErrors, instrument } from './instrument.ts';
import { COMMAND_SUBJECTS, S, isCore, subjectsOf, type PageAdapter } from './subjects.ts';

const ROOT = new URL('../../../../', import.meta.url).pathname;
let inventory: Inventory | undefined;
const head = (): Inventory =>
  (inventory ??= buildInventory(workingTree(ROOT), { cache: new Map() }));

const ADAPTERS: readonly PageAdapter[] = ['react', 'vue'];

/** The specs of every case: the core cases, and each adapter case in each of its adapters. */
async function allSpecs(): Promise<CaseSpec[]> {
  const { caseSpecs, routeSpec, ROUTE_CASES } = await import('./browser-checks.ts');
  return [
    ...CORE_CASES.map((c) => c.spec),
    ...COMMAND_CASES.flatMap((c) => ADAPTERS.flatMap((a) => caseSpecs(c, a))),
    ...ROUTE_CASES.flatMap((c) =>
      ADAPTERS.filter((a) => c.subjects[a]).map((a) => routeSpec(c, a))
    ),
  ];
}

/** A real editor with some members replaced: a fault of this test only. */
function faulty(patch: (editor: XlsxEditorInstance) => Partial<XlsxEditorInstance>): MakeEditor {
  return (options) => {
    const editor = createXlsxEditor(options);
    const over = patch(editor) as Record<PropertyKey, unknown>;
    return new Proxy(editor, {
      get: (target, key) => {
        if (Object.hasOwn(over, key)) return over[key];
        const value = Reflect.get(target, key, target) as unknown;
        return typeof value === 'function' ? value.bind(target) : value;
      },
    });
  };
}

/** The outcome of each core check of `checks` with the editor of `make`. */
async function outcomes(make: MakeEditor, ...checks: string[]) {
  const runs = await runCases(
    CORE_CASES.filter((c) => checks.includes(c.spec.check)),
    make
  );
  expect(runs).toHaveLength(checks.length);
  return Object.fromEntries(runs.map((r) => [r.spec.check, outcomeOf(r.spec, r.seen)]));
}

describe('the subject list', () => {
  test('each listed subject is in the working inventory with the listed adapters and states', () => {
    const now = inventorySubjects(head());
    expect(COMMAND_SUBJECTS).toHaveLength(68);
    for (const s of COMMAND_SUBJECTS) {
      const found = now.get(s.id);
      expect(found?.kind).toBe(s.kind);
      expect([...found!.adapters].sort()).toEqual([...s.adapters].sort());
      expect([...found!.states].sort()).toEqual([...s.states].sort());
    }
  }, 60_000);

  test('every required adapter and state pair has a case, and each site has a control', async () => {
    const specs = await allSpecs();
    for (const [key, s] of Object.entries(S))
      for (const a of s.adapters)
        for (const st of s.states)
          expect(specs.some((p) => p.subject === key && p.adapter === a && p.state === st)).toBe(
            true
          );
    for (const site of ['menu', 'toolbar', 'hook'] as const)
      expect(COMMAND_CASES.some((c) => c.site === site && c.role === 'control')).toBe(true);
    // Each check ID is prefixed and appears once per subject; no expected code is a fault code.
    const keys = specs.map((p) => `${p.check}|${p.subject}`);
    expect(new Set(keys).size).toBe(keys.length);
    for (const p of specs) expect(p.check).toMatch(/^commands\.(core|react|vue)\.[a-z0-9.-]+$/);
    for (const p of specs) expect(p.expected).not.toMatch(/^(incomplete|mismatch)/);
    // A core case runs a core subject, and an adapter case an adapter subject.
    for (const p of specs) expect(isCore(S[p.subject])).toBe(p.adapter === 'core');
    expect(specs.some((p) => p.adapter === 'core' && p.role === 'control')).toBe(true);
    // Every case of a site runs at least one subject in each adapter.
    for (const c of COMMAND_CASES)
      for (const a of ADAPTERS) expect(subjectsOf(a, c.site, c.readers).length).toBeGreaterThan(0);
  });

  test('every inactive case and every save key case requires zero reads of both readers', () => {
    for (const c of COMMAND_CASES) {
      if (c.state !== 'inactive' && c.site === 'hook') continue;
      expect(c.want['stateReads']).toBe(0);
      expect(c.want['styleReads']).toBe(0);
    }
    // A positive case proves that each counter counts, so a zero is not a broken counter.
    for (const field of ['commands', 'stateReads', 'styleReads'])
      expect(
        COMMAND_CASES.some((c) => c.role === 'positive' && Number(c.want[field] ?? 0) > 0)
      ).toBe(true);
  });
});

describe('the core checks', () => {
  test('every core case observes its expected outcome on the real editor', async () => {
    const runs = await runCases(CORE_CASES);
    expect(runs.map((r) => [r.spec.check, outcomeOf(r.spec, r.seen)])).toEqual(
      CORE_CASES.map((c) => [c.spec.check, c.spec.expected])
    );
  }, 60_000);

  test('runChecks without the browser verifies each core subject and no adapter subject', async () => {
    const { records, errors } = await runChecks(head(), false);
    expect(errors).toEqual([]);
    const ids = new Set(records.map((r) => r.subject.id));
    for (const s of COMMAND_SUBJECTS) expect(ids.has(s.id)).toBe(isCore(s));
    for (const r of records) {
      expect(r.actual).toBe(r.expected);
      expect(r.adapter).toBe('core');
      expect(r.fingerprint).toBe(inventorySubjects(head()).get(r.subject.id)!.fingerprint);
    }
    // No path, workbook value or other dynamic text in a record.
    expect(JSON.stringify(records)).not.toContain('/home');
  }, 60_000);
});

describe('core fault controls', () => {
  test('a save that commits in its own command lets a listener change its target', async () => {
    // The fault: the commit is a command of its own, so the listener closes the workbook before
    // the save reads it. The command boundary keeps the commit inside the save.
    const got = await outcomes(
      faulty((e) => ({
        save: () => {
          e.commitEdit();
          return e.save();
        },
        saveInTasks: () => {
          e.commitEdit();
          return e.saveInTasks();
        },
      })),
      'commands.core.save.one-notice-after-commit',
      'commands.core.save-in-tasks.one-notice-after-commit'
    );
    for (const outcome of Object.values(got)) expect(outcome).toMatch(/^mismatch\./);
  }, 60_000);

  test('a save that drops the open edit fails its check', async () => {
    const got = await outcomes(
      faulty((e) => ({
        save: () => {
          e.cancelEdit();
          return e.save();
        },
      })),
      'commands.core.save.draft-waits'
    );
    expect(got['commands.core.save.draft-waits']).toMatch(/^mismatch\./);
  }, 60_000);

  test('a toolbar command outside the command boundary is heard twice', async () => {
    // The fault: the toolbar runs on a wrapper that its boundary does not know, and the format
    // commits the open edit in a command of its own: two commands, two notices.
    const got = await outcomes(
      faulty((e) => ({
        applyFormat: (patch) => {
          e.commitEdit();
          return e.applyFormat(patch);
        },
      })),
      'commands.core.toolbar.commit-and-format-once'
    );
    expect(got['commands.core.toolbar.commit-and-format-once']).toBe('mismatch.notices');
  }, 60_000);

  test('a listener that stays attached after detach, and one that hears a destroyed editor, fail', async () => {
    // The fault: `detach` and `destroy` keep the surface: the old scroller still moves the cell.
    const got = await outcomes(
      faulty(() => ({ detach: () => undefined, destroy: () => undefined })),
      'commands.core.grid-event.detached-silent',
      'commands.core.grid-event.destroyed-silent'
    );
    for (const outcome of Object.values(got)) expect(outcome).toMatch(/^mismatch\./);
  }, 60_000);

  test('a destroy that keeps, closes or drops the open edit, or keeps the workbook, fails', async () => {
    const checks = [
      'commands.core.destroy.saves-last-edit',
      'commands.core.destroy.drops-composing',
      'commands.core.destroy.running-load-opens-nothing',
    ];
    // The fault: `destroy` does nothing, so no listener hears the edit, the workbook stays, and
    // the running load opens its workbook.
    const kept = await outcomes(
      faulty(() => ({ destroy: () => undefined })),
      ...checks
    );
    for (const check of checks) expect(kept[check]).toMatch(/^mismatch\./);
    // The faults: the workbook closes, or the edit is cancelled, before the destroy. The listener
    // hears no edit to save.
    const closed = await outcomes(
      faulty((e) => ({
        destroy: () => {
          e.close();
          e.destroy();
        },
      })),
      checks[0]!
    );
    const cancelled = await outcomes(
      faulty((e) => ({
        destroy: () => {
          e.cancelEdit();
          e.destroy();
        },
      })),
      checks[0]!,
      checks[1]!
    );
    expect(closed[checks[0]!]).toMatch(/^mismatch\./);
    expect(cancelled[checks[0]!]).toMatch(/^mismatch\./);
    expect(cancelled[checks[1]!]).toMatch(/^mismatch\./);
  }, 60_000);

  test('an editor that throws observes nothing, and a missing field is incomplete', async () => {
    const got = await outcomes(
      faulty(() => ({
        load: () => {
          throw new Error('fault');
        },
      })),
      'commands.core.store-change.sheet-shows'
    );
    expect(got['commands.core.store-change.sheet-shows']).toBe('incomplete');
    const spec = CORE_CASES[0]!.spec;
    const { began: _, ...partial } = spec.want;
    expect(outcomeOf(spec, partial)).toBe('incomplete');
  });
});

describe('the read counters', () => {
  test('each anchor occurs once in the command module, and the served text wraps each', () => {
    const source = readFileSync(COMMANDS_SOURCE, 'utf8');
    expect(anchorErrors(source)).toEqual([]);
    const served = instrument(source);
    for (const a of ANCHORS) expect(served.split(a.to).length - 1).toBe(1);
    // One call for each anchor, and one declaration of the probe hook.
    expect(served.split('__commandRead(').length - 1).toBe(ANCHORS.length);
    expect(served.split('function __commandRead<T>(').length - 1).toBe(1);
    // Only the anchors change: the rest of the module is served as it is.
    expect(served.startsWith(source.slice(0, source.indexOf(ANCHORS[0]!.from)))).toBe(true);
  });

  test('a moved or repeated read refuses the run, and never counts zero', () => {
    const source = readFileSync(COMMANDS_SOURCE, 'utf8');
    const moved = source.replace(ANCHORS[2]!.from, 'new Map<number, string>()');
    expect(anchorErrors(moved)).toEqual(['commands: instrument-anchor-styles']);
    expect(() => instrument(moved)).toThrow('instrument-anchor');
    const twice = source + `\n// ${ANCHORS[1]!.from}\n`;
    expect(anchorErrors(twice)).toEqual(['commands: instrument-anchor-state']);
  });
});

describe('the dedicated ports', () => {
  test('the ports are above 5620 and differ, and a port in use reads as busy', async () => {
    const { PORTS, portFree } = await import('./browser-checks.ts');
    expect(PORTS.react).toBeGreaterThan(5620);
    expect(PORTS.vue).toBeGreaterThan(5620);
    expect(PORTS.react).not.toBe(PORTS.vue);
    // A listener of this test on a port that the system picks: no fixed port is taken.
    const busy = createServer();
    await new Promise<void>((resolve) => busy.listen({ host: '127.0.0.1', port: 0 }, resolve));
    const address = busy.address();
    try {
      expect(typeof address === 'object' && address !== null).toBe(true);
      expect(await portFree((address as { port: number }).port)).toBe(false);
    } finally {
      await new Promise<void>((resolve) => busy.close(() => resolve()));
    }
  });
});

describe('the record binding', () => {
  test('a failed observation fails its record and the subject; a missing run leaves it unverified', async () => {
    const specs = await allSpecs();
    const passing = specs.map((spec) => ({ spec, seen: { ...spec.want } }));
    const ok = evidenceOf(head(), passing, true);
    expect(ok.errors).toEqual([]);
    expect(new Set(ok.records.map((r) => r.subject.id)).size).toBe(68);
    expect(JSON.stringify(ok.records)).not.toContain('/home');
    const [first, ...rest] = passing;
    const failed = evidenceOf(head(), [{ spec: first!.spec, seen: null }, ...rest], true);
    expect(failed.errors).toContain(`commands: ${first!.spec.check} incomplete`);
    expect(failed.errors).toContain(`commands: subject ${first!.spec.subject} unverified`);
    // Without the active cases, every subject lacks a required state.
    const missing = evidenceOf(
      head(),
      passing.filter((r) => !['active', 'editable'].includes(r.spec.state)),
      true
    );
    expect(missing.errors.filter((e) => e.endsWith('unverified'))).toHaveLength(68);
  });

  test('a subject that is missing or changed its states gives an error and no record', async () => {
    // A consumer subject: the fault removes it from the consumers of the inventory.
    const spec = (await allSpecs()).find((p) => S[p.subject].kind === 'consumer');
    const now = head();
    const moved = { ...now, consumers: now.consumers.filter((c) => c.id !== S[spec!.subject].id) };
    expect(bindRecords(moved, [{ spec: spec!, seen: spec!.want }])).toEqual({
      records: [],
      errors: [`commands: ${spec!.check} subject-missing`],
    });
    const changed = {
      ...now,
      consumers: now.consumers.map((c) =>
        c.id === S[spec!.subject].id ? { ...c, states: ['active' as const] } : c
      ),
    };
    expect(bindRecords(changed, [{ spec: spec!, seen: spec!.want }]).errors).toEqual([
      `commands: ${spec!.check} subject-changed`,
    ]);
  });

  test('the input digest follows the bytes, the state and the case input', async () => {
    const [spec] = await allSpecs();
    const d = inputDigest(spec!);
    expect(inputDigest({ ...spec!, books: ['redefined'] })).not.toBe(d);
    expect(inputDigest({ ...spec!, state: 'inactive' })).not.toBe(d);
    expect(inputDigest({ ...spec!, input: { steps: [] } })).not.toBe(d);
  });
});

const BROWSER = process.env['XLSX_COMMAND_CHECKS_BROWSER'] === '1';

const named = (name: string): CommandCase => COMMAND_CASES.find((c) => c.name === name)!;

describe.skipIf(!BROWSER)('the browser checks', () => {
  test('every case observes its expected outcome, and runChecks verifies every subject', async () => {
    const { runs, errors } = await (await import('./browser-checks.ts')).runCommandCases();
    expect(errors).toEqual([]);
    expect(runs.map((r) => [r.spec.check, outcomeOf(r.spec, r.seen)])).toEqual(
      runs.map((r) => [r.spec.check, r.spec.expected])
    );
    const out = evidenceOf(head(), [...(await runCases(CORE_CASES)), ...runs], true);
    expect(out.errors).toEqual([]);
    expect(new Set(out.records.map((r) => r.subject.id)).size).toBe(68);
  }, 600_000);

  test('an adapter beside the other observes what it observes alone', async () => {
    const { ROUTE_CASES, runCommandCases } = await import('./browser-checks.ts');
    // What two pages of one browser could share: the keyboard, the browser's clipboard (the copy
    // key), the stub of the page's clipboard, the file chooser, the input method and the counters.
    const names = [
      'paste.menubar.keeps-focus',
      'paste.menubar.stale-copy-escape',
      'cut.toolbar.paste-while-write-runs',
      'file.open.menubar.opens-picked',
      'cell-editor.composition-start',
    ];
    // Compare the same load in each run. Keep the unmodified file read in the full suite.
    const routes = ROUTE_CASES.filter((c) => names.includes(c.name)).map((c) =>
      c.name === 'file.open.menubar.opens-picked' ? { ...c, paintWhileOpening: true } : c
    );
    expect(routes).toHaveLength(names.length);
    const cases = [named('menu.save-key.saves'), named('hook.percent-redefined')];
    const react = await runCommandCases(cases, ['react'], 'none', routes);
    const vue = await runCommandCases(cases, ['vue'], 'none', routes);
    // The adapter that is named twice runs again after its first turn, on the same port.
    const both = await runCommandCases(cases, ['vue', 'react', 'vue'], 'none', routes);
    for (const { runs, errors } of [react, vue, both]) {
      expect(errors).toEqual([]);
      for (const r of runs) expect(outcomeOf(r.spec, r.seen)).toBe(r.spec.expected);
    }
    expect(both.runs).toEqual([...vue.runs, ...react.runs, ...vue.runs]);
  }, 300_000);

  test('a stub of either read fails the check of that read', async () => {
    const { runCommandCases } = await import('./browser-checks.ts');
    // The workbook's number formats read as none: the pick writes the built-in id.
    const styles = await runCommandCases(
      [named('hook.percent-redefined')],
      ADAPTERS,
      'styles-empty',
      []
    );
    // The list state reads as enabled in view mode: the pick is kept, not refused.
    const state = await runCommandCases(
      [named('hook.kept-pick-view')],
      ADAPTERS,
      'state-enabled',
      []
    );
    for (const { runs, errors } of [styles, state]) {
      expect(errors).toEqual([]);
      expect(runs).toHaveLength(2);
      for (const r of runs) expect(outcomeOf(r.spec, r.seen)).toMatch(/^mismatch\./);
    }
  }, 300_000);

  test('a case that leaves out the command or adds one fails', async () => {
    const { runCommandCases } = await import('./browser-checks.ts');
    const saves = named('menu.save-key.saves');
    const idle = named('toolbar.save-key.idle');
    const hookIdle = named('hook.idle');
    const faults: CommandCase[] = [
      // No save key: nothing reaches `onSave`.
      { ...saves, steps: saves.steps.filter((s) => s.k !== 'press') },
      // The save key in the idle case: a command runs.
      {
        ...idle,
        steps: [...idle.steps.slice(0, -1), { k: 'press', key: 'Control+s' }, idle.steps.at(-1)!],
      },
      // A pick in the idle case of the hook: both readers are read.
      { ...hookIdle, steps: [...hookIdle.steps, { k: 'execute', value: 'percent' }] },
    ];
    const { runs, errors } = await runCommandCases(faults, ADAPTERS, 'none', []);
    expect(errors).toEqual([]);
    const checks = new Set(runs.map((r) => r.spec.check));
    expect(checks.size).toBe(6);
    for (const r of runs) expect(outcomeOf(r.spec, r.seen)).toMatch(/^mismatch\./);
  }, 300_000);
  test('a route case without its change, or with the write ended early, fails', async () => {
    const { ROUTE_CASES, runCommandCases } = await import('./browser-checks.ts');
    const route = (name: string): RouteCase => ROUTE_CASES.find((c) => c.name === name)!;
    const stale = route('paste.menubar.stale-selection');
    const cut = route('cut.menubar.after-paste-press');
    const mode = route('paste.toolbar.stale-mode-round-trip');
    const escape = route('paste.menubar.stale-copy-escape');
    const running = route('cut.toolbar.paste-while-write-runs');
    const early = running.steps.filter((s) => !(s.k === 'clip' && s.op === 'end-writes'));
    const faults: RouteCase[] = [
      // The selection stays while the read waits: the paste lands, and the refusal is absent.
      { ...stale, steps: stale.steps.filter((s) => s.k !== 'editor') },
      // No cut after the press: the paste lands, so the control cannot pass without the cut.
      { ...cut, steps: cut.steps.filter((s) => !(s.k === 'click' && s.slot === 'edit.cut')) },
      // No mode change: the paste lands. The results of the removed steps are not read.
      {
        ...mode,
        steps: mode.steps.filter((s) => s.k !== 'editor'),
        want: Object.fromEntries(
          Object.entries(mode.want).filter(([k]) => k !== 'view' && k !== 'edit')
        ),
      },
      // No copy and Escape: the paste lands.
      { ...escape, steps: escape.steps.filter((s) => s.k !== 'press') },
      // The write ends before the paste: the paste takes the cut and moves its cell.
      {
        ...running,
        steps: [
          ...early.slice(0, 4),
          { k: 'clip', op: 'end-writes', as: 'ended' },
          ...early.slice(4),
        ],
      },
    ];
    const { runs, errors } = await runCommandCases([], ADAPTERS, 'none', faults);
    expect(errors).toEqual([]);
    expect(runs).toHaveLength(10);
    for (const r of runs) expect(outcomeOf(r.spec, r.seen)).toMatch(/^mismatch\./);
  }, 300_000);

  test('a destroy case without its edit, without its destroy, or with an edit added fails', async () => {
    const { ROUTE_CASES, runCommandCases } = await import('./browser-checks.ts');
    const route = (name: string): RouteCase => ROUTE_CASES.find((c) => c.name === name)!;
    const direct = route('destroy.direct-saves-last-edit');
    const unmount = route('destroy.unmount-saves-last-edit');
    const silent = route('destroy.direct-no-edit-silent');
    const faults: RouteCase[] = [
      // No typed edit: the listener hears nothing to save.
      { ...direct, steps: direct.steps.filter((s) => s.k !== 'press') },
      // No unmount: the workbook stays open, with its edit. The removed step's result is not read.
      {
        ...unmount,
        steps: unmount.steps.filter((s) => s.k !== 'unmount'),
        want: Object.fromEntries(Object.entries(unmount.want).filter(([k]) => k !== 'unmounted')),
      },
      // An edit before the destroy: the control is not silent.
      { ...silent, steps: [silent.steps[0]!, { k: 'press', key: '7' }, ...silent.steps.slice(1)] },
    ];
    const { runs, errors } = await runCommandCases([], ADAPTERS, 'none', faults);
    expect(errors).toEqual([]);
    expect(runs).toHaveLength(6);
    for (const r of runs) expect(outcomeOf(r.spec, r.seen)).toMatch(/^mismatch\./);
  }, 300_000);
});
