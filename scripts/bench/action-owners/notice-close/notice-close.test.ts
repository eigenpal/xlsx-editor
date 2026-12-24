// The notice close button checks without a browser: the core checks run, the inventory lists each
// route as this owner covers it, each route has a case in each state, each control has an exact
// result of its own, and the mapping of a run refuses every incomplete or wrong row. The browser
// run itself is `run.ts`.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import en from '../../../../packages/i18n/en.json';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { statusSlice, statusView } from '../../../../packages/core/src/editor/chrome-status.ts';
import { englishText } from '../../../../packages/core/src/editor/english.ts';
import { ActionHarness } from '../../action-cases/harness.ts';
import { subjectsOf, verify, type Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import {
  ADAPTERS,
  ALL_CASES,
  API_ROUTE,
  CONTROLS,
  NOTICES,
  ROUTE_CASES,
  SITES,
  expectedOf,
  faultOf,
  flowOf,
  inputDigest,
  noticeWorkbook,
  routeOf,
  type NoticeAdapter,
  type Observation,
} from './cases.ts';
import { CORE_CHECKS, runCoreChecks, type CoreRow } from './core-cases.ts';
import {
  pageCode,
  recordsOfCore,
  recordsOfRun,
  runChecks,
  siteErrors,
  type Checked,
} from './index.ts';
import { argumentsOf, cellChanges } from './run.ts';

let head: Inventory;
beforeAll(() => {
  head = diskInventory(join(import.meta.dir, '../../../..'));
}, 60_000);

const without = (id: string): Inventory => ({
  ...head,
  routes: head.routes.filter((r) => r.id !== id),
});

/** A run output whose every row shows its exact observation, as a correct run gives. */
const goodRun = (adapter: NoticeAdapter) => ({
  schema: 1,
  adapter,
  rows: ALL_CASES.map((k) => ({
    check: k.check,
    state: k.state,
    inputDigest: inputDigest(adapter, k),
    observation: { ...(faultOf(k) ?? expectedOf(k)) } as Observation,
    error: null as string | null,
  })),
});

describe('the sites and the cases', () => {
  test('the inventory lists each route, and a missing or changed route is an error', () => {
    expect(siteErrors(head).errors).toEqual([]);
    for (const { id, label } of SITES) {
      const error = `notice-close.site ${label}: missing, or other adapters or states`;
      expect(siteErrors(without(id)).errors).toEqual([error]);
      const changed = {
        ...head,
        routes: head.routes.map((r) =>
          r.id === id ? { ...r, states: ['protected' as const] } : r
        ),
      };
      expect(siteErrors(changed).errors).toEqual([error]);
    }
  });

  test('each check has its own name, and each control another result than its route', () => {
    expect(new Set(ALL_CASES.map((k) => k.check)).size).toBe(ALL_CASES.length);
    for (const { k } of CONTROLS) expect(pageCode(faultOf(k)!)).not.toBe(pageCode(expectedOf(k)));
    // The press and the click are separate: a held press closes nothing, and Enter sends no press.
    for (const k of ROUTE_CASES) {
      const { clicks, mousedowns, gestureNotifications } = expectedOf(k);
      const { route, gesture } = flowOf(k);
      expect([clicks, gestureNotifications]).toEqual(route === 'press' ? [0, 0] : [1, 1]);
      expect(mousedowns).toBe(gesture === 'enter' ? 0 : 1);
    }
  });

  test('the names of the buttons are those of the catalog', () => {
    expect<string>(NOTICES.steps.label).toBe(en.status.insertSteps.close);
    expect<string>(NOTICES.below.label).toBe(en.status.rowsBelowFilter.close);
  });

  test('the texts of the notices are those of the editor, each one alone and both together', async () => {
    const { steps, below } = NOTICES;
    // The page finds a notice by its whole text, so an old text here stops the browser run.
    for (const [refused, amount, texts] of [
      [true, false, [steps.text]],
      [false, true, [below.text]],
      [true, true, [steps.text, below.text]],
    ] as const) {
      const h = await ActionHarness.create();
      try {
        await h.open(noticeWorkbook());
        h.editor.select({ row: 3, col: 0 });
        if (refused) expect(h.editor.insertRows().ok).toBe(false);
        if (amount) h.commit({ row: 5, col: 2 }, '500');
        h.editor.select({ row: 2, col: 1 });
        const view = statusView(statusSlice(h.editor.snapshot()), false, englishText);
        if (view.kind !== 'strip') throw new Error(view.kind);
        const own = view.notices.filter(
          (n) => n.on && (n.id === 'insertSteps' || n.id === 'rowsBelowFilter')
        );
        expect<unknown>(own.map((n) => n.text)).toEqual(texts);
        // View mode has no step.
        expect(h.editor.setMode('view')).toBe(true);
        const viewed = statusView(statusSlice(h.editor.snapshot()), false, englishText);
        if (viewed.kind !== 'strip') throw new Error(viewed.kind);
        const read = viewed.notices.filter((n) => n.on && n.close).map((n) => n.text);
        expect<unknown>(read).toEqual(amount ? [below.viewText] : []);
      } finally {
        await h.close();
      }
    }
  });

  test('the input digest covers the adapter, the case and the bytes', () => {
    const [a, b] = ROUTE_CASES;
    const all = [
      inputDigest('react', a!),
      inputDigest('vue', a!),
      inputDigest('react', b!),
      inputDigest('react', a!, new Uint8Array([1])),
    ];
    expect(new Set(all).size).toBe(all.length);
    expect(inputDigest('react', a!)).toBe(all[0]!);
  });

  test('the command line takes one adapter and an optional port', () => {
    expect(argumentsOf(['--adapter', 'vue'])).toEqual({ adapter: 'vue' });
    expect(argumentsOf(['--adapter', 'react', '--port', '6001'])).toEqual({
      adapter: 'react',
      port: 6001,
    });
    for (const argv of [[], ['--adapter', 'other'], ['--adapter', 'vue', '--port', '80']])
      expect(argumentsOf(argv)).toBeNull();
  });
});

test('the saved cells give each change, a cleared cell and any other content', () => {
  const book = (cells: string[]) => buildXlsx({ sheets: [{ name: 'S', rows: row(1, cells) }] });
  const before = book([c('A1', 1), c('B1', 2), c('C1', 3)]);
  const after = book([c('A1', 1), c('C1', 0, { f: '1+2' }), c('D1', 4)]);
  expect(cellChanges(before, after)).toBe('B1= C1=? D1=4');
  expect(cellChanges(noticeWorkbook(), noticeWorkbook())).toBe('');
});

describe('the core checks', () => {
  let rows: CoreRow[];
  let run: Checked;
  beforeAll(async () => {
    rows = await runCoreChecks();
    run = await runChecks(head, false);
  }, 120_000);

  test('verify the route without a browser, and claim nothing for an adapter', () => {
    expect(rows.map((r) => r.actual)).toEqual(CORE_CHECKS.map((k) => k.expected));
    expect(run.errors).toEqual([]);
    expect(run.records.map((r) => [r.subject.id, r.adapter])).toEqual(
      CORE_CHECKS.map(() => [API_ROUTE, 'core'])
    );
    expect(verify(subjectsOf(head).get(API_ROUTE)!, run.records).state).toBe('verified');
  });

  test('a fault that changes nothing, a wrong or missing result, and a lost route each fail', () => {
    const [first, ...rest] = rows;
    const errorsOf = (r: CoreRow) => recordsOfCore(head, [r, ...rest]).errors;
    const { check, expected } = first!.check;
    expect(errorsOf({ ...first!, actual: 'other' })).toEqual([`${check}: outcome is not verified`]);
    expect(errorsOf({ ...first!, actual: undefined })).toEqual([
      `${check}: outcome is not verified`,
    ]);
    for (const none of [expected, undefined])
      expect(errorsOf({ ...first!, faults: { ...first!.faults, other: none } })).toEqual([
        `${check}: control undetected other`,
      ]);
    expect(recordsOfCore(without(API_ROUTE), rows).records).toEqual([]);
  });
});

describe('the mapping of a run', () => {
  test('gives one verified record for each route case, and none for a control', () => {
    for (const adapter of ADAPTERS) {
      const { records, errors } = recordsOfRun(head, adapter, goodRun(adapter));
      expect(errors).toEqual([]);
      expect(records.map((r) => [r.check, r.subject.id])).toEqual(
        ROUTE_CASES.map((k) => [k.check, routeOf(adapter, flowOf(k).route)])
      );
      for (const route of ['press', 'close'] as const) {
        const id = routeOf(adapter, route);
        const own = records.filter((r) => r.subject.id === id);
        expect(verify(subjectsOf(head).get(id)!, own)).toMatchObject({
          state: 'verified',
          missing: [],
        });
        // One handler gives no evidence for the other one.
        const { records: rest } = recordsOfRun(without(id), adapter, goodRun(adapter));
        expect(rest).toEqual(records.filter((r) => r.subject.id !== id));
      }
    }
  });

  test('refuses a wrong field of any row, and gives no record', () => {
    const wrong = (o: Observation, name: keyof Observation) => {
      const v = o[name];
      const next = typeof v === 'number' ? v + 1 : typeof v === 'string' ? `${v}x` : !v;
      // A null holder takes a text, as every other holder.
      return { ...o, [name]: name === 'held' && v === null ? 'grid' : next };
    };
    for (const [i, k] of ALL_CASES.entries())
      for (const name of Object.keys(expectedOf(k)) as (keyof Observation)[]) {
        const run = goodRun('vue');
        run.rows[i]!.observation = wrong(run.rows[i]!.observation, name);
        const { records, errors } = recordsOfRun(head, 'vue', run);
        expect([k.check, name, records.length, errors.length]).toEqual([k.check, name, 0, 1]);
      }
  });

  test('refuses another shape, order, input or adapter, and a row that did not run', () => {
    const cases: [string, (run: ReturnType<typeof goodRun>) => unknown][] = [
      ['shape', () => null],
      ['schema', (r) => ({ ...r, adapter: 'vue' })],
      ['row-count', (r) => ({ ...r, rows: r.rows.slice(1) })],
      ['row-shape', (r) => ({ ...r, rows: [...r.rows].reverse() })],
      ['input-digest', (r) => ((r.rows[0]!.inputDigest = '0'), r)],
      ['did not run', (r) => ((r.rows[0]!.error = 'case-error'), r)],
      ['observation-shape', (r) => (Object.assign(r.rows[0]!.observation, { more: 1 }), r)],
    ];
    for (const [code, change] of cases) {
      const { records, errors } = recordsOfRun(head, 'react', change(goodRun('react')));
      expect(records).toEqual([]);
      expect(errors.join()).toContain(code);
    }
  });
});
