// The grid double-click checks without a browser: the inventory lists each route as the owner
// covers it, each flow has a case in each state, each control has an exact result of its own, the
// saved cells come from an independent reader, and the mapping of a run refuses every
// incomplete, wrong or contradictory row. The browser run itself is `run.ts`.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import {
  buildInventory,
  subjectsOf,
  verify,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import {
  ADAPTERS,
  ALL_CASES,
  CONTROL_CASES,
  FLOWS,
  ROUTES,
  ROUTE_CASES,
  STATES,
  cellsText,
  clickWorkbook,
  expectedOf,
  faultOf,
  inputDigest,
  type ClickAdapter,
  type Observation,
} from './cases.ts';
import { outcomeCode, recordsOfRun, runChecks, siteErrors } from './index.ts';
import {
  BUTTON_CASES,
  BUTTON_SITES,
  buttonRecords,
  runButton,
  type ButtonSite,
} from './details-adapters.ts';
import {
  DETAILS_CASES,
  DETAILS_CONTROLS,
  DETAILS_SITES,
  detailsRecords,
  observeDetails,
} from './details.ts';
import { HOLD_CASES, HOLD_CONTROL, holdRecords, observeHold } from './hold.ts';
import { REFUSAL_CASES, REFUSAL_SITES, refusalRecords, runRefusals } from './lift-adapters.ts';
import { LIFT_CASES, LIFT_CONTROL, LIFT_SITES, liftRecords, observeLift } from './lift.ts';
import { argumentsOf, savedCells } from './run.ts';
import { SERIES_CASES, SERIES_SITE, runSeries, seriesRecords } from './series.ts';

let head: Inventory;
beforeAll(() => {
  head = buildInventory(workingTree(join(import.meta.dir, '../../../..')));
});

const BYTES = clickWorkbook();
/** A run output whose every row shows its exact observation, as a correct run gives. */
const goodRun = (adapter: ClickAdapter) => ({
  schema: 1,
  adapter,
  rows: ALL_CASES.map((k) => ({
    check: k.check,
    state: k.state,
    inputDigest: inputDigest(adapter, k, BYTES),
    observation: faultOf(k) ?? expectedOf(k),
    error: null as string | null,
  })),
});

describe('the site and the cases', () => {
  test('the inventory lists each route, and a missing route is an error', async () => {
    expect(siteErrors(head)).toEqual([]);
    const ids = new Set<string>(Object.values(ROUTES));
    expect(siteErrors({ ...head, routes: [] })).toHaveLength(ids.size);
    for (const id of ids) {
      const run = recordsOfRun(
        { ...head, routes: head.routes.filter((r) => r.id !== id) },
        'react',
        goodRun('react')
      );
      expect([run.records.length, run.errors.length]).toEqual([0, 1]);
    }
    // Without the browser, the owner claims the listeners of the status strip only.
    const { records, errors } = await runChecks(head, false);
    const checks = [holdRecords, liftRecords, detailsRecords].flatMap((run) => run(head).records);
    expect([records, errors]).toEqual([checks, []]);
  });

  test('each route has a control', () => {
    const routes = (cases: typeof ALL_CASES) => new Set(cases.map((k) => ROUTES[k.flow]));
    expect(routes(CONTROL_CASES)).toEqual(routes(ROUTE_CASES));
  });

  test('each flow has a case in each state, and each control another result than its route', () => {
    expect(ROUTE_CASES).toHaveLength(FLOWS.length * STATES.length);
    expect(new Set(ALL_CASES.map((k) => k.check)).size).toBe(ALL_CASES.length);
    for (const k of CONTROL_CASES)
      expect(outcomeCode(faultOf(k)!)).not.toBe(outcomeCode(expectedOf(k)));
    // These flows open an editor. View mode changes no byte, and nor does a press on a message.
    const edits = ['edit', 'moved', 'tap', 'covered', 'covered-third', 'moved-third'];
    for (const k of ROUTE_CASES) {
      const opens = edits.includes(k.flow) && k.state === 'editable';
      expect(expectedOf(k).opened !== null).toBe(opens);
      expect(expectedOf(k).bytesSame).toBe(k.state === 'read-only' || k.flow === 'message');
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
  });

  test('the command line takes one adapter and an optional port', () => {
    expect(argumentsOf(['--adapter', 'vue'])).toEqual({ adapter: 'vue' });
    expect(argumentsOf(['--adapter', 'vue', '--port', '6001'])).toEqual({
      adapter: 'vue',
      port: 6001,
    });
    for (const argv of [[], ['--adapter', 'other'], ['--adapter', 'vue', '--port', '80']])
      expect(argumentsOf(argv)).toBeNull();
  });
});

describe('the saved cells', () => {
  const book = (rows: string) => savedCells(buildXlsx({ sheets: [{ name: 'Data', rows }] }));

  test('hold each number, and an absent or empty cell is cleared', () => {
    expect(savedCells(clickWorkbook())).toBe(cellsText());
    expect(book(row(2, [c('A2', 201), '<c r="B2"/>']))).toStartWith('A1= B1= C1= A2=201 B2= C2=');
  });

  test('refuse a text, a formula and a cell outside the workbook', () => {
    expect(() => book(row(1, ['<c r="A1" t="str"><v>101</v></c>']))).toThrow('cell-content');
    expect(() => book(row(1, ['<c r="A1"><f>100+1</f><v>101</v></c>']))).toThrow('cell-content');
    expect(() => book(row(9, [c('A9', 1)]))).toThrow('other-cell');
  });
});

describe('the mapping of a run', () => {
  test('gives one verified record for each route case, and none for a control', () => {
    for (const adapter of ADAPTERS) {
      const { records, errors } = recordsOfRun(head, adapter, goodRun(adapter));
      expect(errors).toEqual([]);
      expect(records.map((r) => r.check)).toEqual(ROUTE_CASES.map((k) => k.check));
      for (const [i, r] of records.entries())
        expect([r.subject.id, r.actual]).toEqual([ROUTES[ROUTE_CASES[i]!.flow], r.expected]);
    }
  });

  test('refuses a wrong field of any row, and gives no record', () => {
    const wrong = (o: Observation, name: keyof Observation) => {
      const v = o[name];
      const next = typeof v === 'number' ? v + 1 : typeof v === 'boolean' ? !v : `${v ?? ''}x`;
      return { ...o, [name]: next };
    };
    for (const [i] of ALL_CASES.entries())
      for (const name of Object.keys(expectedOf(ALL_CASES[i]!)) as (keyof Observation)[]) {
        const run = goodRun('react');
        run.rows[i]!.observation = wrong(run.rows[i]!.observation, name);
        const { records, errors } = recordsOfRun(head, 'react', run);
        expect([records.length, errors.length]).toEqual([0, 1]);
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
      const run = structuredClone(goodRun('react'));
      const { records, errors } = recordsOfRun(head, 'react', change(run));
      expect(records).toEqual([]);
      expect(errors.join()).toContain(code);
    }
  });
});

describe('the held status strip', () => {
  test('the window listener ends the hold, and the control shows its loss', () => {
    for (const k of [...HOLD_CASES, HOLD_CONTROL]) expect(observeHold(k)).toEqual(k.want);
    expect(HOLD_CONTROL.want).not.toEqual(HOLD_CASES[0]!.want);
  });

  test('a wrong outcome or an unlisted site gives no record', () => {
    const wrong = holdRecords(head, (k) => ({ ...observeHold(k), listeners: 1 }));
    expect([wrong.records.length, wrong.errors.length]).toEqual([0, HOLD_CASES.length + 1]);
    expect(holdRecords({ ...head, consumers: [] }).errors).toHaveLength(1);
  });
});

describe('the refusal that stays in view', () => {
  test('each listener moves the refusal, and each control shows its loss', () => {
    for (const { event } of LIFT_SITES)
      for (const k of [...LIFT_CASES, LIFT_CONTROL]) expect(observeLift(event, k)).toEqual(k.want);
    expect(LIFT_CONTROL.want).not.toEqual(LIFT_CASES[0]!.want);
    const { records, errors } = liftRecords(head);
    expect(errors).toEqual([]);
    for (const { id } of LIFT_SITES)
      expect(verify(subjectsOf(head).get(id)!, records).state).toBe('verified');
  });

  test('a wrong outcome or an unlisted site gives no record', () => {
    const wrong = liftRecords(head, (event, k) => ({ ...observeLift(event, k), listeners: 2 }));
    const checks = LIFT_SITES.length * (LIFT_CASES.length + 1);
    expect([wrong.records.length, wrong.errors.length]).toEqual([0, checks]);
    expect(liftRecords({ ...head, consumers: [] }).errors).toHaveLength(1);
  });
});

describe('a refusal that comes and goes in an adapter', () => {
  const good = (adapter: ClickAdapter) => ({
    output: { schema: 1, adapter, rows: REFUSAL_CASES.map((k) => [k.want, k.faultWant]) },
    error: null as string | null,
  });

  test('both adapters show each result and each fault, and the routes are verified', () => {
    for (const adapter of ADAPTERS) expect(runRefusals(adapter)).toEqual(good(adapter));
    for (const k of REFUSAL_CASES) expect(k.faultWant).not.toEqual(k.want);
    const { records, errors } = refusalRecords(head, good);
    expect(errors).toEqual([]);
    for (const adapter of ADAPTERS)
      expect(verify(subjectsOf(head).get(REFUSAL_SITES[adapter])!, records).state).toBe('verified');
  }, 240_000);

  test('a wrong result, a failed child, or an unlisted site gives no record', () => {
    const wrong = refusalRecords(head, (adapter) => {
      const run = good(adapter);
      return adapter === 'react' ? { ...run, output: { ...run.output, rows: [] } } : run;
    });
    expect(wrong.errors).toEqual(['grid-double-click.refusal.react: outcome is not verified']);
    expect(wrong.records.every((r) => r.adapter === 'vue')).toBe(true);
    for (const failed of [
      refusalRecords(head, () => ({ output: null, error: 'child-status' })),
      refusalRecords({ ...head, routes: [] }, good),
    ])
      expect([failed.records.length, failed.errors.length]).toEqual([0, ADAPTERS.length]);
  });
});

describe('the document listeners of the full messages', () => {
  test('each one closes them and goes, and each control shows its loss', () => {
    for (const { event } of DETAILS_SITES)
      for (const k of [...DETAILS_CASES, ...DETAILS_CONTROLS])
        expect(observeDetails(event, k)).toEqual(k.want);
    for (const k of DETAILS_CONTROLS)
      expect(DETAILS_CASES.map((other) => other.want)).not.toContainEqual(k.want);
    const { records, errors } = detailsRecords(head);
    expect(errors).toEqual([]);
    for (const { id } of DETAILS_SITES)
      expect(verify(subjectsOf(head).get(id)!, records).state).toBe('verified');
  });

  test('a wrong outcome or an unlisted site gives no record', () => {
    const wrong = detailsRecords(head, (event, k) => ({ ...observeDetails(event, k), open: [] }));
    const checks = DETAILS_SITES.length * (DETAILS_CASES.length + DETAILS_CONTROLS.length);
    expect([wrong.records.length, wrong.errors.length]).toEqual([0, checks]);
    expect(detailsRecords({ ...head, consumers: [] }).errors).toHaveLength(1);
  });
});

describe('the button of the full messages in an adapter', () => {
  const good = (adapter: ClickAdapter) => ({
    output: { schema: 1, adapter, rows: BUTTON_CASES.map((k) => [k.want, k.faultWant]) },
    error: null as string | null,
  });

  test('both adapters show each result and each fault, and every site is verified', () => {
    for (const adapter of ADAPTERS) expect(runButton(adapter)).toEqual(good(adapter));
    const { records, errors } = buttonRecords(head, good);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(ADAPTERS.length * BUTTON_CASES.length);
    expect(new Set(records.map((r) => r.inputDigest)).size).toBe(records.length);
    for (const { id } of Object.values(BUTTON_SITES))
      expect(verify(subjectsOf(head).get(id)!, records).state).toBe('verified');
  }, 240_000);

  test('each step has a result, and each fault another one than its case', () => {
    for (const k of BUTTON_CASES) {
      expect(k.faultWant).not.toEqual(k.want);
      expect([k.want.length, k.faultWant.length]).toEqual([k.steps.length, k.steps.length]);
    }
    for (const site of Object.keys(BUTTON_SITES) as ButtonSite[]) {
      const states = BUTTON_CASES.filter((k) => k.site === site).map((k) => k.state);
      expect([...new Set(states)]).toEqual([...BUTTON_SITES[site].states]);
    }
  });

  test('a wrong result, a fault with no effect, or a failed child gives no record', () => {
    const { rows } = good('react').output;
    const wrong = BUTTON_CASES.flatMap(({ want, faultWant }, i) =>
      [faultWant, want].map((o) => rows.map((r, at) => (at === i ? [o, o] : r)))
    );
    for (const other of [...wrong, rows.slice(1), []]) {
      const { records, errors } = buttonRecords(head, (adapter) => {
        const run = good(adapter);
        return adapter === 'react' ? { ...run, output: { ...run.output, rows: other } } : run;
      });
      expect(errors).toEqual(['grid-double-click.message-details.react: outcome is not verified']);
      expect(records.every((r) => r.adapter === 'vue')).toBe(true);
    }
    const failed = buttonRecords(head, () => ({ output: null, error: 'child-status' }));
    expect([failed.records.length, failed.errors.length]).toEqual([0, ADAPTERS.length]);
    expect(buttonRecords({ ...head, routes: [] }, good).errors).toHaveLength(1);
  });
});

describe('the end of a series of clicks', () => {
  const good = (adapter: ClickAdapter) => ({
    output: { schema: 1, adapter, rows: SERIES_CASES.map((k) => [k.want, k.faultWant]) },
    error: null as string | null,
  });

  test('both adapters show each result and each fault, and the route is verified', () => {
    for (const adapter of ADAPTERS) expect(runSeries(adapter)).toEqual(good(adapter));
    const { records, errors } = seriesRecords(head, good);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(ADAPTERS.length * SERIES_CASES.length);
    expect(new Set(records.map((r) => r.inputDigest)).size).toBe(records.length);
    expect(verify(subjectsOf(head).get(SERIES_SITE)!, records).state).toBe('verified');
  }, 240_000);

  test('each fault has another result than its case, and so has each case of a state', () => {
    for (const k of SERIES_CASES) expect(k.faultWant).not.toEqual(k.want);
    for (const state of ['active', 'disposed']) {
      const wants = SERIES_CASES.filter((k) => k.state === state).map((k) => k.want);
      expect(new Set(wants.map((w) => JSON.stringify(w))).size).toBe(2);
    }
  });

  test('a wrong result, a fault with no effect, or a failed child gives no record', () => {
    const { rows } = good('react').output;
    const wrong = SERIES_CASES.flatMap(({ want, faultWant }, i) =>
      [faultWant, want].map((o) => rows.map((r, at) => (at === i ? [o, o] : r)))
    );
    for (const other of [...wrong, rows.slice(1), []]) {
      const { records, errors } = seriesRecords(head, (adapter) => {
        const run = good(adapter);
        return adapter === 'react' ? { ...run, output: { ...run.output, rows: other } } : run;
      });
      expect(errors).toEqual(['grid-double-click.series.react: outcome is not verified']);
      expect(records.every((r) => r.adapter === 'vue')).toBe(true);
    }
    const failed = seriesRecords(head, () => ({ output: null, error: 'child-status' }));
    expect([failed.records.length, failed.errors.length]).toEqual([0, ADAPTERS.length]);
    expect(seriesRecords({ ...head, routes: [] }, good).errors).toHaveLength(1);
  });
});
