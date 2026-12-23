// The grid double-click checks without a browser: the inventory lists the route as the owner
// covers it, each flow has a case in each state, each control has an exact result of its own, the
// saved cells come from an independent reader, and the mapping of a run refuses every
// incomplete, wrong or contradictory row. The browser run itself is `run.ts`.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { buildInventory, workingTree, type Inventory } from '../../action-inventory/index.ts';
import {
  ADAPTERS,
  ALL_CASES,
  CONTROL_CASES,
  FLOWS,
  ROUTE,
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
import { argumentsOf, savedCells } from './run.ts';

let head: Inventory;
beforeAll(() => {
  head = buildInventory(workingTree(join(import.meta.dir, '../../../..')));
});

/** A run output whose every row shows its exact observation, as a correct run gives. */
const goodRun = (adapter: ClickAdapter) => ({
  schema: 1,
  adapter,
  rows: ALL_CASES.map((k) => ({
    check: k.check,
    state: k.state,
    inputDigest: inputDigest(adapter, k),
    observation: faultOf(k) ?? expectedOf(k),
    error: null as string | null,
  })),
});

describe('the site and the cases', () => {
  test('the inventory lists the route, and a missing route is an error', async () => {
    expect(siteErrors(head)).toEqual([]);
    expect(siteErrors({ ...head, routes: [] })).toHaveLength(1);
    // Without the browser, the owner starts nothing and claims nothing.
    expect(await runChecks(head, false)).toEqual({ records: [], errors: [] });
  });

  test('each flow has a case in each state, and each control another result than its route', () => {
    expect(ROUTE_CASES).toHaveLength(FLOWS.length * STATES.length);
    expect(new Set(ALL_CASES.map((k) => k.check)).size).toBe(ALL_CASES.length);
    for (const k of CONTROL_CASES)
      expect(outcomeCode(faultOf(k)!)).not.toBe(outcomeCode(expectedOf(k)));
    // Only the edit and moved flows open an editor, and view mode changes no byte.
    for (const k of ROUTE_CASES) {
      const opens = k.flow === 'edit' || k.flow === 'moved';
      expect(expectedOf(k).opened !== null).toBe(opens && k.state === 'editable');
      expect(expectedOf(k).bytesSame).toBe(k.state === 'read-only');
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
      for (const r of records) expect([r.subject.id, r.actual]).toEqual([ROUTE, r.expected]);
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
