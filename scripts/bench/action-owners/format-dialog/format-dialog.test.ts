// The number format dialog checks without a browser: the routes are in the inventory with their
// kind, adapters and states, every route has a case in each state and every control an exact
// observation apart from the route's, the observation of saved bytes refuses each wrong result
// (permanent negative examples), the independent reader reads the generated workbook, the
// mapping of a run refuses every incomplete, wrong or contradictory row, and a failed child gives
// no record. The browser run itself is `run.ts`; `runChecks` starts it only with `browser`.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { buildInventory, workingTree, type Inventory } from '../../action-inventory/index.ts';
import { buildXlsx } from '../../../fixtures/builder.ts';
import {
  ADAPTERS,
  ALL_CASES,
  CONTROL_CASES,
  LISTED_CODE,
  ROUTE_CASES,
  SITES,
  STATES,
  TYPED_CODE,
  XF_PLAIN,
  dialogWorkbook,
  expectedOf,
  faultOf,
  inputDigest,
  routeId,
  type DialogCase,
  type Observation,
} from './cases.ts';
import { childOutput, outcomeCode, recordsOfRun, runChecks, siteErrors } from './index.ts';
import { observe, type PageFacts } from './observe.ts';
import { formatOf, readStyles } from './read.ts';

const ROOT = join(import.meta.dir, '../../../..');
let head: Inventory;

beforeAll(() => {
  head = buildInventory(workingTree(ROOT));
});

const caseOf = (check: string): DialogCase => ALL_CASES.find((k) => k.check === check)!;

/** A run output whose every row shows its exact observation, as a correct run gives. */
function goodRun(adapter: (typeof ADAPTERS)[number]) {
  return {
    schema: 1,
    adapter,
    rows: ALL_CASES.map((k) => ({
      check: k.check,
      state: k.state,
      inputDigest: inputDigest(adapter, k),
      observation: faultOf(k) ?? expectedOf(k),
      error: null,
    })),
  };
}

// ---------------------------------------------------------------- saved bytes of a case

interface Saved {
  readonly a1?: string;
  readonly b1?: string;
  /** The `x:xf` that A1 takes, as index 2. Absent: A1 keeps format 0. */
  readonly xf?: string;
  readonly numFmt166?: boolean;
  readonly format165?: string;
}

/** A saved workbook: the generated one, with the changes of `s`. */
function saved(s: Saved = {}): Uint8Array {
  const a1 = s.a1 ?? (s.xf ? '<c r="A1" s="2"><v>1234.5</v></c>' : '<c r="A1"><v>1234.5</v></c>');
  const b1 = s.b1 ?? '<c r="B1" s="1"><v>2</v></c>';
  return buildXlsx({
    sheets: [{ name: 'Data', rows: `<row r="1">${a1}${b1}</row>` }],
    styles: {
      numFmts: [
        '<numFmt numFmtId="164" formatCode="0.000"/>',
        `<numFmt numFmtId="165" formatCode="${s.format165 ?? '#,##0.0'}"/>`,
        ...(s.numFmt166 ? ['<numFmt numFmtId="166" formatCode="0.0000"/>'] : []),
      ],
      cellXfs: [
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
        ...(s.xf ? [s.xf] : []),
      ],
    },
  });
}

const XF_166 =
  '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>';
const APPLIED_166: Saved = { xf: XF_166, numFmt166: true };

/** The page facts of a correct dispatch of `k`, with `bytes` at the end and `change` applied. */
function facts(k: DialogCase, after: Uint8Array, change: Partial<PageFacts> = {}): PageFacts {
  const readOnly = k.state === 'read-only';
  return {
    before: dialogWorkbook(),
    after,
    revisionBefore: 3,
    revisionAfter: readOnly ? 3 : 4,
    changeEvents: readOnly ? 0 : 1,
    rejectionEvents: 0,
    dispatched: !readOnly,
    dialogOpen: false,
    openerEnabled: !readOnly,
    refusal: null,
    ...change,
  };
}

const sameAsExpected = (k: DialogCase, o: Observation) =>
  outcomeCode(o) === outcomeCode(expectedOf(k));

describe('format dialog sites and cases', () => {
  test('the routes are in the inventory with their kind, adapters and states', () => {
    expect(siteErrors(head)).toEqual([]);
    expect(Object.keys(SITES)).toHaveLength(4);
    for (const adapter of ADAPTERS)
      for (const flow of ['apply', 'list'] as const)
        expect(SITES[routeId(adapter, flow)]?.adapters).toEqual([adapter]);
  });

  test('every route has a case in each state, and each control an exact result of its own', () => {
    for (const flow of ['apply', 'list'] as const)
      for (const state of STATES)
        expect(ROUTE_CASES.some((k) => k.flow === flow && k.state === state)).toBe(true);
    for (const k of CONTROL_CASES) {
      const fault = faultOf(k)!;
      expect(outcomeCode(fault)).not.toBe(outcomeCode(expectedOf(k)));
      expect(fault.code).not.toBe(expectedOf(k).code);
    }
    expect(new Set(ALL_CASES.map((k) => k.check)).size).toBe(ALL_CASES.length);
  });

  test('the input digest covers the adapter, the case and the bytes', () => {
    const k = ROUTE_CASES[0]!;
    const a = inputDigest('react', k);
    expect(a).toBe(inputDigest('react', k));
    expect(a).not.toBe(inputDigest('vue', k));
    expect(a).not.toBe(inputDigest('react', ROUTE_CASES[1]!));
    expect(a).not.toBe(inputDigest('react', k, new Uint8Array([1])));
  });
});

describe('the independent reader', () => {
  test('reads the contents, the cell formats and the custom codes of the generated workbook', () => {
    const read = readStyles(dialogWorkbook());
    if (!read.ok) throw new Error('unreadable');
    expect(formatOf(read.facts, 'A1')).toEqual({ id: 0, code: null, rest: XF_PLAIN });
    expect(formatOf(read.facts, 'B1')?.code).toBe('0.000');
    expect(read.facts.cells.get('A1')?.content).toBe(JSON.stringify(['n', 'value', '1234.5']));
    expect([...read.facts.numFmts.values()]).toEqual(['0.000', LISTED_CODE]);
    expect(readStyles(new Uint8Array([1, 2, 3])).ok).toBe(false);
  });
});

describe('the observation refuses each wrong result', () => {
  const apply = caseOf('format-dialog.apply.editable');
  const list = caseOf('format-dialog.list.editable');
  const readOnly = caseOf('format-dialog.apply.read-only');

  test('a correct Apply, double click and read-only refusal equal their expectations', () => {
    expect(
      sameAsExpected(apply, observe(apply, dialogWorkbook(), facts(apply, saved(APPLIED_166))))
    ).toBe(true);
    const listed = saved({ xf: XF_166.replace('166', '165') });
    expect(sameAsExpected(list, observe(list, dialogWorkbook(), facts(list, listed)))).toBe(true);
    const same = dialogWorkbook();
    const ro = observe(readOnly, dialogWorkbook(), { ...facts(readOnly, same), before: same });
    expect(sameAsExpected(readOnly, ro)).toBe(true);
  });

  test('an Apply that changes a value, a type, a flag or another cell fails', () => {
    const wrong: [string, Saved][] = [
      ['value', { ...APPLIED_166, a1: '<c r="A1" s="2"><v>99</v></c>' }],
      ['single quoted type', { ...APPLIED_166, a1: `<c r="A1" s="2" t='str'><v>1234.5</v></c>` }],
      ['spaced type', { ...APPLIED_166, a1: '<c r="A1" s="2" t = "str"><v>1234.5</v></c>' }],
      ['inline', { ...APPLIED_166, a1: '<c r="A1" s="2"><v>1234.5</v><is/></c>' }],
      ['formula', { ...APPLIED_166, a1: '<c r="A1" s="2"><f/><v>1234.5</v></c>' }],
      ['extra value', { ...APPLIED_166, a1: '<c r="A1" s="2"><v>1234.5</v><v>99</v></c>' }],
      ['unused format', { ...APPLIED_166, format165: '0.00' }],
      ['type', { ...APPLIED_166, a1: '<c r="A1" s="2" t="str"><v>1234.5</v></c>' }],
      [
        'flag',
        { ...APPLIED_166, xf: XF_166.replace('applyNumberFormat="1"', 'applyNumberFormat="0"') },
      ],
      ['no flag', { ...APPLIED_166, xf: XF_166.replace(' applyNumberFormat="1"', '') }],
      ['font', { ...APPLIED_166, xf: XF_166.replace('fontId="0"', 'fontId="1"') }],
      ['other value', { ...APPLIED_166, b1: '<c r="B1" s="1"><v>3</v></c>' }],
      ['other format', { ...APPLIED_166, b1: '<c r="B1"><v>2</v></c>' }],
      ['other code', { xf: XF_166.replace('166', '164') }],
    ];
    for (const [, s] of wrong) {
      const o = observe(apply, dialogWorkbook(), facts(apply, saved(s)));
      expect(sameAsExpected(apply, o)).toBe(false);
      expect(o.code).not.toBe('applied');
    }
  });

  test('an extra revision or change event fails, in every state', () => {
    const extra = observe(
      apply,
      dialogWorkbook(),
      facts(apply, saved(APPLIED_166), { revisionAfter: 5, changeEvents: 2 })
    );
    expect(extra.code).toBe('duplicate');
    const same = dialogWorkbook();
    // The switch to view mode is inside the measured transition: a revision or an event of it
    // fails the read-only case, with or without a change of the bytes.
    const roFacts = { ...facts(readOnly, same), before: same };
    for (const change of [{ revisionAfter: 4 }, { changeEvents: 1 }, { rejectionEvents: 1 }]) {
      expect(
        sameAsExpected(readOnly, observe(readOnly, dialogWorkbook(), { ...roFacts, ...change }))
      ).toBe(false);
    }
    const value = saved({ a1: '<c r="A1"><v>99</v></c>' });
    expect(
      sameAsExpected(readOnly, observe(readOnly, dialogWorkbook(), facts(readOnly, value)))
    ).toBe(false);
    // A closed dialog whose opener still opens it is not the disabled state.
    expect(observe(readOnly, dialogWorkbook(), { ...roFacts, openerEnabled: true }).code).toBe(
      'closed'
    );
  });

  test('a baseline that is not the generated input fails the case', () => {
    const other = saved({ a1: '<c r="A1"><v>7</v></c>' });
    expect(() =>
      observe(apply, dialogWorkbook(), { ...facts(apply, saved(APPLIED_166)), before: other })
    ).toThrow('baseline-differs');
  });
});

describe('the mapping of a run', () => {
  test('binds each route row to its route at the current fingerprint', () => {
    for (const adapter of ADAPTERS) {
      const out = recordsOfRun(head, adapter, goodRun(adapter));
      expect(out.errors).toEqual([]);
      expect(out.records).toHaveLength(ROUTE_CASES.length);
      for (const r of out.records) {
        expect(r.adapter).toBe(adapter);
        expect(r.actual).toBe(r.expected);
      }
      const ids = new Set(out.records.map((r) => r.subject.id));
      expect(ids).toEqual(new Set([routeId(adapter, 'apply'), routeId(adapter, 'list')]));
    }
  });

  test('refuses a wrong, incomplete or contradictory row, with no path', () => {
    const run = goodRun('react');
    const edit = (i: number, change: Record<string, unknown>) => ({
      ...run,
      rows: run.rows.map((r, j) => (j === i ? { ...r, ...change } : r)),
    });
    const first = run.rows[0]!.observation;
    const cases: [unknown, string][] = [
      [edit(0, { observation: { ...first, targetNumFmtId: 165 } }), 'outcome is not verified'],
      [edit(0, { observation: { ...first, extra: 1 } }), 'observation-shape'],
      [edit(0, { observation: { ...first, openerEnabled: 'yes' } }), 'observation-shape'],
      [edit(0, { inputDigest: '0'.repeat(64) }), 'input-digest'],
      [edit(0, { error: 'page-errors', observation: null }), 'did not run'],
      [{ ...run, rows: run.rows.slice(1) }, 'row-count'],
      [{ ...run, adapter: 'vue' }, 'schema'],
      [null, 'shape'],
    ];
    // Each control with its fault's code but contradictory facts, and with the route's outcome.
    run.rows.forEach((r, i) => {
      if (!r.check.includes('.control.')) return;
      const contradictory = {
        ...r.observation,
        revisionDelta: 99,
        changeEvents: 99,
        dialogOpen: !r.observation.dialogOpen,
        targetNumFmtId: 500,
        othersFormatSame: false,
      };
      cases.push([edit(i, { observation: contradictory }), 'control undetected']);
      cases.push([edit(i, { observation: expectedOf(caseOf(r.check)) }), 'control undetected']);
    });
    for (const [output, code] of cases) {
      const out = recordsOfRun(head, 'react', output);
      expect(out.records).toEqual([]);
      expect(out.errors.join('\n')).toContain(code);
      expect(out.errors.join('\n')).not.toContain('/');
    }
  });

  test('a child that failed, ended with a status or by a signal gives no output', () => {
    const stdout = Buffer.from(JSON.stringify(goodRun('react')));
    expect(childOutput({ status: 0, signal: null, stdout }).error).toBeNull();
    const refused: [Parameters<typeof childOutput>[0], string][] = [
      [{ status: 2, signal: null, stdout }, 'child-status'],
      [{ status: 1, signal: null, stdout }, 'child-status'],
      [{ status: null, signal: 'SIGKILL', stdout }, 'child-signal'],
      [{ status: null, signal: 'SIGTERM', stdout }, 'child-signal'],
      [{ error: new Error('spawn'), status: null, signal: null, stdout }, 'child-failed'],
      [{ status: 0, signal: null, stdout: Buffer.from('{') }, 'output-not-json'],
    ];
    for (const [run, code] of refused)
      expect(childOutput(run)).toEqual({ output: null, error: code });
  });

  test('the outcome digest holds every field', () => {
    const o = expectedOf(ROUTE_CASES[0]!);
    expect(outcomeCode(o)).toMatch(/^v-[0-9a-f]{40}$/);
    for (const [name, value] of Object.entries(o)) {
      const changed =
        typeof value === 'number' ? value + 1 : typeof value === 'boolean' ? !value : `${value}x`;
      expect(outcomeCode({ ...o, [name]: changed })).not.toBe(outcomeCode(o));
    }
    expect(TYPED_CODE).not.toBe(LISTED_CODE);
  });

  test('without the browser, the run checks the sites only', async () => {
    expect(await runChecks(head, false)).toEqual({ records: [], errors: [] });
  });
});
