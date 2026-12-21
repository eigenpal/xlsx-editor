// The measured record and the case file of the calculation fixture (design D7 of the change
// `workbook-formulas`, task 1.2): the record is current and complete, each case names a valid
// expectation, each value that ECMA-376 or the design states is in the record, and each measured
// difference holds its observed value. The design value is derived independently. A stale,
// partial or malformed record fails and names the fixture.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import {
  REASON_SUBJECTS,
  isOutsideSubsetSubject,
} from '../../packages/server/src/formula-engine/reasons.ts';
import { CALC_FIXTURE, CALC_SHEETS, calcFormulaCells } from './calc-catalog.ts';
import {
  CALC_CASES,
  FUNCTION_TASKS,
  LANDED_TASKS,
  MEASURED_WORKBOOK,
  currentExpect,
  designValue,
  type CalcCase,
} from './calc-cases.ts';
import {
  CALCULATED,
  CALC_NOW_CELL,
  calcWorkbookHash,
  calculatedCell,
  calculatedRecord,
  cellProblem,
  parseMeasurements,
  parseRecord,
  recordFromLines,
  recordJson,
  type CalculatedCell,
} from './calculated.ts';

const record = calculatedRecord();
const raw = () =>
  (
    JSON.parse(readFileSync(CALCULATED, 'utf8')) as {
      fixtures: Record<string, Record<string, unknown>>;
    }
  ).fixtures[CALC_FIXTURE]!;
const split = (key: string) => {
  const at = key.lastIndexOf('!');
  return [key.slice(0, at), key.slice(at + 1)] as const;
};
/** Two measured values are equal: the same type, and the same double or the same text. */
const same = (a: CalculatedCell, b: CalculatedCell) =>
  a.t === b.t && (a.t === 'n' ? Number(a.v) === Number(b.v) : a.v === b.v);

describe('the measured record', () => {
  test('is current: it was measured on the committed fixture', () => {
    expect(record.workbook).toBe(calcWorkbookHash());
    expect(record.locale).toBe('en-US');
  });

  test('holds a value for exactly the formula cells of the catalog', () => {
    const keys = [...record.cells].flatMap(([sheet, refs]) =>
      [...refs.keys()].map((r) => `${sheet}!${r}`)
    );
    expect(keys).toEqual(calcFormulaCells().map((c) => `${c.sheet}!${c.ref}`));
  });

  test('its now is the measured NOW cell, and TODAY is its integer part', () => {
    const clock = calculatedCell(record, CALC_NOW_CELL.sheet, CALC_NOW_CELL.ref);
    // Exactly, with no tolerance: the text of the cell and the double of `now`.
    expect(clock).toEqual({ t: 'n', v: String(record.now) });
    expect(Number(clock.v)).toBe(record.now);
    expect(Number(calculatedCell(record, 'Time', 'A3').v)).toBe(Math.floor(record.now));
  });

  test('the file is written in catalog order, as `record` writes it', () => {
    expect(JSON.parse(JSON.stringify(recordJson(record)))).toEqual(raw());
  });

  test('a stale record fails and names the fixture (negative control)', () => {
    expect(() => calculatedRecord('0'.repeat(64))).toThrow(
      `${CALC_FIXTURE}: the fixture changed since it was measured (stale)`
    );
  });

  test('the reader refuses unknown versions and a clock from another run', () => {
    for (const version of [undefined, '1', 2]) {
      expect(() =>
        parseMeasurements(JSON.stringify({ version, fixtures: { [CALC_FIXTURE]: raw() } }))
      ).toThrow('formula-calc: unsupported version');
    }
    expect(() => parseRecord(CALC_FIXTURE, { ...raw(), now: record.now + 1 })).toThrow(
      'formula-calc: now must be the measured value of Time!A1'
    );
  });

  test('a record with a missing or an extra cell fails (negative control)', () => {
    const json = raw() as { cells: Record<string, Record<string, unknown>> };
    const { A1: _dropped, ...ops } = json.cells.Ops!;
    expect(() =>
      parseRecord(CALC_FIXTURE, { ...json, cells: { ...json.cells, Ops: ops } })
    ).toThrow('formula-calc: no measured value for Ops!A1');
    const extra = { ...json.cells, 'Other Sheet': { A1: { t: 'n', v: '21' } } };
    expect(() => parseRecord(CALC_FIXTURE, { ...json, cells: extra })).toThrow(
      'not a formula cell: Other Sheet!A1'
    );
  });

  test('a malformed value fails (negative control)', () => {
    expect(cellProblem('n', '1.5E+3')).toBeUndefined();
    expect(cellProblem('n', '1e999')).toBe('bad number');
    expect(cellProblem('n', '')).toBe('bad number');
    expect(cellProblem('b', 'TRUE')).toBe('bad logical value');
    expect(cellProblem('e', '#SPILL!')).toBe('bad error value');
    // Each error value of 18.17.3, #GETTING_DATA included.
    for (const v of [
      '#DIV/0!',
      '#GETTING_DATA',
      '#N/A',
      '#NAME?',
      '#NULL!',
      '#NUM!',
      '#REF!',
      '#VALUE!',
    ])
      expect(cellProblem('e', v)).toBeUndefined();
    expect(cellProblem('s', '0')).toBe('bad type "s"');
    expect(cellProblem('str', '')).toBeUndefined();
    const json = raw() as { cells: Record<string, Record<string, unknown>> };
    const cells = { ...json.cells, Ops: { ...json.cells.Ops, A1: { t: 'n', v: 'four' } } };
    expect(() => parseRecord(CALC_FIXTURE, { ...json, cells })).toThrow('bad number at Ops!A1');
    expect(() => parseRecord(CALC_FIXTURE, { ...json, now: 'later' })).toThrow('bad now');
  });

  test('`record` takes its now from the measured NOW cell only (negative control)', () => {
    const lines = calcFormulaCells()
      .map(({ sheet, ref }) => {
        const cell = calculatedCell(record, sheet, ref);
        return [sheet, ref, cell.t, cell.v].join('\t');
      })
      .join('\n');
    expect(recordFromLines(lines, record.now, 'en-US').cells).toEqual(record.cells);
    expect(() => recordFromLines(lines, record.now + 1, 'en-US')).toThrow('now must be');
    expect(() => recordFromLines(`${lines}\nOps\tA1\tn\t4`, record.now, 'en-US')).toThrow('twice');
    expect(() =>
      recordFromLines(lines.replace('Ops\tA1\tn\t4\n', ''), record.now, 'en-US')
    ).toThrow('no measured value for Ops!A1');
  });
});

describe('the calculation cases', () => {
  test('there is exactly one case for each formula cell, in catalog order', () => {
    expect([...CALC_CASES.keys()]).toEqual(calcFormulaCells().map((c) => `${c.sheet}!${c.ref}`));
  });

  test('each case names a task of the change and a valid expectation', () => {
    const tasks = new Set(['3.2', '3.3', '4.1', '4.2', '6.1', '6.2', '6.3', '6.4', '6.5']);
    for (const [key, c] of CALC_CASES) {
      expect({ key, task: tasks.has(c.task) }).toEqual({ key, task: true });
      for (const name of c.calls ?? [])
        expect({ key, name, known: FUNCTION_TASKS.has(name) }).toEqual({ key, name, known: true });
      if (c.expect.kind === 'unsupported') {
        const kind = REASON_SUBJECTS.get(c.expect.reason);
        expect({ key, subject: c.expect.subject !== undefined }).toEqual({
          key,
          subject: kind !== 'none',
        });
        if (kind === 'kind') expect(isOutsideSubsetSubject(c.expect.subject!)).toBe(true);
      }
    }
  });

  test('a case that decides between readings expects the record, an unsupported result, or a stated value', () => {
    for (const sheet of CALC_SHEETS.filter((x) => x.decides))
      for (const cell of sheet.cells)
        if ('formula' in cell && !cell.input) {
          const c = CALC_CASES.get(`${sheet.name}!${cell.ref}`)!;
          const kinds = ['record', 'unsupported', 'measured-difference'];
          expect([sheet.name, kinds.includes(c.expect.kind)]).toEqual([sheet.name, true]);
          expect(c.spec).toBeUndefined();
        }
  });

  test('the record holds each value that ECMA-376 or the design states', () => {
    for (const [key, c] of CALC_CASES) {
      if (!c.spec) continue;
      const [sheet, ref] = split(key);
      const measured = calculatedCell(record, sheet, ref);
      expect({ key, measured, equal: same(measured, c.spec) }).toEqual({
        key,
        measured,
        equal: true,
      });
    }
  });

  test('each measured difference pins the input hash and the exact observed cell', () => {
    const keys: string[] = [];
    for (const [key, c] of CALC_CASES) {
      if (c.expect.kind !== 'measured-difference') continue;
      keys.push(key);
      const [sheet, ref] = split(key);
      const measured = calculatedCell(record, sheet, ref);
      // The observed cell: its type and its text, exactly as the record holds them.
      expect({ key, workbook: c.expect.workbook, measured }).toEqual({
        key,
        workbook: record.workbook,
        measured: c.expect.observed,
      });
      // The stated reason names a subclause of ECMA-376 or a design decision.
      expect({ key, basis: /Part 1, \d|Designs? D\d/.test(c.expect.basis) }).toEqual({
        key,
        basis: true,
      });
      // The design value is another value: another type, or another double.
      const design = designValue(c.expect.design, record.now);
      expect({ key, differs: !same(measured, design) }).toEqual({ key, differs: true });
    }
    expect(keys).toEqual([
      'Errors!B1',
      'Errors!B3',
      'Errors!B5',
      'UnionIntersection!E5',
      'Refs!D4',
      'Functions!C5',
      'Functions!C24',
      'Time!A2',
      'VlookupLogicalRef!E1',
      'VlookupLogicalArray!E1',
      'SumVlookupTextRef!E1',
      'AverageVlookupTextRef!E1',
      'SumVlookupTextArray!E1',
      'AverageVlookupTextArray!E1',
    ]);
    expect(MEASURED_WORKBOOK).toBe(calcWorkbookHash());
  });

  test('each design value of a measured difference follows from the fixture inputs', () => {
    const design = (key: string) => {
      const c = CALC_CASES.get(key)!.expect;
      if (c.kind !== 'measured-difference') throw new Error(key);
      return designValue(c.design, record.now);
    };
    const sheet = (name: string) => CALC_SHEETS.find((x) => x.name === name)!;
    const value = (name: string, ref: string) => {
      const cell = sheet(name).cells.find((x) => x.ref === ref);
      return cell && 'value' in cell ? cell.value : undefined;
    };
    // UnionIntersection!E5: union first, then the intersection with B2:C2, leaves B2 only
    // (the parser test evaluates the tree: parser-references.test.ts).
    expect(design('UnionIntersection!E5')).toEqual({
      t: 'n',
      v: String(value('UnionIntersection', 'B2')),
    });
    // Errors!B1 and Errors!B3: A1 stores the error value #REF!; Errors!B5 is the constant #REF!.
    const stored = sheet('Errors').cells.find((x) => x.ref === 'A1');
    expect(stored && 'error' in stored && stored.error).toBe('#REF!');
    expect(design('Errors!B1')).toEqual({ t: 'e', v: '#REF!' });
    expect(design('Errors!B3')).toEqual({ t: 'e', v: '#REF!' });
    const constant = sheet('Errors').cells.find((x) => x.ref === 'B5');
    expect(constant && 'formula' in constant && constant.formula).toBe('#REF!');
    expect(design('Errors!B5')).toEqual({ t: 'e', v: '#REF!' });
    // A calculated #REF! is in the record: INDEX past its bounds, and each reader of it.
    for (const ref of ['D1', 'D2', 'D3'])
      expect(calculatedCell(record, 'Errors', ref)).toEqual({ t: 'e', v: '#REF!' });
    for (const ref of ['B2', 'B4', 'B6'])
      expect(calculatedCell(record, 'Errors', ref)).toEqual({ t: 'e', v: '#NAME?' });
    // Refs!D4: the workbook has no sheet NoSheet, so the reference cannot be evaluated (#REF!).
    expect(CALC_SHEETS.some((x) => x.name.toUpperCase() === 'NOSHEET')).toBe(false);
    expect(design('Refs!D4')).toEqual({ t: 'e', v: '#REF!' });
    // Functions!C5: COUNT counts the numbers of A1:A6 and ignores text, logical values, and
    // empty cells (18.17.7.52).
    const numbers = ['A1', 'A2', 'A3', 'A4', 'A5', 'A6'].filter(
      (ref) => typeof value('Functions', ref) === 'number'
    );
    expect(value('Functions', 'A5')).toBe(true);
    expect(design('Functions!C5')).toEqual({ t: 'n', v: String(numbers.length) });
    // Functions!C24: LEFT with a count past the length gives the whole text of A4 (18.17.7.191).
    expect(design('Functions!C24')).toEqual({ t: 'str', v: String(value('Functions', 'A4')) });
    // Time!A2: the injected now of the run, read from the record, exactly.
    const clock = design('Time!A2');
    expect(clock).toEqual(calculatedCell(record, 'Time', 'A1'));
    expect(Number(clock.v)).toBe(record.now);
    expect(Number(calculatedCell(record, 'Time', 'A2').v)).not.toBe(record.now);
  });

  test('each double-arithmetic case differs from the double result only as it describes', () => {
    const cell = (ref: string) => calculatedCell(record, 'Doubles', ref);
    // The described differences, checked against IEEE 754 doubles and the record.
    expect(0.1 + 0.2 - 0.3).toBe(2 ** -54);
    expect(cell('A1')).toEqual({ t: 'n', v: '0' });
    expect(0.1 + 0.2 === 0.3).toBe(false);
    expect(cell('A2')).toEqual({ t: 'b', v: '1' });
    expect(Number(cell('A3').v)).not.toBe(Number('123456789012345678'));
    expect(Number(cell('A3').v)).toBe(Number(Number('123456789012345678').toPrecision(15)));
    expect(Number(cell('A4').v)).toBe(Number('4503599627370497.5'));
    const kinds = ['A1', 'A2', 'A3', 'A4'].map((r) => CALC_CASES.get(`Doubles!${r}`)!.expect.kind);
    expect(kinds).toEqual([
      'double-arithmetic',
      'double-arithmetic',
      'double-arithmetic',
      'record',
    ]);
  });

  test('a case whose function group has not landed expects function-not-calculated', () => {
    expect([...LANDED_TASKS]).toEqual(['6.1', '6.2', '6.3', '6.4', '6.5']);
    const at = (key: string, landed?: ReadonlySet<string>) =>
      currentExpect(CALC_CASES.get(key)!, landed);
    expect(at('SumIfRange!C2', new Set())).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'SUM',
    });
    expect(at('SumIfRange!C2', new Set(['6.1']))).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'IF',
    });
    expect(at('SumIfRange!C2', new Set(['6.1', '6.2']))).toEqual({ kind: 'record' });
    expect(at('Ops!A1')).toEqual({ kind: 'record' });
    expect(at('Ops!A10')).toEqual({ kind: 'record' });
    expect(at('Ops!A10', new Set(['6.1', '6.2']))).toEqual({ kind: 'pending', task: '6.3' });
    expect(at('Functions!C29')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'SIGN',
    });
    const all = new Set(['6.1', '6.2', '6.3', '6.4', '6.5']);
    for (const c of CALC_CASES.values() as Iterable<CalcCase>)
      expect(currentExpect(c, all)).toEqual(c.expect);
  });
});
