/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The function table and the aggregate and math groups of design D5 (workbook-formulas task
// 6.1): SUM (ECMA-376 Part 1, 18.17.7.306), AVERAGE (18.17.7.18), MIN (18.17.7.212), MAX
// (18.17.7.205), COUNT (18.17.7.52), COUNTA (18.17.7.53), ROUND (18.17.7.278), ABS (18.17.7.1),
// and INDIRECT (18.17.7.167) and OFFSET (18.17.7.245) as `dynamic-range`.
import { describe, expect, test } from 'bun:test';
import { unsupported, type FormulaResult } from '../../formula/formula-values';
import { parseFormulaText } from '../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../engine-limits';
import { evaluateTree } from '../evaluate';
import { FUNCTIONS } from '../functions';
import { roundHalfAway } from '../functions/math';
import { nameResolver } from '../names';
import { rangeReader } from '../range-reads';
import { memorySource, type MemoryCell } from './memory-source';

/** Evaluate formula text at S!H2 over the cells of S. */
function evalAt(
  text: string,
  cells: Record<string, MemoryCell> = {},
  limits?: Partial<EngineLimits>,
  at = { row: 1, col: 7 }
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells }]);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({ source, sheet: 'S', ...at, counter, name: names.resolve });
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references: reader });
  return { result, steps: counter.steps, work: reader.work, calls: source.calls };
}

/** A result as text: a value, or the reason and its subject. */
function show(result: FormulaResult | { status: 'limit' }): string {
  if ('status' in result) return 'limit';
  switch (result.kind) {
    case 'number':
      return String(result.value);
    case 'string':
      return JSON.stringify(result.text);
    case 'boolean':
      return result.value ? 'TRUE' : 'FALSE';
    case 'error':
      return result.code;
    case 'unsupported':
      return result.subject ? `${result.reason} ${result.subject}` : result.reason;
  }
}
const value = (text: string, cells?: Record<string, MemoryCell>) =>
  show(evalAt(text, cells).result);

/** A column of cells A1, A2, ... */
const column = (values: readonly MemoryCell[], col = 'A') =>
  Object.fromEntries(values.map((v, i) => [`${col}${i + 1}`, v]));

describe('the examples of each subclause (18.17.7)', () => {
  test('SUM, AVERAGE, MIN, MAX', () => {
    expect(value('SUM(1,2,3,4,5)')).toBe('15');
    expect(value('SUM({1,2;3,4})')).toBe('10');
    expect(value('SUM({1,2,3,4,5},6,"7")')).toBe('28');
    expect(value('SUM({1,"2",TRUE,4})')).toBe('5');
    expect(value('AVERAGE(1,2,3,4,5)')).toBe('3');
    expect(value('AVERAGE({1,2;3,4})')).toBe('2.5');
    expect(value('AVERAGE({1,2,3,4,5},6,"7")')).toBe('4');
    expect(value('AVERAGE({1,"2",TRUE,4})')).toBe('2.5');
    expect(value('MIN(10.4,-3.5,12.6)')).toBe('-3.5');
    expect(value('MAX(10.4,-3.5,12.6)')).toBe('12.6');
    expect(value('MAX(10.4,{-3.5,12.6})')).toBe('12.6');
    expect(value('MAX({"ABC",TRUE})')).toBe('0');
  });

  test('COUNT and COUNTA', () => {
    expect(value('COUNT(1,2,3,4,5)')).toBe('5');
    expect(value('COUNT({1,2,3,4,5})')).toBe('5');
    expect(value('COUNT({1,2,3,4,5},6,"7")')).toBe('7');
    expect(value('COUNT(10,E1)')).toBe('1');
    expect(value('COUNT(10,E2)', { E2: true })).toBe('1');
    expect(value('COUNTA(1,2,3,4,5)')).toBe('5');
    // 18.17.7.53 gives 15 for this example, which its own description does not give: each item
    // of the array is one value, so 5. A measurement on a synthetic copy also gives 5.
    expect(value('COUNTA({1,2,3,4,5})')).toBe('5');
    expect(value('COUNTA({1,2,3,4,5},6,"7")')).toBe('7');
    expect(value('COUNTA({1,"x",3})')).toBe('3');
    // A 0 in a reference is a number that counts; measured on a synthetic copy.
    expect(value('MAX(-10,-12,-15,B3)', { B3: 0 })).toBe('0');
    expect(value('MIN(10,12,15,B3)', { B3: 0 })).toBe('0');
  });

  test('ROUND and ABS', () => {
    expect(value('ROUND(2.15,1)')).toBe('2.2');
    expect(value('ROUND(2.149,1)')).toBe('2.1');
    expect(value('ROUND(-1.475,2)')).toBe('-1.48');
    expect(value('ROUND(21.5,-1)')).toBe('20');
    expect(value('ABS(10.5)')).toBe('10.5');
    expect(value('ABS(0)')).toBe('0');
    expect(value('ABS(-10.5)')).toBe('10.5');
  });
});

describe('typed values (design D3)', () => {
  const cells = column([1, '7', true, 'text', { error: '#N/A' }]);

  test('in an array or a reference only numbers count; in the list, the text of a number does', () => {
    const mixed = column([2, '7', true, 'x', 3]);
    expect(value('SUM(A1:A6)', mixed)).toBe('5');
    expect(value('AVERAGE(A1:A6)', mixed)).toBe('2.5');
    expect(value('MIN(A1:A6)', mixed)).toBe('2');
    expect(value('MAX(A1:A6)', mixed)).toBe('3');
    expect(value('COUNT(A1:A6)', mixed)).toBe('2');
    // COUNTA counts text in a reference, as the measured record does (`CountaText`).
    expect(value('COUNTA(A1:A6)', mixed)).toBe('5');
    // A single cell is a reference too.
    expect(value('SUM(A2)', mixed)).toBe('0');
    expect(value('SUM(TRUE,"12",A1)', mixed)).toBe('15');
  });

  test('text in the list converts by D3, or stops the call', () => {
    expect(value('SUM("abc")')).toBe('#VALUE!');
    expect(value('SUM("1.5")')).toBe('text-conversion');
    expect(value('MAX(1,"x")')).toBe('#VALUE!');
    expect(value('COUNT("abc",1)')).toBe('1');
    expect(value('COUNT("1.5")')).toBe('text-conversion');
    expect(value('COUNTA("",#N/A)')).toBe('2');
  });

  test('errors: the first error stops SUM, AVERAGE, MIN and MAX; COUNT skips; COUNTA counts', () => {
    expect(value('SUM(A1,A5)', cells)).toBe('#N/A');
    expect(value('SUM(#DIV/0!,#N/A)')).toBe('#DIV/0!');
    expect(value('MIN(A1:A5)', cells)).toBe('#N/A');
    expect(value('COUNT(A1:A5,#N/A)', cells)).toBe('1');
    expect(value('COUNTA(A1:A5)', cells)).toBe('5');
    expect(value('SUM(1E+308,1E+308)')).toBe('#NUM!');
  });

  test('no numbers: MIN and MAX give 0, AVERAGE divides by zero', () => {
    expect(value('MIN(A1:A3)')).toBe('0');
    // Text in the list that is no number stops the call (design D3).
    expect(value('MAX("x"&"")')).toBe('#VALUE!');
    expect(value('MAX(B1:B3)', { B1: 'x' })).toBe('0');
    expect(value('AVERAGE(B1:B3)', { B1: 'x' })).toBe('#DIV/0!');
    expect(value('COUNT(B1:B3)')).toBe('0');
  });

  test('an unsupported input stops the call', () => {
    expect(value('SUM(A1:A3)', { A1: 1, A2: 'unknown', A3: 2 })).toBe('unknown-input A2');
    expect(value('COUNT(A1:A3)', { A1: 1, A2: { f: '1' } })).toBe('unknown-input A2');
    expect(value('SUM(1,X())')).toBe('function-not-calculated X');
  });
});

describe('ROUND (design D3, D5)', () => {
  test('the decimal form at 15 significant digits, half away from zero', () => {
    expect(value('ROUND(2.675,2)')).toBe('2.68');
    expect(value('ROUND(0.5,0)')).toBe('1');
    expect(value('ROUND(-0.5,0)')).toBe('-1');
    expect(value('ROUND(-0.4,0)')).toBe('0');
    expect(value('ROUND(1234.5678,-2)')).toBe('1200');
    expect(value('ROUND(5,-1)')).toBe('10');
    expect(value('ROUND(4,-1)')).toBe('0');
    expect(value('ROUND(0.30000000000000004,20)')).toBe('0.3');
    expect(value('ROUND(1E+308*9,0)')).toBe('#NUM!');
    expect(value('ROUND(9.99999999999999E+307,-307)')).toBe('1e+308');
    // The largest double rounds up past it: not finite, #NUM! (18.17.5.4).
    expect(value('ROUND(1.7976931348623157E+308,-308)')).toBe('#NUM!');
  });

  test('a digits argument with a fraction drops it toward zero (the measured record)', () => {
    expect(value('ROUND(1.25,1.9)')).toBe('1.3');
    expect(value('ROUND(15,-0.6)')).toBe('15');
    expect(value('ROUND(15,-1.9)')).toBe('20');
  });

  test('no work depends on the digits argument', () => {
    const steps = (text: string) => evalAt(text).steps;
    expect(steps('ROUND(1.5,1E+300)')).toBe(steps('ROUND(1.5,1)'));
    expect(value('ROUND(1.5,1E+300)')).toBe('1.5');
    expect(value('ROUND(123,-1E+300)')).toBe('0');
    expect(roundHalfAway(Number.MIN_VALUE, 400)).toBe(Number.MIN_VALUE);
  });

  test('arguments: an unsupported one first, then the leftmost error', () => {
    expect(value('ROUND(#N/A,X())')).toBe('function-not-calculated X');
    expect(value('ROUND(#N/A,#DIV/0!)')).toBe('#N/A');
    expect(value('ROUND("2.5",0)')).toBe('text-conversion');
    expect(value('ROUND(TRUE,0)')).toBe('1');
  });
});

describe('parameter kinds (18.17.2.4, design D4)', () => {
  const cells = column([1, -2, 3]);

  test('a parameter of one value takes the implicit intersection, or array-operation', () => {
    expect(show(evalAt('ABS(A1:A3)', cells, undefined, { row: 1, col: 2 }).result)).toBe('2');
    expect(show(evalAt('ABS(A1:A3)', cells, undefined, { row: 4, col: 2 }).result)).toBe('#VALUE!');
    expect(value('ABS((A1:A2,B1))', cells)).toBe('outside-subset array-operation');
    expect(value('SUM(ABS({-1,-2,3}))')).toBe('outside-subset array-operation');
    expect(value('SUM(ABS(A1:A3))', cells)).toBe('outside-subset array-operation');
    expect(value('SUM(ABS(A2))', cells)).toBe('2');
    expect(value('SUM(A1:A3*2)', cells)).toBe('outside-subset array-operation');
    expect(value('ROUND({1.26,9},1)')).toBe('1.3');
  });

  test('a parameter of several values takes a union, an intersection, and a name', () => {
    expect(value('SUM((A1,A1))', cells)).toBe('2');
    expect(value('SUM(A1:A3 A2:B3)', cells)).toBe('1');
    expect(value('SUM(A1:A3 B1:B3)', cells)).toBe('#NULL!');
  });
});

describe('the table (design D5)', () => {
  test('the functions of tasks 6.1 to 6.5', () => {
    expect([...FUNCTIONS.keys()].sort()).toEqual(
      ['ABS', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'ROUND', 'SUM']
        .concat(['IF', 'AND', 'OR', 'NOT', 'IFERROR'])
        .concat(['CONCATENATE', 'LEN', 'LEFT', 'RIGHT', 'MID', 'UPPER', 'LOWER', 'TRIM'])
        .concat(['VLOOKUP', 'INDEX', 'MATCH'])
        .concat(['TODAY', 'NOW'])
        .sort()
    );
  });

  test('INDIRECT and OFFSET are dynamic-range and read no argument', () => {
    for (const text of [
      'INDIRECT("A1")',
      'OFFSET(A1,0,0)',
      'SUM(OFFSET(A1:A3,1,0))',
      '_xlfn.INDIRECT(A1)',
    ]) {
      const run = evalAt(text, { A1: 1 });
      expect([text, show(run.result), run.work.cellReads + run.work.positions]).toEqual([
        text,
        'outside-subset dynamic-range',
        0,
      ]);
    }
  });

  test('a call outside the counts of its entry, or with an omitted argument, is not calculated', () => {
    for (const [text, name] of [
      ['ROUND(1)', 'ROUND'],
      ['ROUND(1,2,3)', 'ROUND'],
      ['ABS(1,2)', 'ABS'],
      ['SUM(1,)', 'SUM'],
      ['COUNT(,1)', 'COUNT'],
    ] as const) {
      const run = evalAt(text);
      expect([text, show(run.result), run.steps]).toEqual([
        text,
        `function-not-calculated ${name}`,
        1,
      ]);
    }
    expect(value('SIGN(-3)')).toBe('function-not-calculated SIGN');
  });
});

describe('reads and steps (design D4, D6)', () => {
  test('a whole column reads the cells that exist, one step each', () => {
    const run = evalAt('SUM(A:A)', column([1, 2, 4]));
    expect(show(run.result)).toBe('7');
    expect(run.work).toEqual({ cellReads: 0, positions: 3, areas: 1 });
    // 2 nodes, 1 area, and 3 positions.
    expect(run.steps).toBe(2 + 1 + 3);
  });

  test('the first error stops the read: no later position is taken', () => {
    const cells = { ...column([1, { error: '#N/A' }, 3, 4, 5]), ...column([9, 9], 'B') };
    const run = evalAt('SUM(A:A,B:B)', cells);
    expect(show(run.result)).toBe('#N/A');
    expect(run.work).toEqual({ cellReads: 0, positions: 2, areas: 1 });
  });

  test('the exact cap passes, one less gives limit and no result', () => {
    const cells = column([1, 2, 3]);
    for (const text of [
      'SUM(A1:A3)',
      'COUNTA(A1:A3,"abc")',
      'ROUND(A2,1)',
      'AVERAGE({1,2,3})',
      'SUM("12")',
    ]) {
      const total = evalAt(text, cells).steps;
      expect([text, show(evalAt(text, cells, { maxRunSteps: total }).result)]).not.toEqual([
        text,
        'limit',
      ]);
      expect([text, show(evalAt(text, cells, { maxRunSteps: total - 1 }).result)]).toEqual([
        text,
        'limit',
      ]);
    }
    // The text of a number counts its code units: 2 nodes and 2 code units.
    expect(evalAt('SUM("12")').steps).toBe(2 + 2);
  });

  test('a cap inside the read of a range stops before the next position', () => {
    const cells = column([1, 2, 3, 4, 5, 6, 7, 8]);
    const run = evalAt('SUM(A1:A8)', cells, { maxRunSteps: 2 + 1 + 3 });
    expect(show(run.result)).toBe('limit');
    // The source gives a fourth position, and the step before its value stops the read.
    expect(run.calls.positions).toBe(4);
    expect(run.work.positions).toBe(3);
  });
});

/**
 * Evaluate at S!C1 with a recorder of each formula cell input that the evaluation reads, as a run
 * gives a reached cell (design D6, "Inputs"). Each formula input is unsupported here.
 */
function reads(text: string, cells: Record<string, MemoryCell>) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells }]);
  const counter = new RunCounter(resolveEngineLimits());
  const events: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    row: 0,
    col: 2,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => {
      events.push(subject);
      return unsupported('input-not-calculated', subject);
    },
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    row: 0,
    col: 2,
    counter,
    references: reader,
  });
  return { value: show(result), events };
}

describe('the order of the arguments (design D6, "Inputs")', () => {
  const cells: Record<string, MemoryCell> = { A1: { f: 'X()' }, B1: { f: 'Y()' }, D1: 10 };
  const A1 = 'input-not-calculated A1';

  test('an aggregate reads each argument, and its cells, before it evaluates the next one', () => {
    const cases: [string, string, string[]][] = [
      ['SUM(A1,B1)', A1, ['A1']],
      ['SUM(A1,ABS(B1))', A1, ['A1']],
      ['SUM(A1,B1+1)', A1, ['A1']],
      ['SUM(A1,SUM(B1))', A1, ['A1']],
      ['SUM(A1:A2,B1+1)', A1, ['A1']],
      ['SUM(A1*1,ABS(B1))', A1, ['A1']],
      ['COUNT(A1,ABS(B1))', A1, ['A1']],
      ['COUNTA(A1,ABS(B1))', A1, ['A1']],
      ['SUM(1,ABS(B1),A1)', 'input-not-calculated B1', ['B1']],
    ];
    for (const [text, value, events] of cases)
      expect({ text, ...reads(text, cells) }).toEqual({ text, value, events });
  });

  test('an error that stops the call comes before any later argument is evaluated', () => {
    const cases: [string, string][] = [
      ['SUM(#N/A,ABS(B1))', '#N/A'],
      ['SUM(#N/A,B1)', '#N/A'],
      ['SUM(#DIV/0!,ABS(A1),D1)', '#DIV/0!'],
      ['SUM(#N/A,UNKNOWN())', '#N/A'],
      ['SUM(SUM(#N/A,A1),B1)', '#N/A'],
      ['AVERAGE(D1,1/0,A1)', '#DIV/0!'],
      ['MAX(D1:D2,#REF!,A1)', '#REF!'],
      ['MIN({1,#N/A},A1)', '#N/A'],
    ];
    for (const [text, value] of cases)
      expect({ text, ...reads(text, cells) }).toEqual({ text, value, events: [] });
  });

  test('COUNT skips an error, so it reads on', () => {
    expect(reads('COUNT(#N/A,ABS(A1))', cells)).toEqual({ value: A1, events: ['A1'] });
  });

  test('alternative: ROUND and operators read each operand, and an unsupported one wins', () => {
    // Their arguments stop them as an operator's operands do (design D3): an unsupported operand
    // first, then the leftmost error. So each operand is read, and the leftmost unsupported one
    // is the value.
    expect(reads('ROUND(A1,ABS(B1))', cells)).toEqual({ value: A1, events: ['A1', 'B1'] });
    expect(reads('ROUND(#N/A,A1)', cells)).toEqual({ value: A1, events: ['A1'] });
    expect(reads('A1+ABS(B1)', cells)).toEqual({ value: A1, events: ['A1', 'B1'] });
  });
});

describe('the steps of each function (design D6)', () => {
  test('one step for each node, area, position, array item, and text code unit read', () => {
    const cells: Record<string, MemoryCell> = { A1: 1, A2: 'x', A3: 3, B1: '12' };
    // [formula, value, steps, how the steps add up]
    const cases: [string, string, number][] = [
      ['SUM(1,2)', '3', 3], // 3 nodes
      ['SUM(A1:A3)', '4', 6], // 2 nodes, 1 area, 3 positions
      ['SUM("12")', '12', 4], // 2 nodes, 2 code units
      ['SUM(B1)', '0', 4], // 2 nodes, 1 area, 1 position: text inside is skipped, not read
      ['AVERAGE(A1:A3,"4")', String(8 / 3), 8], // 3 nodes, 1 area, 3 positions, 1 code unit
      ['MIN({1,2,3})', '1', 8], // 2 nodes, 3 items of the constant, 3 items read
      ['MAX(A1,A3)', '3', 7], // 3 nodes, 2 areas, 2 positions
      ['COUNT("ab",1)', '1', 5], // 3 nodes, 2 code units
      ['COUNT(A:A)', '2', 6], // 2 nodes, 1 area, 3 positions
      ['COUNTA(A1:A3,"ab")', '4', 7], // 3 nodes, 1 area, 3 positions: COUNTA reads no text
      ['ROUND("1.5",0)', 'text-conversion', 6], // 3 nodes, 3 code units
      ['ROUND(2.675,2)', '2.68', 3], // 3 nodes
      ['ABS(-2)', '2', 3], // 3 nodes
      ['ABS("-12")', '12', 5], // 2 nodes, 3 code units
      ['SUM(1,)', 'function-not-calculated SUM', 1], // the call only
      ['INDIRECT("A1")', 'outside-subset dynamic-range', 1], // the call only
      ['SIGN(1)', 'function-not-calculated SIGN', 1], // the call only
    ];
    for (const [text, value, steps] of cases) {
      const run = evalAt(text, cells);
      expect({ text, value: show(run.result), steps: run.steps }).toEqual({ text, value, steps });
    }
  });
});

describe('a call reads its argument list only as it evaluates arguments (design D6)', () => {
  /** SUM of `count` ones, with an empty last argument when `omit`, and a counter of slot reads. */
  function counted(count: number, omit: boolean, maxRunSteps: number) {
    const text = `SUM(${Array.from({ length: count }, () => '1').join(',')}${omit ? ',' : ''})`;
    const read = parseFormulaText(text);
    if (!read.ok) throw new Error('parse');
    const root = read.tree.nodes[read.tree.root]!;
    if (root.kind !== 'call') throw new Error('call');
    let slots = 0;
    const args = new Proxy(root.args as (number | null)[], {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/.test(key)) slots += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    const nodes = read.tree.nodes.map((n) => (n === root ? { ...root, args } : n));
    const tree = { ...read.tree, nodes };
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps }));
    const source = memorySource([{ name: 'S', cells: {} }]);
    const names = nameResolver({ source, sheet: 'S', counter });
    const reader = rangeReader({
      source,
      sheet: 'S',
      row: 0,
      col: 0,
      counter,
      name: names.resolve,
    });
    const result = evaluateTree(tree, { sheet: 'S', row: 0, col: 0, counter, references: reader });
    return { value: show(result), steps: counter.steps, slots };
  }

  test('a run at its cap reads one slot for each argument that it opens', () => {
    for (const cap of [1, 8, 64, 256, 1024])
      expect({ cap, ...counted(2000, false, cap) }).toEqual({
        cap,
        value: 'limit',
        steps: cap,
        slots: cap,
      });
    expect(counted(2000, false, 2001)).toEqual({ value: '2000', steps: 2001, slots: 2000 });
  });

  test('an empty argument refuses the call at its own step, and reads no slot', () => {
    expect(counted(2000, true, 1)).toEqual({
      value: 'function-not-calculated SUM',
      steps: 1,
      slots: 0,
    });
    expect(counted(1, true, 10)).toEqual({
      value: 'function-not-calculated SUM',
      steps: 1,
      slots: 0,
    });
  });
});

describe('AVERAGE past the double range of its sum (18.17.7.18, 18.17.5.4)', () => {
  const big = (n: number) => ({ A1: n, A2: n });

  test('a mean in the double range is that double', () => {
    expect(value('AVERAGE(1E308,1E308)')).toBe('1e+308');
    expect(value('AVERAGE(A1:A2)', big(2 ** 1023))).toBe(String(2 ** 1023));
    expect(value('AVERAGE(A1:A2)', big(-(2 ** 1023)))).toBe(String(-(2 ** 1023)));
    expect(value('AVERAGE(A1:A2)', big(Number.MAX_VALUE))).toBe(String(Number.MAX_VALUE));
    // Large parts cancel exactly: MAX + MAX - MAX over 3.
    expect(
      value('AVERAGE(A1:A3)', { A1: Number.MAX_VALUE, A2: Number.MAX_VALUE, A3: -Number.MAX_VALUE })
    ).toBe(String(Number.MAX_VALUE / 3));
    // 1 is far below one unit in the last place of the mean, so the mean is 2 * (1E308 / 3).
    expect(value('AVERAGE(1E308,1E308,1)')).toBe(String((1e308 / 3) * 2));
  });

  test('a sum in the double range keeps the plain division', () => {
    expect(value('AVERAGE(0.1,0.2,0.3)')).toBe(String((0.1 + 0.2 + 0.3) / 3));
    expect(value('AVERAGE(A1:A2)', big(2 ** 1022))).toBe(String(2 ** 1022));
  });

  test('SUM past the double range is #NUM!; MIN and MAX keep their number', () => {
    expect(value('SUM(1E308,1E308)')).toBe('#NUM!');
    expect(value('SUM(A1:A2)', big(2 ** 1023))).toBe('#NUM!');
    expect(value('MIN(A1:A2)', big(-Number.MAX_VALUE))).toBe(String(-Number.MAX_VALUE));
    expect(value('MAX(A1:A2)', big(Number.MAX_VALUE))).toBe(String(Number.MAX_VALUE));
  });
});
