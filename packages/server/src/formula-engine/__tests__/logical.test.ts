/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The logical group of design D5 (workbook-formulas task 6.2): IF (ECMA-376 Part 1,
// 18.17.7.147), AND (18.17.7.9), OR (18.17.7.246), NOT (18.17.7.233), and IFERROR (18.17.7.148).
import { describe, expect, test } from 'bun:test';
import { evalAt, value } from './function-eval';
import type { MemoryCell } from './memory-source';

/** A1 and B1 are formula cells that are not calculated; A1:A3 hold numbers below them. */
const X: Record<string, MemoryCell> = { A1: { f: 'X()' }, B1: { f: 'Y()' } };
const RANGE: Record<string, MemoryCell> = { A1: 1, A2: 2, A3: 4 };

describe('the examples of each subclause (18.17.7)', () => {
  test('IF (18.17.7.147)', () => {
    expect(value('IF(10>5,"Yes","No")')).toBe('"Yes"');
    expect(value('IF(10>5,"Yes")')).toBe('"Yes"');
    expect(value('IF(10>5,"Yes",)')).toBe('"Yes"');
    expect(value('IF(10<5,"Yes")')).toBe('FALSE');
    expect(value('IF(10<5,"Yes",)')).toBe('0');
    expect(value('IF(10>5,,"No")')).toBe('0');
    expect(value('IF(10>5,,)')).toBe('0');
    expect(value('IF(10>5,"Yes",20)')).toBe('"Yes"');
    expect(value('IF(10<5,"Yes",20)')).toBe('20');
  });

  test('AND (18.17.7.9) and OR (18.17.7.246)', () => {
    expect(value('AND(TRUE)')).toBe('TRUE');
    expect(value('AND(TRUE,FALSE)')).toBe('FALSE');
    expect(value('AND(10>5,3=1+2,5)')).toBe('TRUE');
    expect(value('AND({10,5,6,7},TRUE,E6:F6)', { E6: true, F6: 10 })).toBe('TRUE');
    expect(value('OR(TRUE)')).toBe('TRUE');
    expect(value('OR(FALSE,FALSE)')).toBe('FALSE');
    expect(value('OR(10=5,3=1+2,0)')).toBe('TRUE');
    expect(value('OR({10,5,6,7},TRUE,E6:F6)', { E6: false, F6: 0 })).toBe('TRUE');
  });

  test('NOT (18.17.7.233) and IFERROR (18.17.7.148)', () => {
    expect(value('NOT(TRUE)')).toBe('FALSE');
    expect(value('NOT(FALSE)')).toBe('TRUE');
    expect(value('NOT(10>5)')).toBe('FALSE');
    expect(value('IFERROR(A3/B3,"Error in calculation")', { A3: 55, B3: 0 })).toBe(
      '"Error in calculation"'
    );
  });
});

describe('typed values (design D3)', () => {
  test('a test in a logical context: a number, an empty value, text, an error', () => {
    expect(value('IF(0,1,2)')).toBe('2');
    expect(value('IF(-0.5,1,2)')).toBe('1');
    expect(value('IF(A9,1,2)')).toBe('2');
    expect(value('IF("TRUE",1,2)')).toBe('text-conversion');
    expect(value('IF(#N/A,1,2)')).toBe('#N/A');
    expect(value('NOT(A9)')).toBe('TRUE');
    expect(value('NOT("a")')).toBe('text-conversion');
    expect(value('NOT(1/0)')).toBe('#DIV/0!');
  });

  test('an empty branch cell is an empty value, so a formula result of 0', () => {
    expect(value('IF(TRUE,A9)')).toBe('0');
    expect(value('IF(TRUE,A9)&""')).toBe('""');
  });

  test('AND and OR: text and empty cells inside are skipped, numbers count', () => {
    const text = { A1: 'a', A2: 'b' };
    expect(value('AND(A1:A2)', text)).toBe('#VALUE!');
    expect(value('OR(A1:A2)', text)).toBe('#VALUE!');
    expect(value('AND(A9)')).toBe('#VALUE!');
    expect(value('AND(TRUE,A9)')).toBe('TRUE');
    expect(value('OR(A1:A3)', { A1: 'a', A3: 0 })).toBe('FALSE');
    expect(value('AND({1,"a",TRUE})')).toBe('TRUE');
    // A value written in the list reads as in a logical context.
    expect(value('AND("TRUE")')).toBe('text-conversion');
    expect(value('OR(1,2)')).toBe('TRUE');
  });

  test('AND and OR: the first error stops, also after the result is known', () => {
    expect(value('AND(FALSE,1/0)')).toBe('#DIV/0!');
    expect(value('OR(TRUE,#N/A)')).toBe('#N/A');
    expect(value('OR(A1:A2)', { A1: true, A2: { error: '#REF!' } })).toBe('#REF!');
  });

  test('IFERROR: an empty value or fallback is 0 (the measured record)', () => {
    expect(value('IFERROR(A9,1)')).toBe('0');
    expect(value('IFERROR(1/0,A9)')).toBe('0');
    // The 0 is a number, not an empty value: it is not equal to "". An empty IF branch stays
    // empty, so it is.
    expect(value('IFERROR(A9,1)=""')).toBe('FALSE');
    expect(value('IFERROR(1/0,A9)=""')).toBe('FALSE');
    expect(value('IF(TRUE,A9)=""')).toBe('TRUE');
    expect(value('IFERROR("a",1)')).toBe('"a"');
    expect(value('IFERROR(#N/A,#REF!)')).toBe('#REF!');
    expect(value('IFERROR(A1,1)', { A1: { error: '#NAME?' } })).toBe('1');
  });
});

describe('lazy branches and the order of reads (design D5, D6)', () => {
  test('IF reads only the branch that it returns', () => {
    expect(evalAt('IF(TRUE,1,A1)', X)).toMatchObject({ value: '1', events: [] });
    expect(evalAt('IF(FALSE,A1,2)', X)).toMatchObject({ value: '2', events: [] });
    expect(evalAt('IF(TRUE,A1,B1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
    expect(evalAt('IF(B1,A1,2)', X)).toMatchObject({
      value: 'input-not-calculated B1',
      events: ['B1'],
    });
    expect(value('IF(TRUE,1,INDIRECT("A1"))')).toBe('1');
    expect(value('IF(TRUE,1,SIGN(1))')).toBe('1');
    expect(value('IF(FALSE,1,SIGN(1))')).toBe('function-not-calculated SIGN');
  });

  test('IFERROR reads its fallback only after an error', () => {
    expect(evalAt('IFERROR(1,A1)', X)).toMatchObject({ value: '1', events: [] });
    expect(evalAt('IFERROR(1/0,A1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
    // An unsupported value can be an error: the call stops, and reads no fallback.
    expect(evalAt('IFERROR(A1,B1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
  });

  test('AND, OR, and NOT read each argument in order, and stop at the first stop', () => {
    expect(evalAt('AND(#N/A,A1)', X)).toMatchObject({ value: '#N/A', events: [] });
    expect(evalAt('OR(A1,B1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
    // Both subclauses evaluate every argument: a known result does not end the reads.
    expect(evalAt('OR(TRUE,A1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
    expect(evalAt('NOT(A1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
  });
});

describe('parameter kinds (18.17.2.4, design D4, D5)', () => {
  test('an IF branch takes the kind of the argument that the call is in', () => {
    expect(value('SUM(IF(TRUE,A1:A3))', RANGE)).toBe('7');
    expect(value('SUM(IF(TRUE,{1,2,3}))')).toBe('6');
    expect(value('COUNT(IF(FALSE,1,A1:A3))', RANGE)).toBe('3');
    // Where one value is expected, the branch gives the implicit intersection in row 2.
    expect(value('IF(TRUE,A1:A3)', RANGE)).toBe('2');
    expect(value('ABS(IF(TRUE,A1:A3))', RANGE)).toBe('2');
    expect(value('SUM(ABS(IF(TRUE,A1:A3)))', RANGE)).toBe('outside-subset array-operation');
  });

  test('the test of IF takes one value', () => {
    expect(value('IF(A1:A3,1,2)', RANGE)).toBe('1');
    expect(value('SUM(IF(A1:A3>0,1))', RANGE)).toBe('outside-subset array-operation');
  });

  test('the value of IFERROR takes the implicit intersection, also inside SUM', () => {
    expect(value('SUM(IFERROR(A1:A3,0))', { A1: 2, A2: { error: '#DIV/0!' }, A3: 3 })).toBe('0');
    expect(value('SUM(IFERROR(A1:A3,0))', { A1: 2, A2: 5, A3: 3 })).toBe('5');
    expect(value('IFERROR(A1:A3,0)', { A1: 2, A3: 3 })).toBe('0');
    expect(value('IFERROR({#N/A,1},2)')).toBe('2');
    expect(value('SUM(IFERROR({1,#N/A},0))')).toBe('outside-subset array-operation');
    expect(value('IFERROR((A1,A2),0)', RANGE)).toBe('outside-subset array-operation');
  });

  test('IFERROR preserves an empty cell in a list and gives zero in a scalar position', () => {
    // Measured CountIferrorValue, CountIferrorFallback, AverageIferrorValue and
    // AverageIferrorFallback (18.17.7.18, 18.17.7.52 and 18.17.7.148).
    for (const expression of ['IFERROR(A9,1)', 'IFERROR(1/0,A9)']) {
      expect(value(expression)).toBe('0');
      expect(value(`COUNT(${expression})`)).toBe('0');
      expect(value(`AVERAGE(${expression})`)).toBe('#DIV/0!');
      expect(value(`AVERAGE(6,${expression})`)).toBe('6');
      expect(value(`AVERAGE(6,${expression}+0)`)).toBe('3');
    }
  });

  test('the fallback of IFERROR takes the kind of the argument that the call is in', () => {
    expect(value('SUM(IFERROR(1/0,A1:A3))', RANGE)).toBe('7');
    expect(value('IFERROR(1/0,A1:A3)', RANGE)).toBe('2');
  });
});

describe('the table (design D5)', () => {
  test('arguments: counts and empty arguments', () => {
    expect(value('IF(TRUE)')).toBe('function-not-calculated IF');
    expect(value('IF(TRUE,1,2,3)')).toBe('function-not-calculated IF');
    expect(value('IF(,1)')).toBe('function-not-calculated IF');
    expect(value('IFERROR(1,)')).toBe('function-not-calculated IFERROR');
    expect(value('IFERROR(,1)')).toBe('function-not-calculated IFERROR');
    expect(value('AND(TRUE,)')).toBe('function-not-calculated AND');
    expect(value('NOT()')).toBe('function-not-calculated NOT');
    expect(value('NOT(1,2)')).toBe('function-not-calculated NOT');
    expect(value('OR()')).toBe('function-not-calculated OR');
  });
});

describe('the steps and the text of each function (design D6)', () => {
  test('one step for each node evaluated, area, position, array item, and cell read', () => {
    const cells: Record<string, MemoryCell> = { A1: 'a', A2: 'b', B1: 1, B2: 2, B3: 4 };
    // [formula, value, steps, text code units of the result]
    const cases: [string, string, number, number][] = [
      ['IF(TRUE,1,2)', '1', 3, 0], // IF, TRUE, 1: the false branch is not evaluated
      ['IF(FALSE,1,2)', '2', 3, 0], // IF, FALSE, 2
      ['IF(TRUE,,2)', '0', 2, 0], // IF, TRUE: an empty branch has no node
      ['IF(FALSE,1)', 'FALSE', 2, 0], // IF, FALSE
      ['IF(10>5,"Yes","No")', '"Yes"', 5, 3], // IF, >, 10, 5, "Yes"; a text result of 3
      ['IF(TRUE,1,INDIRECT("A1"))', '1', 3, 0], // IF, TRUE, 1
      ['SUM(IF(TRUE,B1:B3))', '7', 8, 0], // 4 nodes, 1 area, 3 positions
      ['AND(TRUE,FALSE)', 'FALSE', 3, 0], // 3 nodes
      ['AND(A1:A2)', '#VALUE!', 5, 0], // 2 nodes, 1 area, 2 positions: text is skipped unread
      ['OR({1,0})', 'TRUE', 6, 0], // 2 nodes, 2 items of the constant, 2 items read
      ['NOT(0)', 'TRUE', 2, 0], // 2 nodes
      ['IFERROR(1/0,"e")', '"e"', 5, 1], // IFERROR, /, 1, 0, "e"
      ['IFERROR(1,2)', '1', 2, 0], // IFERROR, 1: the fallback is not evaluated
      ['IFERROR(B1,2)', '1', 3, 0], // 2 nodes, 1 cell read
      ['IFERROR(A9,2)', '0', 3, 0], // 2 nodes, 1 cell read
    ];
    for (const [text, v, steps, units] of cases)
      expect({ text: text, ...pick(evalAt(text, cells)) }).toEqual({
        text,
        value: v,
        steps,
        units,
      });
  });

  test('the exact cap passes; one less gives limit', () => {
    expect(evalAt('IF(TRUE,1,2)', {}, { maxRunSteps: 3 }).value).toBe('1');
    expect(evalAt('IF(TRUE,1,2)', {}, { maxRunSteps: 2 }).value).toBe('limit');
    expect(evalAt('IF(10>5,"Yes")', {}, { maxTextCodeUnits: 3 }).value).toBe('"Yes"');
    expect(evalAt('IF(10>5,"Yes")', {}, { maxTextCodeUnits: 2 }).value).toBe('limit');
    expect(evalAt('AND(TRUE,FALSE)', {}, { maxRunSteps: 3 }).value).toBe('FALSE');
    expect(evalAt('AND(TRUE,FALSE)', {}, { maxRunSteps: 2 }).value).toBe('limit');
  });
});

/** The value, the steps, and the text code units of an evaluation. */
function pick(run: ReturnType<typeof evalAt>) {
  return { value: run.value, steps: run.steps, units: run.text };
}
