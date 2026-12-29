/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// IFNA, IFS, SWITCH and XOR at one cell over a memory sheet, with the extra logical family as the
// connected function table of the evaluator (`EvalContext.functions`).
//
// The sheet S has probe cells: Z1 has no cell, Z2 is TRUE, Z3 is the text "2", Z4 is the text "x",
// Z5 is #N/A, and Y1:Y3 are 1, 2 and 3. F1 to F3 are formula cells: a read of one is recorded in
// `reads` and gives `input-not-calculated`, so a case shows which arguments the call evaluated.
// The formula cell is S!H2, so a reference to Y1:Y3 meets Y2. Each expected value is a literal.
import { describe, expect, test } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries } from '../index';
import { MAX_ARGUMENTS } from '../logic';

const PROBES: Readonly<Record<string, MemoryCell>> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  F1: { f: '1+1', stored: { kind: 'number', value: 2 } },
  F2: { f: '1+2', stored: { kind: 'number', value: 3 } },
  F3: { f: '1+3', stored: { kind: 'number', value: 4 } },
};

/** The result of formula text at S!H2, the formula cells that it read, and its counts. */
function run(text: string, limits?: Partial<EngineLimits>, functions = entries()) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const at = { row: 1, col: 7 };
  const reads: string[] = [];
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => {
      reads.push(subject);
      return unsupported('input-not-calculated', subject);
    },
  });
  const result = evaluateTree(read.tree, { functions, sheet: 'S', ...at, counter, references });
  return { value: show(result), reads, steps: counter.steps };
}

const value = (text: string) => run(text).value;
/** Each formula, its expected value, and the formula cells that it must read, in order. */
type Case = readonly [string, string] | readonly [string, string, readonly string[]];
function cases(rows: readonly Case[]) {
  for (const row of rows) {
    const [text, expected] = row;
    const reads = row.length === 3 ? row[2] : [];
    const out = run(text);
    expect([text, out.value, out.reads]).toEqual([text, expected, [...reads]]);
  }
}

describe('the entries', () => {
  test('four entries by folded name, a new map each call; the default table has none', () => {
    const map = entries();
    expect([...map.keys()]).toEqual(['IFNA', 'IFS', 'SWITCH', 'XOR']);
    expect(entries()).not.toBe(map);
    expect([...map.values()].map((e) => [e.min, e.max, e.empty])).toEqual([
      [2, 2, undefined],
      [2, 254, undefined],
      [3, 255, undefined],
      [1, 255, undefined],
    ]);
    for (const name of ['IFNA', 'IFS', 'SWITCH', 'XOR']) {
      expect(run(`${name}(TRUE,1,1)`, undefined, new Map()).value).toBe(
        `function-not-calculated ${name}`
      );
    }
  });

  test('a saved _xlfn. prefix calls the same entry', () => {
    cases([
      ['_xlfn.IFNA(#N/A,1)', '1'],
      ['_xlfn.IFS(TRUE,2)', '2'],
      ['_xlfn.SWITCH(1,1,3)', '3'],
      ['_xlfn.XOR(TRUE)', 'TRUE'],
    ]);
  });
});

describe('IFNA', () => {
  test('the value, or the fallback only after #N/A', () => {
    cases([
      ['IFNA(#N/A,"x")', '"x"'],
      ['IFNA(Z5,7)', '7'],
      ['IFNA(1,F1)', '1'],
      ['IFNA("a",F1)', '"a"'],
      ['IFNA(FALSE,F1)', 'FALSE'],
      ['IFNA(#DIV/0!,F1)', '#DIV/0!'],
      ['IFNA(#N/A,F1)', 'input-not-calculated F1', ['F1']],
      // An unsupported value can be #N/A: the fallback is not evaluated.
      ['IFNA(F1,F2)', 'input-not-calculated F1', ['F1']],
    ]);
  });

  test('an empty value or fallback returns zero', () => {
    cases([
      ['IFNA(Z1,1)', '0'],
      ['IFNA(#N/A,Z1)', '0'],
    ]);
  });

  test('several values pass only where several values are expected', () => {
    cases([
      ['IFNA(#N/A,Y1:Y3)', '2'],
      ['SUM(IFNA(#N/A,Y1:Y3))', '6'],
      ['SUM(IFNA(#N/A,{1,2}))', '3'],
      ['IFNA({5,6},0)', '5'],
      ['SUM(IFNA(Y1:Y3,0))', 'outside-subset array-operation'],
    ]);
  });

  test('invalid calls are not calculated', () => {
    cases([
      ['IFNA(1)', 'function-not-calculated IFNA'],
      ['IFNA(1,2,3)', 'function-not-calculated IFNA'],
      ['IFNA(,1)', 'function-not-calculated IFNA'],
      ['IFNA(#N/A,)', 'function-not-calculated IFNA'],
    ]);
  });
});

describe('IFS', () => {
  test('the value of the first true test; later arguments are not evaluated', () => {
    cases([
      ['IFS(FALSE,1,TRUE,2)', '2'],
      ['IFS(1,"a")', '"a"'],
      ['IFS(0,1,-2,"b")', '"b"'],
      ['IFS(Z1,1,Z2,3)', '3'],
      ['IFS(TRUE,1,F1,F2)', '1'],
      ['IFS(FALSE,F1,TRUE,2,F2,F3)', '2'],
      ['IFS(FALSE,F1,F2,F3)', 'input-not-calculated F2', ['F2']],
      ['IFS(TRUE,F1,F2,F3)', 'input-not-calculated F1', ['F1']],
    ]);
  });

  test('a test error, text or unsupported value stops the call at once', () => {
    cases([
      ['IFS(#DIV/0!,1,TRUE,F1)', '#DIV/0!'],
      ['IFS(FALSE,1,#N/A,F1,TRUE,F2)', '#N/A'],
      ['IFS("x",1,TRUE,F1)', 'text-conversion'],
      ['IFS(Z3,1)', 'text-conversion'],
      ['IFS(F1,1,TRUE,F2)', 'input-not-calculated F1', ['F1']],
    ]);
  });

  test('no true test returns #N/A and invalid argument counts are refused', () => {
    cases([
      ['IFS(FALSE,1)', '#N/A'],
      ['IFS(FALSE,F1,0,F2)', '#N/A'],
      // An odd count evaluates no argument.
      ['IFS(F1,1,F2)', 'function-not-calculated IFS'],
      ['IFS(TRUE,Z1)', '0'],
      ['IFS(TRUE)', 'function-not-calculated IFS'],
      ['IFS(TRUE,)', 'function-not-calculated IFS'],
    ]);
  });

  test('several values pass only where several values are expected', () => {
    cases([
      ['IFS(TRUE,Y1:Y3)', '2'],
      ['SUM(IFS(TRUE,Y1:Y3))', '6'],
      ['IFS({FALSE,TRUE},1,TRUE,2)', '2'],
      ['SUM(IFS(Y1:Y3,1))', 'outside-subset array-operation'],
    ]);
  });
});

describe('SWITCH', () => {
  test('the result of the first equal case, else the default', () => {
    cases([
      ['SWITCH(2,1,"a",2,"b")', '"b"'],
      ['SWITCH(3,1,"a",2,"b","z")', '"z"'],
      ['SWITCH(1,1,"a",1,"b")', '"a"'],
      ['SWITCH(Y2,2,"two")', '"two"'],
      ['SWITCH(TRUE,1,"n",TRUE,"t")', '"t"'],
    ]);
  });

  test('cases compare by the = operator: types, ASCII case, and no wildcards', () => {
    cases([
      ['SWITCH(1,TRUE,"t","1","s",1,"n")', '"n"'],
      ['SWITCH("B","a",1,"b",2)', '2'],
      ['SWITCH("a*","abc",1,"a*",2)', '2'],
      ['SWITCH("a?","ab",1,"x")', '"x"'],
      ['SWITCH("abc","a*",1)', '#N/A'],
      ['SWITCH("é","e",1)', 'text-locale'],
    ]);
  });

  test('only the matched result or the default is evaluated', () => {
    cases([
      ['SWITCH(1,1,"a",F1,F2,F3)', '"a"'],
      ['SWITCH(2,1,F1,2,"b")', '"b"'],
      ['SWITCH(9,1,F1,"d")', '"d"'],
      ['SWITCH(9,1,F1,F2)', 'input-not-calculated F2', ['F2']],
      ['SWITCH(1,F1,F2,1,F3)', 'input-not-calculated F1', ['F1']],
    ]);
  });

  test('error precedence: the expression first, then each case value in order', () => {
    cases([
      ['SWITCH(#N/A,F1,1)', '#N/A'],
      ['SWITCH(#N/A,#DIV/0!,1)', '#N/A'],
      ['SWITCH(1,#DIV/0!,1,1,2)', '#DIV/0!'],
      ['SWITCH(1,1,2,#DIV/0!,3)', '2'],
      ['SWITCH(F1,1,2)', 'input-not-calculated F1', ['F1']],
    ]);
  });

  test('no match without a default returns #N/A and empty keys are refused', () => {
    cases([
      ['SWITCH(3,1,"a")', '#N/A'],
      ['SWITCH(Z1,0,1)', 'function-not-calculated SWITCH'],
      ['SWITCH(0,Z1,1)', 'function-not-calculated SWITCH'],
      ['SWITCH(1,1,Z1)', '0'],
      ['SWITCH(1,1)', 'function-not-calculated SWITCH'],
      ['SWITCH(1,,2)', 'function-not-calculated SWITCH'],
    ]);
  });

  test('a result passes several values only in a list; a default takes one value', () => {
    cases([
      ['SUM(SWITCH(1,1,Y1:Y3))', '6'],
      ['SWITCH(1,1,Y1:Y3)', '2'],
      ['SWITCH(9,1,0,Y1:Y3)', '2'],
      ['SUM(SWITCH(9,1,0,Y1:Y3))', 'outside-subset array-operation'],
    ]);
  });

  test('each code unit that a comparison reads is a step', () => {
    const text = run('SWITCH("abcd","abcd",1)').steps;
    const numbers = run('SWITCH(1,1,1)').steps;
    expect(text - numbers).toBe(8);
    expect(run('SWITCH("abcd","abcd",1)', { maxRunSteps: text - 1 }).value).toBe('limit');
    expect(run('SWITCH("abcd","abcd",1)', { maxRunSteps: text }).value).toBe('1');
  });
});

describe('XOR', () => {
  test('TRUE for an odd count of true values', () => {
    cases([
      ['XOR(TRUE)', 'TRUE'],
      ['XOR(TRUE,TRUE)', 'FALSE'],
      ['XOR(TRUE,FALSE,TRUE,TRUE)', 'TRUE'],
      ['XOR(1,0)', 'TRUE'],
      ['XOR(Z1,TRUE)', 'TRUE'],
      ['XOR({TRUE,TRUE,TRUE})', 'TRUE'],
      ['XOR({1,0,2})', 'FALSE'],
      ['XOR(Y1:Y3)', 'TRUE'],
      ['XOR(Y1:Y3,Z2)', 'FALSE'],
    ]);
  });

  test('the first error or unsupported value stops it; no later argument is evaluated', () => {
    cases([
      ['XOR(TRUE,#N/A,F1)', '#N/A'],
      ['XOR(Z5:Z5,F1)', '#N/A'],
      ['XOR(F1,#N/A)', 'input-not-calculated F1', ['F1']],
      ['XOR("TRUE")', 'text-conversion'],
    ]);
  });

  test('lists skip text and require a logical or numeric value', () => {
    cases([
      ['XOR(Z3:Z4)', '#VALUE!'],
      ['XOR({"a",TRUE})', 'TRUE'],
      ['XOR(Z1:Z1)', '#VALUE!'],
    ]);
  });

  test('the argument bound and the step cap', () => {
    const args = (n: number) => `XOR(${Array.from({ length: n }, () => 'TRUE').join(',')})`;
    expect(value(args(MAX_ARGUMENTS))).toBe('TRUE');
    expect(value(args(MAX_ARGUMENTS + 1))).toBe('function-not-calculated XOR');
    const full = run('XOR(Y1:Y3)').steps;
    expect(run('XOR(Y1:Y3)', { maxRunSteps: full - 1 }).value).toBe('limit');
    expect(run('XOR(Y1:Y3)', { maxRunSteps: full }).value).toBe('TRUE');
  });
});
