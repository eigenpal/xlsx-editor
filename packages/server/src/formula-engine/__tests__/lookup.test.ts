/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The lookup group of design D5 (workbook-formulas task 6.4): VLOOKUP (ECMA-376 Part 1,
// 18.17.7.343), INDEX (18.17.7.166), and MATCH (18.17.7.204).
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../engine-limits';
import { LOOKUP } from '../functions/lookup';
import { evalAt, value } from './function-eval';
import type { MemoryCell } from './memory-source';

/** A column of cells from row 1: A1, A2, ... */
const column = (values: readonly (MemoryCell | undefined)[], col = 'A') =>
  Object.fromEntries(
    values.flatMap((v, i) => (v === undefined ? [] : [[`${col}${i + 1}`, v] as const]))
  );
const X: MemoryCell = { f: 'X()' };

describe('the examples of each subclause (18.17.7)', () => {
  test('MATCH (18.17.7.204)', () => {
    expect(value('MATCH(39,{25,38,40,41},1)')).toBe('2');
    expect(value('MATCH(41,{25,38,40,41},0)')).toBe('4');
  });

  test('INDEX (18.17.7.166)', () => {
    expect(value('INDEX({"Apples","Lemons";"Bananas","Pears"},2,2)')).toBe('"Pears"');
    expect(value('INDEX({"Apples","Lemons";"Bananas","Pears"},2,1)')).toBe('"Bananas"');
    expect(value('INDEX({"Apples","Lemons"},,2)')).toBe('"Lemons"');
    expect(value('INDEX({"Apples";"Bananas"},1)')).toBe('"Apples"');
    const fruit = {
      ...column(['Fruit', 'Apples', 'Bananas', 'Lemons', 'Oranges', 'Pears', 'Almonds']),
      ...column(['Price', 0.69, 0.34, 0.55, 0.25, 0.59, 2.8], 'B'),
      ...column(['Count', 40, 38, 15, 25, 40, 10], 'C'),
    };
    expect(value('INDEX(A2:C7,2,3)', fruit)).toBe('38');
    expect(value('INDEX((A2:C4,A6:C7),2,2,2)', fruit)).toBe('2.8');
    expect(value('INDEX((A2:C4,A6:C7),2,2,1)', fruit)).toBe('0.34');
  });

  test('VLOOKUP (18.17.7.343)', () => {
    const density = {
      ...column(['Density', 0.457, 0.525, 0.616, 0.675, 0.746, 0.835, 0.946, 1.09, 1.29]),
      ...column(['Bearings', 3.55, 3.25, 2.93, 2.75, 2.57, 2.38, 2.17, 1.95, 1.71], 'B'),
      ...column(['Bolts', 500, 400, 300, 250, 200, 150, 100, 50, 0], 'C'),
    };
    expect(value('VLOOKUP(1,A2:C10,2)', density)).toBe('2.17');
    expect(value('VLOOKUP(1,A2:C10,3,TRUE)', density)).toBe('100');
    expect(value('VLOOKUP(2,A2:C10,2,TRUE)', density)).toBe('1.71');
  });

  test('the scenarios of the change', () => {
    expect(value('MATCH("a*",A1:A3,0)', column(['xyz', 'abc', 'b']))).toBe('2');
    const keys = (a: MemoryCell[]) => ({ ...column(a), ...column([10, 20, 30], 'B') });
    expect(value('VLOOKUP(5,A1:B3,2,TRUE)', keys([3, 1, 7]))).toBe('unsorted-lookup');
    expect(value('VLOOKUP("a",A1:B3,2,TRUE)', keys([1, 2, 'x']))).toBe('unsorted-lookup');
  });
});

describe('an exact match (design D5)', () => {
  test('types, and ASCII text without case', () => {
    expect(value('MATCH("ABC",{"x","abc"},0)')).toBe('2');
    expect(value('MATCH(1,{"1",1},0)')).toBe('2');
    expect(value('MATCH(TRUE,{1,TRUE},0)')).toBe('2');
    expect(value('MATCH("1",{1},0)')).toBe('#N/A');
  });

  test('text outside ASCII: the lookup value, or a text key that it compares', () => {
    expect(value('MATCH("\u00e9",{"a"},0)')).toBe('text-locale');
    expect(value('MATCH("b",{"\u00e9","b"},0)')).toBe('text-locale');
    expect(value('MATCH(1,{"\u00e9",1},0)')).toBe('2');
    expect(value('MATCH("a",{"a","\u00e9"},0)')).toBe('1');
  });

  test('an empty key cell is skipped; an empty lookup value is ""', () => {
    expect(value('MATCH(0,A1:A3,0)', column([undefined, 0]))).toBe('2');
    expect(value('MATCH(A9,{1,0,""},0)')).toBe('3');
    expect(value('MATCH(A9,{1,0},0)')).toBe('#N/A');
  });

  test('wildcards: ?, *, and ~, with no backtracking regular expression', () => {
    expect(value('MATCH("a?c",{"abc"},0)')).toBe('1');
    expect(value('MATCH("*c",{"ab","xc"},0)')).toBe('2');
    expect(value('MATCH("a*b*c",{"aXbYc"},0)')).toBe('1');
    expect(value('MATCH("a*b*c",{"aXbY"},0)')).toBe('#N/A');
    expect(value('MATCH("a~*",{"ab","a*"},0)')).toBe('2');
    expect(value('MATCH("~?",{"a","?"},0)')).toBe('2');
    expect(value('MATCH("~~",{"~"},0)')).toBe('1');
    expect(value('MATCH("*",{1,"x"},0)')).toBe('2');
    // A tilde before another character makes it literal, and a tilde at the end is literal (the
    // measured record, `MatchTildePlain`, `MatchTildeEnd`).
    expect(value('MATCH("a~",{"a~","a"},0)')).toBe('1');
    expect(value('MATCH("~x",{"x","~x"},0)')).toBe('1');
    expect(value('MATCH("~X",{"x"},0)')).toBe('1');
    // No wildcard in an approximate match: `*` is outside the text that an order allows.
    expect(value('MATCH("a*",{"a","b"})')).toBe('text-locale');
  });

  test('the read stops at the first match, or at the first unsupported key', () => {
    expect(evalAt('MATCH(5,A1:A3,0)', column([5, X]))).toMatchObject({ value: '1', events: [] });
    expect(evalAt('MATCH(5,A1:A3,0)', column([X, 5]))).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
  });
});

describe('an approximate match (design D5)', () => {
  test('the last key at or before the lookup value', () => {
    expect(value('MATCH(2.5,{1,2,3})')).toBe('2');
    expect(value('MATCH(0,{1,2,3})')).toBe('#N/A');
    expect(value('MATCH(9,{1,2,3})')).toBe('3');
    expect(value('MATCH("b",{"a","B","c"})')).toBe('2');
    expect(value('MATCH(A9,{"","a"})')).toBe('1');
  });

  test('MATCH -1: descending keys, the last key at or after the lookup value', () => {
    expect(value('MATCH(2,{3,2,1},-1)')).toBe('2');
    expect(value('MATCH(2.5,{3,2,1},-1)')).toBe('1');
    expect(value('MATCH(0,{3,2,1},-1)')).toBe('3');
    expect(value('MATCH(4,{3,2,1},-1)')).toBe('#N/A');
    expect(value('MATCH("b",{"C","b","A"},-1)')).toBe('2');
    expect(value('MATCH(2,{1,2,3},-1)')).toBe('unsorted-lookup');
  });

  test('keys of one type, strictly sorted, with no empty cell between them', () => {
    expect(value('MATCH(2,{1,2,2})')).toBe('unsorted-lookup');
    expect(value('MATCH(2,{1,"a"})')).toBe('unsorted-lookup');
    expect(value('MATCH(2,{FALSE,TRUE})')).toBe('unsorted-lookup');
    expect(value('MATCH(TRUE,{FALSE,TRUE})')).toBe('unsorted-lookup');
    expect(value('MATCH(2,{1,#N/A,3})')).toBe('unsorted-lookup');
    expect(value('MATCH(3,A1:A4)', column([1, undefined, 3]))).toBe('unsorted-lookup');
    expect(value('MATCH(9,A1:A5)', column([1, 2]))).toBe('2');
    expect(value('MATCH(2,A1:A3)', column([undefined, 1, 2]))).toBe('3');
  });

  test('text outside ASCII letters, digits, and U+0020', () => {
    expect(value('MATCH("a-b",{"a"})')).toBe('text-locale');
    expect(value('MATCH("b",{"a-b","c"})')).toBe('text-locale');
  });

  test('an empty lookup value with number keys is #N/A (the measured record)', () => {
    expect(value('VLOOKUP(A9,{0,10;1,20},2,TRUE)')).toBe('#N/A');
    expect(value('MATCH(A9,{1,2})')).toBe('#N/A');
  });

  test('every key is read', () => {
    expect(evalAt('MATCH(1,A1:A3)', column([1, 2, X]))).toMatchObject({
      value: 'input-not-calculated A3',
      events: ['A3'],
    });
  });
});

describe('INDEX (18.17.7.166)', () => {
  const grid = { ...column([1, 2, 3]), ...column([10, 20, 30], 'B') };

  test('a position takes its integer part; out of bounds is #REF!', () => {
    expect(value('INDEX(A1:A3,1.5)', grid)).toBe('1');
    expect(value('INDEX(A1:A3,4)', grid)).toBe('#REF!');
    expect(value('INDEX(A1:B2,1,3)', grid)).toBe('#REF!');
    expect(value('INDEX((A1:A2,B1:B2),1,1,3)', grid)).toBe('#REF!');
    expect(value('INDEX({1,2;3,4},2,1)')).toBe('3');
    expect(value('INDEX(5,1)')).toBe('5');
    expect(value('INDEX(5,2)')).toBe('#REF!');
  });

  test('a reference to one cell: the formula reads only that cell', () => {
    const cells = { A1: X, A2: 2, A3: X, B2: 20 };
    expect(evalAt('INDEX(A1:A3,2)', cells)).toMatchObject({ value: '2', events: [] });
    expect(value('SUM(INDEX(A1:B2,2,2))', cells)).toBe('20');
    expect(evalAt('INDEX(A1:A3,3)', cells)).toMatchObject({
      value: 'input-not-calculated A3',
      events: ['A3'],
    });
  });

  test('a 0 or an empty number is the whole row or column, read by the kind', () => {
    // The measured record: in row 2 the implicit intersection of A1:A3 is A2; in row 9 none.
    expect(value('INDEX(A1:A3,0)', grid)).toBe('2');
    expect(evalAt('INDEX(A1:A3,0)', grid, undefined, { row: 8, col: 6 }).value).toBe('#VALUE!');
    expect(value('INDEX(A1:A3,0,1)', grid)).toBe('2');
    expect(value('INDEX(A1:A3,,1)', grid)).toBe('2');
    expect(value('INDEX(A1:A3,2,)', grid)).toBe('2');
    expect(value('INDEX(A1:A3,-0.5)', grid)).toBe('2');
    // A row of a 2-D area meets column B in B9, and no column in G2.
    expect(value('INDEX(A1:B3,2)', grid)).toBe('#VALUE!');
    expect(evalAt('INDEX(A1:B3,2)', grid, undefined, { row: 8, col: 1 }).value).toBe('20');
    // A row of an array where one value is expected is its first item.
    expect(evalAt('INDEX({1,2;3,4},2)', {}, undefined, { row: 0, col: 6 }).value).toBe('3');
    // In an argument of several values, the whole part is read.
    expect(value('SUM(INDEX(A1:B3,0,2))', grid)).toBe('60');
    expect(value('SUM(INDEX(A1:B3,2,0))', grid)).toBe('22');
    expect(value('SUM(INDEX({1,2;3,4},2))')).toBe('7');
    expect(value('SUM(INDEX(A1:B3,0,0))', grid)).toBe('66');
  });

  test('one row with one number takes it as the column; a negative position is #VALUE!', () => {
    expect(value('INDEX(C1:E1,2)', { C1: 7, D1: 8, E1: 9 })).toBe('8');
    expect(value('INDEX(C1:E1,2,)', { C1: 7, D1: 8, E1: 9 })).toBe('#REF!');
    expect(value('INDEX(A1:A3,-1)', grid)).toBe('#VALUE!');
    expect(value('INDEX((A1:A2,B1:B2),1,1,-1)', grid)).toBe('#VALUE!');
  });

  test('only the reference form allows two missing positions or an area slot (18.17.7.166)', () => {
    for (const suffix of ['', ',', ',,', ',1,2,', ',1,2,1']) {
      const call = 'SUM(INDEX({1,2;3,4}' + suffix + '))';
      expect([call, value(call)]).toEqual([call, 'function-not-calculated INDEX']);
    }
    expect(value('SUM(INDEX({1,2;3,4},1,))')).toBe('3');
    expect(value('SUM(INDEX({1,2;3,4},,2))')).toBe('6');
    expect(value('SUM(INDEX({1,2;3,4},0,2))')).toBe('6');
    expect(value('SUM(INDEX(A1:B3,,))', grid)).toBe('66');
    expect(value('SUM(INDEX(A1:B3,2,2,))', grid)).toBe('20');
  });
});

describe('VLOOKUP (18.17.7.343)', () => {
  const grid = { ...column([1, 2, 3]), ...column([10, 20, 30], 'B') };

  test('the column number and the flag', () => {
    expect(value('VLOOKUP(2,A1:B3,0)', grid)).toBe('#VALUE!');
    expect(value('VLOOKUP(2,A1:B3,0.5)', grid)).toBe('#VALUE!');
    expect(value('VLOOKUP(2,A1:B3,3)', grid)).toBe('#REF!');
    expect(value('VLOOKUP(2,A1:B3,2.7)', grid)).toBe('20');
    expect(value('VLOOKUP(2.5,A1:B3,2,0)', grid)).toBe('#N/A');
    expect(value('VLOOKUP(2,A1:B3,2,"x")', grid)).toBe('text-conversion');
    expect(value('VLOOKUP(2,(A1:A3,B1:B3),1)', grid)).toBe('function-not-calculated VLOOKUP');
    // An empty flag is FALSE (the measured record, `VlookupEmptyFlag`).
    expect(value('VLOOKUP(2,A1:B3,2,)', grid)).toBe('20');
    expect(value('VLOOKUP(2.5,A1:B3,2,)', grid)).toBe('#N/A');
  });

  test('an array table, logical keys, and an empty lookup value with text keys', () => {
    expect(value('VLOOKUP(2,{1,"a";2,"b"},2,FALSE)')).toBe('"b"');
    expect(value('VLOOKUP(1.5,{1,"a";2,"b"},2)')).toBe('"a"');
    expect(value('VLOOKUP(TRUE,{FALSE,1;TRUE,2},2,FALSE)')).toBe('2');
    expect(value('VLOOKUP(A9,{"","a"},1,TRUE)')).toBe('""');
    expect(value('VLOOKUP(A9,{"";"a"},1,TRUE)')).toBe('""');
  });

  test('the formula reads the one cell that it finds', () => {
    expect(evalAt('VLOOKUP(1,A1:B2,2,FALSE)', { A1: 1, A2: 2, B1: X, B2: X })).toMatchObject({
      value: 'input-not-calculated B1',
      events: ['B1'],
    });
  });
});

describe('stops and kinds (design D3, D4)', () => {
  test('an unsupported argument first, then the leftmost error; each argument is read', () => {
    const cells = { A1: X, B1: { f: 'Y()' }, C1: 1, D1: 10 };
    expect(evalAt('VLOOKUP(A1,C1:D1,B1)', cells)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1', 'B1'],
    });
    expect(evalAt('VLOOKUP(1/0,C1:D1,B1)', cells)).toMatchObject({
      value: 'input-not-calculated B1',
      events: ['B1'],
    });
    expect(value('MATCH(#N/A,{1},1/0)')).toBe('#N/A');
    expect(value('INDEX(A1:A2,#REF!,1/0)', { A1: 1 })).toBe('#REF!');
  });

  test('the lookup value takes one value', () => {
    const cells = column([1, 2, 3]);
    expect(value('MATCH(A1:A3,{1,2,3},0)', cells)).toBe('2');
    expect(value('SUM(MATCH(A1:A3,{1,2,3},0))', cells)).toBe('outside-subset array-operation');
  });

  test('arguments: counts, a 2-D lookup line, and match types', () => {
    expect(value('MATCH(1)')).toBe('function-not-calculated MATCH');
    expect(value('MATCH(1,{1},0,1)')).toBe('function-not-calculated MATCH');
    // The measured record: a 2-D lookup-array and a match type of 2 are #VALUE!; a match type
    // takes its integer part (`MatchTwoDimensions`, `MatchTypeTwo`, `MatchTypeHalf`).
    expect(value('MATCH(1,{1,2;3,4},0)')).toBe('#VALUE!');
    expect(value('MATCH(2,A1:B3,0)', column([1, 2, 3]))).toBe('#VALUE!');
    expect(value('MATCH(2,{1,2,3},2)')).toBe('#VALUE!');
    expect(value('MATCH(2,{1,2,3},0.5)')).toBe('2');
    expect(value('MATCH(2,{1,2,3},-0.5)')).toBe('2');
    expect(value('MATCH(2,{1,2,3},-1.5)')).toBe('unsorted-lookup');
    expect(value('MATCH(1,(A1,A2),0)', column([1, 2]))).toBe('function-not-calculated MATCH');
    expect(value('VLOOKUP(1,{1})')).toBe('function-not-calculated VLOOKUP');
  });
});

describe('the steps of each function (design D6)', () => {
  test('one step for each node, area, position, array item, cell read, and code unit', () => {
    const grid = { ...column([1, 2, 3]), ...column([10, 20, 30], 'B') };
    // [formula, value, steps]
    const cases: [string, string, number][] = [
      ['MATCH(2,{1,2,3},0)', '2', 9], // 4 nodes, 3 items of the constant, 2 keys read
      ['MATCH(2,{1,2,3})', '2', 9], // 3 nodes, 3 items, 3 keys read: every key
      // 4 nodes, 2 items, 1 lookup unit read, 2 x (1 key, 1 unit read, 1 pair compared)
      ['MATCH("b",{"a","b"},0)', '2', 13],
      // 4 nodes, 1 item, 2 lookup units read, 2 compiled, 1 unit of the segment "A", 1 key,
      // 3 units read, 1 unit compared
      ['MATCH("a*",{"abc"},0)', '1', 15],
      ['INDEX(A1:A3,2)', '2', 4], // 3 nodes, 1 cell read of the result
      ['VLOOKUP(2,A1:B3,2,FALSE)', '20', 10], // 5 nodes, 1 area, 2 keys, 1 area and 1 cell read
      ['VLOOKUP(2.5,A1:B3,2,TRUE)', '20', 11], // 5 nodes, 1 area, 3 keys, 1 area and 1 cell read
    ];
    for (const [text, v, steps] of cases) {
      const run = evalAt(text, grid);
      expect({ text, value: run.value, steps: run.steps }).toEqual({ text, value: v, steps });
    }
  });

  test('the exact cap passes; one less gives limit', () => {
    const grid = { ...column([1, 2, 3]), ...column([10, 20, 30], 'B') };
    expect(evalAt('VLOOKUP(2,A1:B3,2,FALSE)', grid, { maxRunSteps: 10 }).value).toBe('20');
    expect(evalAt('VLOOKUP(2,A1:B3,2,FALSE)', grid, { maxRunSteps: 9 }).value).toBe('limit');
    expect(evalAt('MATCH("a*",{"abc"},0)', {}, { maxRunSteps: 15 }).value).toBe('1');
    expect(evalAt('MATCH("a*",{"abc"},0)', {}, { maxRunSteps: 14 }).value).toBe('limit');
  });

  test('the matcher counts each loop: a long text meets the step cap', () => {
    const cells = { A1: 'a'.repeat(40) };
    const run = evalAt('MATCH("*a*a*a*b",A1:A1,0)', cells);
    expect(run.value).toBe('#N/A');
    // One resume point: at least one loop for each of the 40 code units, and each one counts.
    expect(run.steps).toBeGreaterThanOrEqual(40 + 4);
    const capped = (maxRunSteps: number) =>
      evalAt('MATCH("*a*a*a*b",A1:A1,0)', cells, { maxRunSteps }).value;
    expect(capped(run.steps)).toBe('#N/A');
    expect(capped(run.steps - 1)).toBe('limit');
  });

  test('a whole column reads the cells that exist, one step each', () => {
    const run = evalAt('MATCH(3,A:A,0)', column([1, 2, 3]));
    // 4 nodes, 1 area, 3 positions.
    expect({ value: run.value, steps: run.steps }).toEqual({ value: '3', steps: 8 });
  });
});

/** Whether `text` matches `pattern` of a, b, ?, and *: a reference by dynamic programming. */
function reference(pattern: string, text: string): boolean {
  let row = Array.from({ length: text.length + 1 }, (_, j) => j === 0);
  for (const p of pattern) {
    const next = Array.from({ length: text.length + 1 }, () => false);
    if (p === '*') next[0] = row[0]!;
    for (let j = 1; j <= text.length; j += 1) {
      const c = text[j - 1]!.toLowerCase();
      next[j] = p === '*' ? row[j]! || next[j - 1]! : row[j - 1]! && (p === '?' || p === c);
    }
    row = next;
  }
  return row[text.length]!;
}

describe('the matcher (design D5): linear, with no backtracking', () => {
  test('300 small patterns give the value of a reference matcher', () => {
    // mulberry32, a fixed seed: tiny patterns and texts of a, b, A, and B.
    let seed = 7;
    const next = () => {
      seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    const pick = (xs: string) => xs[Math.floor(next() * xs.length)]!;
    for (let i = 0; i < 300; i += 1) {
      const pattern = Array.from({ length: 1 + Math.floor(next() * 6) }, () => pick('ab?*')).join(
        ''
      );
      const text = Array.from({ length: Math.floor(next() * 7) }, () => pick('abAB')).join('');
      const expected = reference(pattern, text) ? '1' : '#N/A';
      // A pattern with no wildcard is plain text, so `~` keeps the one pattern form.
      const lookup = /[*?]/.test(pattern) ? pattern : `~${pattern}`;
      expect([pattern, text, value(`MATCH("${lookup}",A1:A1,0)`, { A1: text })]).toEqual([
        pattern,
        text,
        expected,
      ]);
    }
  });

  test('a long tail after a star: the steps grow with the text, not with its square', () => {
    const steps = [64, 128, 256].map((n) => {
      const run = evalAt('MATCH(X1,A1:A1,0)', { X1: `*${'a'.repeat(n)}b`, A1: 'a'.repeat(2 * n) });
      expect(run.value).toBe('#N/A');
      return run.steps;
    });
    expect(steps[2]! - steps[1]!).toBe(2 * (steps[1]! - steps[0]!));
  });

  test('a segment between stars: the search grows with the text, not with its square', () => {
    // A literal segment that grows with the text, by KMP; a segment with ? of one word, by a
    // shift-and scan. A segment with ? costs ceil(length / 32) steps for each code unit.
    const cases = [(n: number) => `*${'a'.repeat(n)}b*`, () => '*a?a?b*'];
    for (const pattern of cases) {
      const steps = [64, 128, 256].map((n) => {
        const run = evalAt('MATCH(X1,A1:A1,0)', { X1: pattern(n), A1: 'a'.repeat(2 * n) });
        expect(run.value).toBe('#N/A');
        return run.steps;
      });
      const [a, b, c] = steps as [number, number, number];
      expect([pattern(1), c - b]).toEqual([pattern(1), 2 * (b - a)]);
    }
  });

  test('a segment with ? between stars matches by one forward pass', () => {
    expect(value('MATCH("*a?c*",{"xxabcxx"},0)')).toBe('1');
    expect(value('MATCH("*a?c*",{"xxacxx"},0)')).toBe('#N/A');
    expect(value('MATCH("*ab*ab",{"abab"},0)')).toBe('1');
    expect(value('MATCH("*ab*ab",{"aba"},0)')).toBe('#N/A');
    const long = `*${'a?'.repeat(20)}b*`;
    expect(value(`MATCH("${long}",A1:A1,0)`, { A1: `${'ax'.repeat(20)}b` })).toBe('1');
    expect(value(`MATCH("${long}",A1:A1,0)`, { A1: `${'ax'.repeat(19)}b` })).toBe('#N/A');
  });

  test('each code unit of a text key counts before its characters are checked', () => {
    const steps = [1, 16, 128, 512].map(
      (n) => evalAt('MATCH("z*",A1:A1,0)', { A1: 'a'.repeat(n) }).steps
    );
    expect(steps.map((s) => s - steps[0]!)).toEqual([0, 15, 127, 511]);
    // A cap below the read of the key: the read gives limit, and no result.
    expect(evalAt('MATCH("z*",A1:A1,0)', { A1: 'a'.repeat(129) }, { maxRunSteps: 20 }).value).toBe(
      'limit'
    );
  });
});

describe('the key column of an array table is read where it is', () => {
  test('no copy: a match in the first row reads that key and its value only', () => {
    const items = Array.from({ length: 64 }, (_, i) => ({ kind: 'number', value: i }) as const);
    const reads: number[] = [];
    const array = {
      kind: 'array',
      rows: 32,
      cols: 2,
      items: new Proxy(items, {
        get(target, key, receiver) {
          if (typeof key === 'string' && /^\d+$/.test(key)) reads.push(Number(key));
          return Reflect.get(target, key, receiver);
        },
      }),
    } as const;
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 1 }));
    const call = LOOKUP.get('VLOOKUP')!.start(4, {
      kind: 'one',
      counter,
      values: () => {
        throw new Error('an array key is read in place');
      },
    });
    const args = [
      { kind: 'number', value: 0 },
      array,
      { kind: 'number', value: 2 },
      { kind: 'boolean', value: false },
    ] as const;
    args.forEach((arg, i) => call.take(i, arg));
    expect(call.value()).toEqual({ kind: 'number', value: 1 });
    expect({ reads, steps: counter.steps }).toEqual({ reads: [0, 1], steps: 1 });
  });
});

describe('INDEX of several areas (18.17.7.166)', () => {
  const cells = { A1: 1, A2: 2, B1: 3, B2: 4, C1: 5, C2: 6, D1: 7, D2: 8 };

  test('an absent area-number is 1', () => {
    expect(value('INDEX((A1:B2,C1:D2),2,2)', cells)).toBe('4');
    expect(value('INDEX((A1:B2,C1:D2),2,2,1)', cells)).toBe('4');
    expect(value('INDEX((A1:B2,C1:D2),2,2,2)', cells)).toBe('8');
  });

  test('a reference alone gives its area; an array alone is not calculated', () => {
    expect(value('SUM(INDEX((A1:B2,C1:D2)))', cells)).toBe('10');
    expect(value('SUM(INDEX((A1:B2,C1:D2),,,1))', cells)).toBe('10');
    expect(value('SUM(INDEX((A1:B2,C1:D2),,,2))', cells)).toBe('26');
    expect(value('INDEX(A1:A2)', cells)).toBe('2');
    expect(value('INDEX({1,2})')).toBe('function-not-calculated INDEX');
  });
});

describe('VLOOKUP gives a value (18.17.7.343)', () => {
  test('a sheet table and an array give the same value to the function around it', () => {
    const forms = [
      ['SUM', true, 'TRUE'],
      ['SUM', '3', '"3"'],
      ['COUNT', true, 'TRUE'],
      ['AVERAGE', '3', '"3"'],
    ] as const;
    for (const [name, cell, item] of forms) {
      const sheet = value(`${name}(VLOOKUP(1,A1:B1,2,FALSE))`, { A1: 1, B1: cell });
      const array = value(`${name}(VLOOKUP(1,{1,${item}},2,FALSE))`);
      expect([name, item, sheet]).toEqual([name, item, array]);
    }
    expect(value('SUM(VLOOKUP(1,A1:B1,2,FALSE))', { A1: 1, B1: true })).toBe('1');
  });

  test('an empty cell is the number 0 (design D3, the measured record)', () => {
    const cells = { A1: 1 };
    expect(value('VLOOKUP(1,A1:B1,2,FALSE)', cells)).toBe('0');
    expect(value('VLOOKUP(1,A1:B1,2,FALSE)=0', cells)).toBe('TRUE');
    expect(value('VLOOKUP(1,A1:B1,2,FALSE)=""', cells)).toBe('FALSE');
    expect(value('COUNT(VLOOKUP(1,A1:B1,2,FALSE))', cells)).toBe('1');
  });
});

describe('the measured lookups of task 6.4 (18.17.7.343, 18.17.7.204, 18.17.7.166)', () => {
  // The catalog forms: A1 = 1 and B1 = TRUE, "3", or no cell; or the array of the same values.
  const sources = [
    ['LogicalRef', 'A1:B1', { A1: 1, B1: true }],
    ['LogicalArray', '{1,TRUE}', {}],
    ['TextRef', 'A1:B1', { A1: 1, B1: '3' }],
    ['TextArray', '{1,"3"}', {}],
    ['EmptyRef', 'A1:B1', { A1: 1 }],
  ] as const;
  // [source, alone, SUM, COUNT, AVERAGE, COUNTA]. Each value is the record, except where a
  // comment names the subclause that states another one.
  const expected: Record<string, readonly string[]> = {
    // 18.17.7.343 returns the value of the cell, TRUE; the record holds the number 1.
    Logical: ['TRUE', '1', '1', '1', '1'],
    // 18.17.7.306 and 18.17.7.18 count an argument that is the text of a number, 3; the record
    // holds #VALUE! for SUM and AVERAGE.
    Text: ['"3"', '3', '1', '3', '1'],
    Empty: ['0', '0', '1', '0', '1'],
  };
  test('a reference and an array give the same values', () => {
    for (const [name, table, cells] of sources) {
      const lookup = `VLOOKUP(1,${table},2,FALSE)`;
      const got = [lookup, ...['SUM', 'COUNT', 'AVERAGE', 'COUNTA'].map((f) => `${f}(${lookup})`)];
      const want = expected[name.replace(/Ref|Array/, '')]!;
      expect([name, got.map((text) => value(text, cells))]).toEqual([name, [...want]]);
    }
  });

  test('an empty match type is 0, an exact match (`MatchEmptyType`)', () => {
    expect(value('MATCH(2.5,{1,2,3},)')).toBe('#N/A');
    expect(value('MATCH(2,{1,2,3},)')).toBe('2');
    expect(value('MATCH("b*",{"a","bc"},)')).toBe('2');
    expect(value('MATCH(1,{1},)')).toBe('1');
  });

  test('INDEX of two areas with no position, or no area-number, takes area 1', () => {
    const cells = { A1: 1, B1: 2, C1: 3, D1: 4, A2: 5, B2: 6, C2: 7, D2: 8 };
    expect(value('SUM(INDEX((A1:B2,C1:D2)))', cells)).toBe('14');
    expect(value('SUM(INDEX((A1:B2,C1:D2),2,2))', cells)).toBe('6');
  });
});

describe('the work of a text match (design D5, D6)', () => {
  /** The steps of `MATCH(X1,A1:A1,0)` with the lookup text `x` and the key text `a`. */
  const steps = (x: string, a: string, maxRunSteps?: number) =>
    evalAt('MATCH(X1,A1:A1,0)', { X1: x, A1: a }, maxRunSteps ? { maxRunSteps } : undefined);

  test('a segment of L units with ? reads each code unit for ceil(L / 32) steps', () => {
    // No match: the search reads all n code units of the key. Doubling n adds n steps for the
    // read of the key and n * ceil(L / 32) for the search: linear in n for each L.
    for (const length of [2, 32, 33, 64, 65, 128]) {
      const x = `*${'a'.repeat(length - 2)}?b*`;
      const [one, two] = [256, 512].map((n) => steps(x, 'a'.repeat(n)));
      expect([one!.value, two!.value]).toEqual(['#N/A', '#N/A']);
      expect([length, two!.steps - one!.steps]).toEqual([
        length,
        256 * (1 + Math.ceil(length / 32)),
      ]);
    }
  });

  test('a segment longer than the text reads none of it', () => {
    const x = `*${'a'.repeat(298)}?b*`;
    const [one, two] = [100, 200].map((n) => steps(x, 'a'.repeat(n)));
    // Only the read of the key: 100 more code units.
    expect(two!.steps - one!.steps).toBe(100);
  });

  test('the bound counts before the work: the run step cap ends a long search', () => {
    const x = `*${'a'.repeat(126)}?b*`;
    const run = steps(x, 'a'.repeat(512));
    expect(run.value).toBe('#N/A');
    expect(steps(x, 'a'.repeat(512), run.steps).value).toBe('#N/A');
    expect(steps(x, 'a'.repeat(512), run.steps - 1).value).toBe('limit');
  });

  test('the first search row respects the first unit and starts at the end of the last match', () => {
    for (const [pattern, key, answer] of [
      ['*?*', 'a', '1'],
      ['*?*', '', '#N/A'],
      ['*a?*', 'Bc', '#N/A'],
      ['*a?*', 'bAc', '1'],
      ['*?b*', 'aB', '1'],
      ['a*?*z', 'abz', '1'],
      ['a*?*z', 'az', '#N/A'],
      ['*a?*b?*', 'Abbc', '1'],
      ['*a?*b?*', 'Abc', '#N/A'],
    ] as const) {
      const result = steps(pattern, key);
      expect([pattern, key, result.value]).toEqual([pattern, key, answer]);
      expect(steps(pattern, key, result.steps).value).toBe(answer);
      expect(steps(pattern, key, result.steps - 1).value).toBe('limit');
    }
  });

  test('the minimum search charge precedes the state and preserves shorter and anchored paths', () => {
    // At 560 words the shortest possible search needs more than 10,000,000 steps.
    const n = 17_889;
    const pattern = 'a'.repeat(n - 1) + '?';
    const key = 'a'.repeat(n);
    const impossible = steps('*' + pattern + '*', key);
    expect(impossible.value).toBe('limit');
    expect(impossible.steps).toBeLessThan(100_000);
    expect(steps('*' + pattern + '*', key.slice(1)).value).toBe('#N/A');
    expect(steps(pattern + '*', key).value).toBe('1');
    expect(steps('*' + pattern, key).value).toBe('1');
  });

  test('the compile of a pattern is linear in its length', () => {
    // A key of one code unit: no search. Each segment unit is read three times (the lookup
    // text, the compile pass, and the segment pass), and each mask counts ceil(L / 32).
    const costs = [64, 128, 256].map((length) => steps(`*${'a?'.repeat(length / 2)}*`, 'b').steps);
    expect(costs[2]! - costs[1]!).toBe(2 * (costs[1]! - costs[0]!));
    // 64 more units: 3 x 64 reads, and 2 more words in each of the 2 masks ("A" and ?).
    expect(costs[1]! - costs[0]!).toBe(3 * 64 + 2 * 2);
  });

  test('plain texts: the same length compares each pair once; another length reads no pair', () => {
    for (const n of [1, 64, 512]) {
      const a = 'a'.repeat(n);
      // The lookup text, the key, and n pairs.
      expect(steps(a, a).steps - steps('a', 'a').steps).toBe(3 * (n - 1));
      // The lookup text of n + 1 units and the key of n: no pair is compared.
      expect(steps(`${a}a`, a).steps - steps('aa', 'a').steps).toBe(2 * (n - 1));
    }
  });

  test('text outside ASCII counts its code units before the check gives text-locale', () => {
    // The lookup text, and then a text key: each read counts, also when the check stops.
    const lookup = [1, 101].map((n) => steps(`${'a'.repeat(n)}\u00e9`, 'a'));
    expect([lookup[0]!.value, lookup[1]!.steps - lookup[0]!.steps]).toEqual(['text-locale', 100]);
    const key = [1, 101].map((n) => steps('a', `${'a'.repeat(n)}\u00e9`));
    expect([key[0]!.value, key[1]!.steps - key[0]!.steps]).toEqual(['text-locale', 100]);
  });

  test('an approximate match compares the pairs that it can read', () => {
    const run = (n: number) => evalAt('MATCH(X1,A1:A2)', { X1: 'b', A1: 'a', A2: 'a'.repeat(n) });
    // A2 is after A1: the order compares 1 pair, and A2 against the lookup value 1 pair.
    const [one, two] = [100, 200].map((n) => run(n));
    expect([one!.value, two!.value]).toEqual(['2', '2']);
    // Only the read of A2: 100 more code units.
    expect(two!.steps - one!.steps).toBe(100);
  });
});
