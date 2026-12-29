/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The string calls of the scalar text family: LENB (ECMA-376 Part 1, 18.17.7.194), LEFTB
// (18.17.7.192), RIGHTB (18.17.7.276), MIDB (18.17.7.211), FIND (18.17.7.119), FINDB
// (18.17.7.120), SEARCH (18.17.7.285), SEARCHB (18.17.7.286), REPLACE (18.17.7.272), REPLACEB
// (18.17.7.273), REPT (18.17.7.274) and SUBSTITUTE (18.17.7.304).
import { describe, expect, test } from 'bun:test';
import { evalText, value } from './text-eval';

const cases = (rows: readonly (readonly [string, string])[]) => {
  for (const [formula, want] of rows) expect([formula, value(formula)]).toEqual([formula, want]);
};

describe('the examples of each subclause', () => {
  test('the byte calls, with 1-byte characters', () => {
    const cells = { A10: 'xyz123', B10: 'abc' };
    cases([
      ['LEFTB("abcdef",2)', '"ab"'],
      ['LENB("abc")', '3'],
      ['MIDB("abcdef",3,2)', '"cd"'],
      ['MIDB("abcdef",4,5)', '"def"'],
      ['RIGHTB("abcdef",2)', '"ef"'],
    ]);
    expect(value('LEFTB(A10,4)', { cells })).toBe('"xyz1"');
    expect(value('LENB(B10)', { cells })).toBe('3');
    expect(value('MIDB(A10,4,1)', { cells })).toBe('"1"');
    expect(value('RIGHTB(A10,4)', { cells })).toBe('"z123"');
  });

  test('FIND, FINDB, SEARCH and SEARCHB', () => {
    const cells = { A10: 'de', B10: 'abcdef' };
    cases([
      ['FIND("de","abcdef")', '4'],
      ['FINDB("de","abcdef")', '4'],
      ['SEARCH("de","abcdEF")', '4'],
      ['SEARCH("?c*e","abcdEF")', '2'],
      ['SEARCHB("de","abcdEF")', '4'],
      ['SEARCHB("?c*e","abcdEF")', '2'],
    ]);
    expect(value('FIND(A10,B10)', { cells })).toBe('4');
    expect(value('FINDB(A10,B10)', { cells })).toBe('4');
  });

  test('REPLACE, REPLACEB, REPT and SUBSTITUTE', () => {
    for (const name of ['REPLACE', 'REPLACEB']) {
      cases([
        [`${name}("abcdefghijk",3,4,"XY")`, '"abXYghijk"'],
        [`${name}("abcdefghijk",3,1,"12345")`, '"ab12345defghijk"'],
        [`${name}("abcdefghijk",15,4,"XY")`, '"abcdefghijkXY"'],
      ]);
    }
    cases([
      ['REPT("ABC",3)', '"ABCABCABC"'],
      ['LEN(REPT("ABC",0))', '0'],
      ['SUBSTITUTE("abcaaabca","a","xx")', '"xxbcxxxxxxbcxx"'],
      ['SUBSTITUTE("abcaaabca","a","xx",3)', '"abcaxxabca"'],
    ]);
  });
});

describe('the probe cells and the bounds of each argument', () => {
  test('LEFTB, RIGHTB, LENB and MIDB', () => {
    cases([
      ['LEFTB("abcdef")', '"a"'],
      ['LEFTB("abcdef",)', '""'],
      ['LEFTB(Z1,2)', '""'],
      ['LEFTB(Z4,2)', '"x"'],
      ['LEFTB(Z5,2)', '#N/A'],
      ['LEFTB("abcdef",Z1)', '""'],
      ['LEFTB("abcdef",Z2)', '"a"'],
      ['LEFTB("abcdef",Z3)', '"ab"'],
      ['LEFTB("abcdef",Z4)', '#VALUE!'],
      ['LEFTB("abcdef",Y1:Y3)', '"ab"'],
      ['LEFTB("abc",-1)', '#VALUE!'],
      ['LEFTB("abc",10)', '"abc"'],
      ['LEFTB("abc",0)', '""'],
      ['RIGHTB("abcdef")', '"f"'],
      ['RIGHTB("abcdef",)', '""'],
      ['RIGHTB("abcdef",Z2)', '"f"'],
      ['RIGHTB("abc",-1)', '#VALUE!'],
      ['RIGHTB("abc",10)', '"abc"'],
      ['LENB(Z1)', '0'],
      ['LENB(Z3)', '1'],
      ['LENB(Z5)', '#N/A'],
      ['LENB("")', '0'],
      ['MIDB(Z1,3,2)', '""'],
      ['MIDB("abcdef",Z1,2)', '#VALUE!'],
      ['MIDB("abcdef",Z2,2)', '"ab"'],
      ['MIDB("abcdef",3,Z1)', '""'],
      ['MIDB("abcdef",3,Z2)', '"c"'],
      ['MIDB("abcdef",3,Z4)', '#VALUE!'],
      ['MIDB("abc",0,1)', '#VALUE!'],
      ['MIDB("abc",5,1)', '""'],
      ['MIDB("abc",1,-1)', '#VALUE!'],
    ]);
  });

  test('FIND, FINDB, SEARCH and SEARCHB', () => {
    for (const name of ['FIND', 'FINDB']) {
      cases([
        [`${name}("de","abcdef",1)`, '4'],
        [`${name}("de","abcdef",)`, '#VALUE!'],
        [`${name}(Z3,"abcdef",1)`, '#VALUE!'],
        [`${name}(Z5,"abcdef",1)`, '#N/A'],
        [`${name}("de",Z1,1)`, '#VALUE!'],
        [`${name}("de","abcdef",Z1)`, '#VALUE!'],
        [`${name}("de","abcdef",Z2)`, '4'],
        [`${name}("de","abcdef",Z3)`, '4'],
        [`${name}("de","abcdef",Z4)`, '#VALUE!'],
        [`${name}("de","abcdef",Y1:Y3)`, '4'],
        [`${name}("x","abc")`, '#VALUE!'],
        [`${name}("a","abc",0)`, '#VALUE!'],
        [`${name}("a","abc",4)`, '#VALUE!'],
        [`${name}("a","aba",2)`, '3'],
        [`${name}("C","abc")`, '#VALUE!'],
        [`${name}("a","abc",1.9)`, '1'],
      ]);
    }
    cases([
      ['SEARCH("D","abcdef",)', '#VALUE!'],
      ['SEARCH("D","abcdef",Z2)', '4'],
      ['SEARCH("?d","abcdef")', '3'],
      ['SEARCH("*","abc")', '1'],
      ['SEARCH("~*","a*b")', '2'],
      ['SEARCH("x","abc")', '#VALUE!'],
      ['SEARCH("a","abc",0)', '#VALUE!'],
      ['SEARCH("b*d","abcd")', '2'],
      ['SEARCH("~","a~b")', '2'],
      ['SEARCHB("?d","abcdef")', '3'],
    ]);
  });

  test('REPLACE, REPT and SUBSTITUTE', () => {
    cases([
      ['REPLACE("abcdef",2,3,"X")', '"aXef"'],
      ['REPLACE(Z1,2,3,"X")', '"X"'],
      ['REPLACE("abcdef",Z1,3,"X")', '#VALUE!'],
      ['REPLACE("abcdef",Z2,3,"X")', '"Xdef"'],
      ['REPLACE("abcdef",2,Z1,"X")', '"aXbcdef"'],
      ['REPLACE("abcdef",2,3,Z1)', '"aef"'],
      ['REPLACE("abcdef",2,3,Y1:Y3)', '"a2ef"'],
      ['REPLACE("abc",5,1,"X")', '"abcX"'],
      ['REPLACE("abc",0,1,"X")', '#VALUE!'],
      ['REPLACE("abc",1,-1,"X")', '#VALUE!'],
      ['REPLACE("abc",2,0,"X")', '"aXbc"'],
      ['REPLACE("abc",1.9,1,"X")', '"Xbc"'],
      ['REPLACEB("abcdef",2,3,"X")', '"aXef"'],
      ['REPLACEB("abc",0,1,"X")', '#VALUE!'],
      ['REPLACEB("abc",2,0,"X")', '"aXbc"'],
      ['REPT(Z1,3)', '""'],
      ['REPT(Z4,3)', '"xxx"'],
      ['REPT("ab",Z2)', '"ab"'],
      ['REPT("ab",Z4)', '#VALUE!'],
      ['REPT("ab",-1)', '#VALUE!'],
      ['REPT("ab",2.9)', '"abab"'],
      ['REPT("",5)', '""'],
      ['LEN(REPT("a",32767))', '32767'],
      ['SUBSTITUTE("aaa","a","b",2)', '"aba"'],
      ['SUBSTITUTE("aaa","a","b")', '"bbb"'],
      ['SUBSTITUTE("aaa","a","b",)', '#VALUE!'],
      ['SUBSTITUTE("aaa","a",Z1,2)', '"aa"'],
      ['SUBSTITUTE("aaa","a","b",Z1)', '#VALUE!'],
      ['SUBSTITUTE("aaa","a","b",Z2)', '"baa"'],
      ['SUBSTITUTE("aaa","a","b",Y1:Y3)', '"aba"'],
      ['SUBSTITUTE("aaa","a","b",0)', '#VALUE!'],
      ['SUBSTITUTE("aaa","a","b",3)', '"aab"'],
      ['SUBSTITUTE("aaa","x","b",4)', '"aaa"'],
      ['SUBSTITUTE("aAa","A","b")', '"aba"'],
      ['SUBSTITUTE("aaa","aa","b")', '"ba"'],
      ['SUBSTITUTE("aaa","a","b",1.9)', '"baa"'],
    ]);
  });
});

describe('results that a subclause states', () => {
  test('an empty string-1 is found at start-pos (18.17.7.119, 18.17.7.285)', () => {
    cases([
      ['FIND("","abc")', '1'],
      ['FINDB(Z1,"abcdef",1)', '1'],
      ['SEARCH("","abc",2)', '2'],
      ['SEARCHB("","abc",3)', '3'],
      ['FIND("","abc",3)', '3'],
      ['FIND("","abc",4)', '#VALUE!'],
    ]);
  });

  test('an empty string-1 is found in an empty string-2 at position 1', () => {
    for (const name of ['FIND', 'FINDB', 'SEARCH', 'SEARCHB']) {
      cases([
        [`${name}("",Z1)`, '1'],
        [`${name}("","")`, '1'],
        [`${name}(Z1,Z9)`, '1'],
        // An omitted start-pos is 1, so a given 1 is the same call.
        [`${name}("",Z1,1)`, '1'],
        [`${name}("",Z1,2)`, '#VALUE!'],
        [`${name}("",Z1,0)`, '#VALUE!'],
        [`${name}("a",Z1)`, '#VALUE!'],
      ]);
    }
  });

  test('REPLACEB appends past the end and reads any start text (18.17.7.273)', () => {
    cases([
      ['REPLACEB("abc",5,1,"X")', '"abcX"'],
      ['REPLACEB(Z1,2,3,"X")', '"X"'],
      ['REPLACEB(Z4,2,3,"X")', '"xX"'],
    ]);
  });
});

describe('boundaries and refusals', () => {
  test('the byte calls take ASCII text only', () => {
    cases([
      ['LENB("é")', 'text-locale'],
      ['LEFTB("aé",1)', 'text-locale'],
      ['RIGHTB("é",1)', 'text-locale'],
      ['MIDB("é",1,1)', 'text-locale'],
      ['FINDB("a","é")', 'text-locale'],
      ['SEARCHB("é","a")', 'text-locale'],
      ['REPLACEB("é",1,1,"x")', 'text-locale'],
      ['REPLACEB("a",1,1,"é")', '"é"'],
      ['SEARCH("É","é")', 'text-locale'],
      ['FIND("é","aé")', '2'],
    ]);
  });

  test('SEARCH wildcards, without backtracking past a failed leftmost start', () => {
    cases([
      ['SEARCH("a*c","xabxc")', '2'],
      ['SEARCH("a?c","abac")', '#VALUE!'],
      ['SEARCH("a*","xa")', '2'],
      ['SEARCH("*b","ab")', '1'],
      ['SEARCH("~?","a?b")', '2'],
      ['SEARCH("?","",1)', '#VALUE!'],
      ['SEARCH("a","bAc",3)', '#VALUE!'],
      ['SEARCH("a","bAc",2)', '2'],
      ['FIND("?","a?b")', '2'],
      ['FIND("*","ab")', '#VALUE!'],
    ]);
  });

  test('counts and occurrences that no text settles', () => {
    cases([
      // The example of 18.17.7.304 gives "bcbc" here, against its description of occurrence.
      ['SUBSTITUTE("abcaaabca","a","",10)', 'function-not-calculated SUBSTITUTE'],
      ['SUBSTITUTE("aaa","a","b",4)', 'function-not-calculated SUBSTITUTE'],
      ['SUBSTITUTE("aaa","","b")', 'function-not-calculated SUBSTITUTE'],
      ['SUBSTITUTE("aaa",Z1,"b",2)', 'function-not-calculated SUBSTITUTE'],
      ['SUBSTITUTE("aaa","a","b",0.5)', 'function-not-calculated SUBSTITUTE'],
      ['SUBSTITUTE("aaa","a","b",-1)', '#VALUE!'],
      ['LEFTB("abc",1E+300)', '"abc"'],
      ['MIDB("abc",1E+300,1E+300)', '""'],
      ['REPLACE("abc",1E+300,1E+300,"X")', '"abcX"'],
      ['FIND("a","abc",1E+300)', '#VALUE!'],
      ['REPT("ab",Z5)', '#N/A'],
      ['REPT(1.5,2)', 'text-conversion'],
    ]);
  });

  test('a result above 32,767 code units is refused (18.17.2.6)', () => {
    const cells = { A1: 'a'.repeat(20_000), B1: 'b'.repeat(12_767), C1: 'b'.repeat(12_768) };
    const run = (f: string) => evalText(f, { cells }).value;
    for (const name of ['REPLACE', 'REPLACEB']) {
      expect(run(`LEN(${name}(A1,1,0,B1))`)).toBe('32767');
      expect(run(`${name}(A1,1,0,C1)`)).toBe(`function-not-calculated ${name}`);
    }
    expect(run('LEN(SUBSTITUTE(A1&"x","x",B1))')).toBe('32767');
    expect(run('SUBSTITUTE(A1&"x","x",C1)')).toBe('function-not-calculated SUBSTITUTE');
    expect(run('REPT("ab",16384)')).toBe('function-not-calculated REPT');
  });

  test('a large count stops REPT before it builds the text', () => {
    const big = evalText('REPT("ab",1E+300)');
    expect(big.value).toBe('function-not-calculated REPT');
    expect(big.steps).toBeLessThan(10);
    expect(evalText('LEN(REPT("ab",1000))', { limits: { maxRunSteps: 2100 } }).value).toBe('2000');
    expect(evalText('LEN(REPT("ab",1000))', { limits: { maxRunSteps: 1900 } }).value).toBe('limit');
  });

  test('the text cap counts the result of the cell', () => {
    expect(evalText('REPT("ab",600)', { limits: { maxTextCodeUnits: 1199 } }).value).toBe('limit');
    expect(evalText('REPT("ab",600)', { limits: { maxTextCodeUnits: 1200 } }).value).toBe(
      `"${'ab'.repeat(600)}"`
    );
  });

  test('a SEARCH, a FIND and a SUBSTITUTE over long text reach the step cap', () => {
    const cells = { A1: 'a'.repeat(2000), B1: `${'a'.repeat(50)}b` };
    const run = (f: string, steps: number) =>
      evalText(f, { cells, limits: { maxRunSteps: steps } }).value;
    expect(run('SEARCH("a*b",A1)', 100_000)).toBe('#VALUE!');
    expect(run('FIND(B1,A1)', 100_000)).toBe('limit');
    expect(run('FIND(B1,A1)', 200_000)).toBe('#VALUE!');
    expect(run('SUBSTITUTE(A1,"a","bb")', 3000)).toBe('limit');
    expect(run('LEN(SUBSTITUTE(A1,"a","bb"))', 20_000)).toBe('4000');
  });
});
