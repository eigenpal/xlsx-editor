/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TEXTBEFORE, TEXTAFTER and TEXTSPLIT of the extra text family. The expected values are the
// readings that the family states (`split.ts`): no subclause of ECMA-376 defines these names.
// The array of TEXTSPLIT reaches a formula only through a function that takes several values:
// INDEX (18.17.7.166) and COUNTA (18.17.7.53) here.
import { describe, expect, test } from 'bun:test';
import { evalX, run, value } from './extra-eval';

const NOT_BEFORE = 'function-not-calculated TEXTBEFORE';
const NOT_AFTER = 'function-not-calculated TEXTAFTER';
const NOT_SPLIT = 'function-not-calculated TEXTSPLIT';

/** Each item of a TEXTSPLIT call, row by row, as INDEX reads it. */
function grid(call: string, rows: number, cols: number) {
  const out: string[][] = [];
  for (let r = 1; r <= rows; r += 1) {
    const line: string[] = [];
    for (let c = 1; c <= cols; c += 1) line.push(value(`INDEX(${call},${r},${c})`));
    out.push(line);
  }
  return out;
}

describe('TEXTBEFORE and TEXTAFTER', () => {
  test('take the text before or after a match, from the left or from the right', () => {
    expect(value('TEXTBEFORE("a-b-c","-")')).toBe('"a"');
    expect(value('TEXTAFTER("a-b-c","-")')).toBe('"b-c"');
    expect(value('TEXTBEFORE("a-b-c","-",2)')).toBe('"a-b"');
    expect(value('TEXTAFTER("a-b-c","-",2)')).toBe('"c"');
    expect(value('TEXTBEFORE("a-b-c","-",-1)')).toBe('"a-b"');
    expect(value('TEXTAFTER("a-b-c","-",-1)')).toBe('"c"');
    expect(value('TEXTAFTER("a-b-c","-",-2)')).toBe('"b-c"');
    expect(value('_xlfn.TEXTBEFORE("key=value","=")')).toBe('"key"');
    expect(value('TEXTAFTER("a::b","::")')).toBe('"b"');
    expect(value('TEXTBEFORE("-a","-")')).toBe('""');
    expect(value('TEXTAFTER("a-","-")')).toBe('""');
    expect(value('TEXTBEFORE(12345,3)')).toBe('"12"');
  });

  test('fewer matches give if_not_found, else #N/A; if_not_found is read only then', () => {
    expect(value('TEXTBEFORE("a-b","x")')).toBe('#N/A');
    expect(value('TEXTBEFORE("a-b","-",2)')).toBe('#N/A');
    expect(value('TEXTBEFORE("a-b","x",1,0,0,"none")')).toBe('"none"');
    expect(value('TEXTAFTER("a-b","x",1,0,0,7)')).toBe('7');
    expect(value('TEXTAFTER("a-b","x",1,0,0,#DIV/0!)')).toBe('#DIV/0!');
    // A match does not evaluate if_not_found, so its error or its input does not stop the call.
    expect(value('TEXTBEFORE("a-b","-",1,0,0,#DIV/0!)')).toBe('"a"');
    const found = evalX('TEXTBEFORE("a-b","-",1,0,0,A1)', { cells: { A1: { f: 'NOW()' } } });
    expect(found.value).toBe('"a"');
    expect(found.events).toEqual([]);
    expect(found.reads).toEqual([]);
    const missing = evalX('TEXTBEFORE("a-b","x",1,0,0,A1)', { cells: { A1: { f: 'NOW()' } } });
    expect(missing.value).toBe('input-not-calculated A1');
    expect(missing.events).toEqual(['A1']);
  });

  test('if_not_found that is empty, an empty cell or several cells is not calculated', () => {
    expect(value('TEXTBEFORE("a-b","x",1,0,0,)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","x",1,0,0,Z9)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","x",1,0,0,{1,2})')).toBe(NOT_BEFORE);
  });

  test('instance_num 0 and a magnitude above the length are #VALUE!', () => {
    expect(value('TEXTBEFORE("a-b","-",0)')).toBe('#VALUE!');
    expect(value('TEXTBEFORE("a-b","-",4)')).toBe('#VALUE!');
    expect(value('TEXTAFTER("a-b","-",-4)')).toBe('#VALUE!');
    expect(value('TEXTBEFORE("a-b","-",3)')).toBe('#N/A');
    expect(value('TEXTBEFORE("a-b","-",1E+300)')).toBe('#VALUE!');
  });

  test('modes without a verified reading are not calculated', () => {
    expect(value('TEXTBEFORE("a-b","-",1.5)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","-",,0)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","-",1,2)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","-",1,0,1)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","-",1,0,2)')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("a-b","")')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE("","-")')).toBe(NOT_BEFORE);
    expect(value('TEXTAFTER("a--b","-",{1,2})')).toBe(NOT_AFTER);
    expect(value('TEXTAFTER("a-b",{"-","+"})')).toBe(NOT_AFTER);
    // Overlapping matches have no verified count.
    expect(value('TEXTAFTER("aaa","aa")')).toBe(NOT_AFTER);
    expect(value('TEXTAFTER("aa-aa","aa")')).toBe('"-aa"');
  });

  test('empty optional modes are 0; an absent instance is 1', () => {
    expect(value('TEXTBEFORE("a-b-c","-",2,,)')).toBe('"a-b"');
    expect(value('TEXTAFTER("aXb","x",1,,)')).toBe('#N/A');
  });

  test('match_mode 1 ignores ASCII case, and other text is text-locale', () => {
    expect(value('TEXTAFTER("aXb","x",1,1)')).toBe('"b"');
    expect(value('TEXTBEFORE("aXbxc","x",2,1)')).toBe('"aXb"');
    expect(value('TEXTAFTER("aXb","x")')).toBe('#N/A');
    expect(value('TEXTAFTER("éXb","x",1,1)')).toBe('text-locale');
    expect(value('TEXTAFTER("éXb","X",1,0)')).toBe('"b"');
  });

  test('stops: an unsupported argument first, then the leftmost error, then conversions', () => {
    expect(value('TEXTBEFORE(#N/A,#DIV/0!)')).toBe('#N/A');
    expect(value('TEXTBEFORE(#N/A,{"-","+"})')).toBe(NOT_BEFORE);
    expect(value('TEXTBEFORE(1.5,#N/A)')).toBe('#N/A');
    expect(value('TEXTBEFORE(1.5,"-")')).toBe('text-conversion');
    expect(value('TEXTBEFORE("a-b","-",#REF!)')).toBe('#REF!');
    expect(value('TEXTBEFORE(TRUE,"-",0)')).toBe('text-conversion');
  });

  test('the scan counts each compared position before it runs', () => {
    const cells = { A1: `${run('a', 3000)}-b` };
    expect(evalX('TEXTAFTER(A1,"-")', { cells }).value).toBe('"b"');
    expect(evalX('TEXTAFTER(A1,"-")', { cells, limits: { maxRunSteps: 2000 } }).value).toBe(
      'limit'
    );
  });
});

describe('TEXTSPLIT', () => {
  test('gives no value where one value is expected, and reads no argument', () => {
    const got = evalX('TEXTSPLIT(A1,",")', { cells: { A1: 'a,b' } });
    expect(got.value).toBe(NOT_SPLIT);
    expect(got.reads).toEqual([]);
    expect(value('LEN(TEXTSPLIT("a,b",","))')).toBe(NOT_SPLIT);
  });

  test('splits columns, and rows with a row delimiter', () => {
    expect(grid('TEXTSPLIT("a,b,c",",")', 1, 3)).toEqual([['"a"', '"b"', '"c"']]);
    expect(grid('TEXTSPLIT("a,b;c,d",",",";")', 2, 2)).toEqual([
      ['"a"', '"b"'],
      ['"c"', '"d"'],
    ]);
    expect(value('INDEX(TEXTSPLIT("a,b,c",","),1,4)')).toBe('#REF!');
    expect(value('COUNTA(TEXTSPLIT("a,b,c",","))')).toBe('3');
    expect(value('INDEX(_xlfn.TEXTSPLIT("1|2","|"),1,2)')).toBe('"2"');
    expect(grid('TEXTSPLIT("a,,b",",")', 1, 3)).toEqual([['"a"', '""', '"b"']]);
  });

  test('a short row takes pad_with, else #N/A; pad_with is read only then', () => {
    expect(grid('TEXTSPLIT("a,b;c",",",";")', 2, 2)).toEqual([
      ['"a"', '"b"'],
      ['"c"', '#N/A'],
    ]);
    expect(value('INDEX(TEXTSPLIT("a,b;c",",",";",,,"p"),2,2)')).toBe('"p"');
    expect(value('INDEX(TEXTSPLIT("a,b;c",",",";",,,0),2,2)')).toBe('0');
    expect(value('INDEX(TEXTSPLIT("a,b;c,d",",",";",,,#DIV/0!),2,2)')).toBe('"d"');
    expect(value('INDEX(TEXTSPLIT("a,b;c",",",";",,,),1,1)')).toBe(NOT_SPLIT);
    expect(value('INDEX(TEXTSPLIT("a,b;c",",",";",,,Z9),1,1)')).toBe(NOT_SPLIT);
  });

  test('ignore_empty TRUE drops each empty cell and each row with no cell left', () => {
    expect(grid('TEXTSPLIT("a,,b",",",,TRUE)', 1, 2)).toEqual([['"a"', '"b"']]);
    expect(value('COUNTA(TEXTSPLIT("a,,b",",",,TRUE))')).toBe('2');
    expect(grid('TEXTSPLIT("a;;b",",",";",TRUE)', 2, 1)).toEqual([['"a"'], ['"b"']]);
    expect(value('COUNTA(TEXTSPLIT(",,,",",",,TRUE))')).toBe(NOT_SPLIT);
  });

  test('match_mode 1 ignores ASCII case', () => {
    expect(grid('TEXTSPLIT("aXbxc","x",,,1)', 1, 3)).toEqual([['"a"', '"b"', '"c"']]);
    expect(value('COUNTA(TEXTSPLIT("aXbxc","x"))')).toBe('2');
    expect(value('COUNTA(TEXTSPLIT("éXb","x",,,1))')).toBe('text-locale');
  });

  test('delimiters without a verified reading are not calculated', () => {
    expect(value('COUNTA(TEXTSPLIT("a,b",""))')).toBe(NOT_SPLIT);
    expect(value('COUNTA(TEXTSPLIT("a,b",",",""))')).toBe(NOT_SPLIT);
    expect(value('COUNTA(TEXTSPLIT("",","))')).toBe(NOT_SPLIT);
    expect(value('COUNTA(TEXTSPLIT("a,b",{",",";"}))')).toBe(NOT_SPLIT);
    expect(value('COUNTA(TEXTSPLIT("a,b",",",","))')).toBe(NOT_SPLIT);
    expect(value('COUNTA(TEXTSPLIT("a,;b",",",",;"))')).toBe(NOT_SPLIT);
    // No row is short, so the empty pad_with is not read.
    expect(value('COUNTA(TEXTSPLIT("a--b","--",,,,))')).toBe('2');
    expect(value('COUNTA(TEXTSPLIT("a---b","--"))')).toBe(NOT_SPLIT);
    expect(value('COUNTA(TEXTSPLIT("a,b",",",,,2))')).toBe(NOT_SPLIT);
  });

  test('stops: an unsupported argument first, then the leftmost error', () => {
    expect(value('COUNTA(TEXTSPLIT(#N/A,{",",";"}))')).toBe(NOT_SPLIT);
    expect(value('INDEX(TEXTSPLIT(#N/A,#REF!),1,1)')).toBe('#N/A');
    expect(value('INDEX(TEXTSPLIT("a",#REF!),1,1)')).toBe('#REF!');
    expect(value('COUNTA(TEXTSPLIT(1.5,","))')).toBe('text-conversion');
  });

  test('each item counts one step before the array exists', () => {
    // One row of 100 cells and 100 rows of one cell give 101 rows of 100 items; COUNTA counts
    // the #N/A of each padded cell.
    const text = `${run('a,', 99)}a;${run('b;', 99)}b`;
    const cells = { A1: text };
    const call = 'COUNTA(TEXTSPLIT(A1,",",";"))';
    expect(evalX(call, { cells }).value).toBe('10100');
    expect(evalX(call, { cells, limits: { maxRunSteps: 9000 } }).value).toBe('limit');
  });
});
