// Entry, stored text and translation for x:f (CT_CellFormula, 18.3.1.40).
// The call grammar and names follow ECMA-376 Part 1, 18.17.2.3 to 18.17.2.5.
import { expect, test } from 'bun:test';
import { formulaEditText, readFormulaInput, moveCopiedFormula, moveFormula } from '../format.ts';

function encode(text: string) {
  const read = readFormulaInput(text);
  if (!read.ok) throw Error(text + ' ' + read.problem + ' at ' + read.at);
  return read.text;
}

test('worksheet positions and formula text keep their references when copied', () => {
  const entered = 'IF(ISFORMULA(B1),FORMULATEXT(B1),SHEET()+SHEETS())';
  const stored = 'IF(_xlfn.ISFORMULA(B1),_xlfn.FORMULATEXT(B1),_xlfn.SHEET()+_xlfn.SHEETS())';
  expect(encode(entered)).toBe(stored);
  expect(formulaEditText(stored)).toBe(entered);
  expect(encode(formulaEditText(stored))).toBe(stored);
  expect(moveCopiedFormula(stored, { rows: 1, cols: 1 })).toMatchObject({
    ok: true,
    text: stored.replaceAll('B1', 'C2'),
  });
  expect(formulaEditText('_xlfn.SHEET("_xlfn.SHEET")')).toBe('SHEET("_xlfn.SHEET")');
  for (const input of ['ISFORMULA()', 'FORMULATEXT()', 'SHEET(A1,B1)', 'SHEETS(A1,B1)']) {
    expect(readFormulaInput(input).ok).toBe(false);
    expect(formulaEditText('_xlfn.' + input)).toBe('_xlfn.' + input);
  }
});

test('checked calls store one prefix, including the sheet function prefix where required', () => {
  for (const [text, stored] of [
    ['xlookup(a1,$C$1:$C$2,$B$1:$B$2,,0)', '_xlfn.XLOOKUP(A1,$C$1:$C$2,$B$1:$B$2,,0)'],
    ['sum(filter(a1:a3,a1:a3>0))', 'SUM(_xlfn._xlws.FILTER(A1:A3,A1:A3>0))'],
    ['ROWS(sort(unique(A1:A5)))', 'ROWS(_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A5)))'],
    ['index(sortby(A1:A2,B1:B2,,C1:C2,-1),1)', 'INDEX(_xlfn.SORTBY(A1:A2,B1:B2,,C1:C2,-1),1)'],
    [
      'let(k,A1,ifna(xmatch(k,C1:C2),0))',
      '_xlfn.LET(_xlpm.k,A1,_xlfn.IFNA(_xlfn.XMATCH(_xlpm.k,C1:C2),0))',
    ],
    ['sum(take(A1:B3,,1))', 'SUM(_xlfn.TAKE(A1:B3,,1))'],
    ['sum(sequence(,2))', 'SUM(_xlfn.SEQUENCE(,2))'],
    ['SUM(randarray())', 'SUM(_xlfn.RANDARRAY())'],
    ['textafter(A1,"-",,0,,B1)', '_xlfn.TEXTAFTER(A1,"-",,0,,B1)'],
    ['ifs(A1,1,B1,2)', '_xlfn.IFS(A1,1,B1,2)'],
    ['maxifs(A1:A2,B1:B2,">1",C1:C2,1)', '_xlfn.MAXIFS(A1:A2,B1:B2,">1",C1:C2,1)'],
    ['_XLFN._XLWS.sort(A1)', '_xlfn._xlws.SORT(A1)'],
    ['randarray(,,1,3,TRUE)', '_xlfn.RANDARRAY(,,1,3,TRUE)'],
  ] as const) {
    expect(encode(text)).toBe(stored);
    expect(encode(stored)).toBe(stored);
  }
});

test('copy moves relative addresses while preserving sheet qualifiers, strings and absolute anchors', () => {
  const stored = encode('SUM(FILTER(Data!A1:$B$4,Data!C1:C4="_xlfn.SORT"))');
  const copy = moveCopiedFormula(stored, { rows: 1, cols: 2 });
  expect(copy).toEqual({
    ok: true,
    text: 'SUM(_xlfn._xlws.FILTER(Data!C2:$B$4,Data!E2:E5="_xlfn.SORT"))',
  });
  if (copy.ok) expect(encode(copy.text)).toBe(copy.text);
  expect(moveFormula('_xlfn._xlws.UNIQUE(A1)', { rows: 1, cols: 1 })).toEqual({
    ok: true,
    text: '_xlfn._xlws.UNIQUE(B2)',
  });
});

test('bad slots, wrong aliases and an extra invocation remain invalid', () => {
  for (const text of [
    'XLOOKUP(A1,A2)',
    'XLOOKUP(A1,,A3)',
    'XLOOKUP(A1,A2,A3,,,,1)',
    'FILTER(A1,)',
    'SORTBY(A1,A2,1,,1)',
    'SORTBY(A1,,1)',
    'VSTACK(A1,,A2)',
    'TAKE(A1,)',
    'DROP(A1,,)',
    'EXPAND(A1,,,2)',
    'SEQUENCE(,,3)',
    'RANDARRAY(1,1,1,1,1,1)',
    'IFS(A1,2,A2)',
    'SWITCH(A1,A2)',
    'MAXIFS(A1,A2,1,A3)',
    'MINIFS(A1,A2,)',
    'TEXTSPLIT(A1,)',
    'IFNA(A1,)',
    '_xlfn.FILTER(A1,A1)',
    '_xlws.SORT(A1)',
    '_xlfn._xlws.UNIQUE(A1)',
    '_xlfn._xlws.SUM(A1)',
    '_xlfn._xlfn.IFNA(A1,1)',
    '_xlpm.XMATCH(A1,B1)',
    '_xlfn._xlws._xlws.SORT(A1)',
    'UNIQUE(A1)(A2)',
    'ſort(A1)',
    'ıfna(1,2)',
  ])
    expect(readFormulaInput(text).ok).toBe(false);
});

test('a defined name cannot receive a different meaning from an input prefix', () => {
  for (const name of ['FILTER', '_XLFN.FILTER', '_XLFN._XLWS.FILTER']) {
    const scope = {
      sheets: new Set<string>(),
      externals: 0,
      tables: new Set<string>(),
      names: new Set([name]),
    };
    for (const spelling of ['FILTER', '_xlfn._xlws.FILTER'])
      expect(readFormulaInput(spelling + '(A1,B1)', scope)).toMatchObject({
        ok: false,
        problem: 'unsupported-function',
      });
  }
});

test('paired arguments stop at the last complete pair', () => {
  const pair = Array.from({ length: 127 }, () => '1,2').join(',');
  for (const text of ['IFS(' + pair + ')', 'MINIFS(A1,' + pair + ')', 'MAXIFS(A1,' + pair + ')']) {
    expect(encode(text)).toBe('_xlfn.' + text);
    expect(readFormulaInput(text.slice(0, -1) + ',1,2)').ok).toBe(false);
  }
});
