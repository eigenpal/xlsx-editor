// A field receiver can be a reference (ECMA-376 Part 1, 18.17.2.3),
// a computed value or a bound name (18.17.2.5). The extension to
// 18.17.2.4 keeps the method separate from names and the text of x:f
// (18.3.1.40, CT_CellFormula) separate from its calculated result.
import { test, expect } from 'bun:test';
import { readFormulaInput, moveCopiedFormula, qualifyFormula } from '../format.ts';
import { tokenizeFormula, MAX_FORMULA_LENGTH } from '../tokenizer.ts';

test('a field suffix keeps its cell, range and quoted arguments through translation', () => {
  for (const [before, after] of [
    [
      'a1.SetFields("ref",b2).GetFieldValues("ref")',
      'B2.SETFIELDS("ref",C3).GETFIELDVALUES("ref")',
    ],
    ['(a1+b1).SetFields("B2",d1).GetFields()', '(B2+C2).SETFIELDS("B2",E2).GETFIELDS()'],
    ['Src!$a1.HasField(b$2)', 'Src!$A2.HASFIELD(C$2)'],
    ['a1:b2.SetNumberFormat("A1")', 'B2:C3.SETNUMBERFORMAT("A1")'],
    [
      '"name.SetIcon()".SetFields("A1",a1).GetFieldNames()',
      '"name.SetIcon()".SETFIELDS("A1",B2).GETFIELDNAMES()',
    ],
    ['a1.SetIcon(1).RemoveFields("f")', 'B2.SETICON(1).REMOVEFIELDS("f")'],
    ['entity("A1","name",a1).SetEntityText(b1)', '_xlfn.ENTITY("A1","name",B2).SETENTITYTEXT(C2)'],
    [
      'LET(item,(5).SetFields("id",a1),item.GetFieldValues("id"))',
      '_xlfn.LET(_xlpm.item,(5).SETFIELDS("id",B2),_xlpm.item.GETFIELDVALUES("id"))',
    ],
  ] as const) {
    const entered = readFormulaInput(before);
    expect(entered.ok, before).toBe(true);
    if (!entered.ok) continue;
    expect(readFormulaInput(entered.text)).toEqual(entered);
    expect(moveCopiedFormula(entered.text, { rows: 1, cols: 1 })).toEqual({
      ok: true,
      text: after,
    });
    expect(readFormulaInput(after)).toEqual({ ok: true, text: after });
  }
  expect(qualifyFormula('A1.SETFIELDS("A1",B1).GETFIELDVALUES("A1")', 'Source!')).toEqual({
    ok: true,
    text: 'Source!A1.SETFIELDS("A1",Source!B1).GETFIELDVALUES("A1")',
  });
});
test('a method cannot supply its own receiver, omit a required argument or change a dotted name', () => {
  for (const s of [
    '.GetFields(A1)',
    '+.GetFields()',
    'A1 .SetIcon()',
    '(A1).unknown()',
    '(A1).GetFieldNames(3)',
    'A1.GetFieldValues(,1)',
    'A1.SetFields("x")',
    'A1.SetFields("x",1,"y")',
    'A1.SetFields("x",)',
    'A1.HasField()',
    'A1.RemoveFields()',
    'A1.SetEntityText()',
    'A1.SetIcon(2,3)',
    'A1.SetNumberFormat(1,2)',
    'A1.ſetIcon(1)',
    '(1).ſetFields("x",1)',
    '_xlfn..GetFields(A1)',
    '_xlfn.SetFields(A1,B2)',
    'A1..GetFields()',
    '_xlfn._xlws..SetFields(A1,B2)',
    '(1).SetFields("x",1)(2)',
    'ENTITY("x","a",1,"b")',
    'ENTITY("x","a",1,,"b")',
    '42.SetFields("f",2)',
    '(1).SetIcon(1).SetIcon(,)',
  ])
    expect(readFormulaInput(s).ok, s).toBe(false);
  for (const s of [
    'A1.SetFields',
    'my.value',
    '_xlfn.FORECAST.ETS(A1,B1:B2,C1:C2)',
    '"a.GetFields(x)"',
  ]) {
    const result = tokenizeFormula(s);
    expect(result.ok).toBe(true);
    if (result.ok)
      expect(result.tokens.some((t) => t.kind === 'function' && t.text.startsWith('.'))).toBe(
        false
      );
  }
  expect(readFormulaInput('(2)' + '.SetIcon()'.repeat(MAX_FORMULA_LENGTH)).ok).toBe(false);
});
