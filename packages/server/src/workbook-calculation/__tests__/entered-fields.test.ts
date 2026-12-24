/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.3.1.4 (x:c, CT_Cell), 18.3.1.40 (x:f,
// CT_CellFormula) and 18.3.1.96 (x:v, ST_Xstring). Field expressions
// use the extension behavior in writer-fields.test.ts.
import { test, expect } from 'bun:test';
import { checkEntered } from './check-entered';
import { check, error, refuse, session, workbook } from './writer-functions';

test('a field formula preserves its form and saved result through the editor protocol', () => {
  checkEntered(
    'Inputs!C2.SetFields("Qty",Inputs!B4).GetFieldValues("qty")',
    'Inputs!C2.SETFIELDS("Qty",Inputs!B4).GETFIELDVALUES("qty")',
    2
  );
  checkEntered(
    'valuetotext(entity("a","Code",2).SetEntityText("b"))',
    '_xlfn.VALUETOTEXT(_xlfn.ENTITY("a","Code",2).SETENTITYTEXT("b"))',
    'b'
  );
  checkEntered('formatnumber(4,"000")+1', '_xlfn.FORMATNUMBER(4,"000")+1', 5);
  checkEntered(
    'fieldvalue(entity("x","a",32),"missing")',
    '_xlfn.FIELDVALUE(_xlfn.ENTITY("x","a",32),"missing")',
    error('#FIELD!')
  );
});
test('a field name and its amount can each invalidate the selected result', () => {
  const s = session(workbook('Inputs!C3.SetFields(Inputs!A2,Inputs!B4).GetFieldValues("Al")'));
  try {
    const verify = (value: number | null) => {
      expect(s.run().result.complete).toBe(true);
      expect(s.read()).toEqual(value === null ? error('#FIELD!') : { kind: 'number', value });
    };
    verify(2);
    s.edit('B4', { type: 'number', value: 21 }, 'Inputs');
    verify(21);
    s.edit('A2', { type: 'string', value: 'Bob' }, 'Inputs');
    verify(null);
    s.undo();
    verify(21);
    s.undo();
    verify(2);
  } finally {
    s.dispose();
  }
});

test('unrepresentable cell results, absent external data and malformed assignments keep the imported cache', () => {
  for (const text of [
    'ENTITY("x","a",3)',
    '(5).SetFields("x",1)',
    'FORMATNUMBER(6,"00")',
    '(3).SetIcon(2)',
    '(2).SetNumberFormat("00")',
    '(5).SetFields("x",2).GetFields()',
    '(2).SetFields({"a";"b"},{5,6}).GetFieldNames()',
    '(1).SetFields("x",4,"y").HasField("x")',
    '(1).SetFields("a",Inputs!C2:C7).HasField("a")',
    '(1).SetFields("x",Inputs!C:C).HasField("x")',
    '(1).SetFields("' + 'a'.repeat(256) + '",3).HasField("x")',
    'SUM(ENTITY("x","a",2)).GetFieldValues("a")',
    'ISNUMBER(ENTITY("item","a",1)).HasField("a")',
    'ERROR.TYPE((1).SetFields("a",2).GetFieldValues("b"))',
  ])
    refuse(text, 'function-not-calculated');
});
test('a cached scalar cannot supply fields from an unverified value record', () => {
  for (const source of ['<v>8</v>', '<f>2+6</f><v>8</v>']) {
    const sheet = { name: 'Inputs', rows: '<row r="1"><c r="A1" vm="1">' + source + '</c></row>' };
    for (const formula of [
      'Inputs!A1.SetIcon(1).HasField("label")',
      'Inputs!A1.RemoveFields("abc").HasField("name")',
      'LET(item,Inputs!A1,FIELDVALUE(item,"label"))',
      'SUM(Inputs!A1:A2)',
    ])
      refuse(formula, 'unknown-input', [sheet]);
  }
});

test('field names and labels cannot turn into formula calls', () => {
  check('VALUETOTEXT(ENTITY("a","k",4).SetEntityText("=B4+7"))', '=B4+7');
  check('LET(item,ENTITY("key","__proto__",6),FIELDVALUE(item,"__proto__"))', 6);
  check('FIELDVALUE(ENTITY("s","constructor",1,"constructor",8),"constructor")', 8);
  check('FIELDVALUE(ENTITY("z","key",9),"absent")', error('#FIELD!'));
  check('IF(FALSE,(3).SetFields("a",5),9)', 9);
  check('ISERROR(FIELDVALUE(ENTITY("z","key",1),"absent"))', true);
  check('ISNA(FIELDVALUE(ENTITY("z","key",1),"absent"))', false);
  check('ENTITY("item","x",9)&" label"', error('#VALUE!'));
});
