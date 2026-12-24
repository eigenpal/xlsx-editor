/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.6, 18.17.2.7, 18.3.1.40
// (x:f, CT_CellFormula) and 18.3.1.96 (x:v, ST_Xstring).
import { test } from 'bun:test';
import { check, refuse } from './writer-functions';

test('The ENTITY function builds a record for a local expression', () => {
  check('ENTITY("sample","Count",4).GetFieldValues("count")', 4);
});

test('The FIELDVALUE function reads a local field without an external source', () => {
  check('FIELDVALUE(ENTITY("sample","Count",8),"count")', 8);
});

test('The FIELDVALUE function refuses a cell with no checked field source', () => {
  refuse('FIELDVALUE(Inputs!C2,"label")', 'function-not-calculated');
});

test('The .HasField function refuses an unknown field source', () => {
  refuse('Inputs!C2.HasField("name")', 'function-not-calculated');
});

test('A cell retains its input when a field operation still needs a value map', () => {
  for (const method of [
    'GetFieldNames()',
    'GetFields("n")',
    'GetFieldValues("n")',
    'SetEntityText("value")',
  ]) {
    refuse('Inputs!C2.' + method, 'function-not-calculated');
  }
});

test('The FORMATNUMBER function returns an unchanged number when no code is supplied', () => {
  check('FORMATNUMBER(12.5)', 12.5);
});

test('The FORMATNUMBER function uses the number in arithmetic', () => {
  check('FORMATNUMBER(12.5,"0.00")+1', 13.5);
});

test('The FORMATNUMBER function removes a preferred number format', () => {
  check('FORMATNUMBER(FORMATNUMBER(8,"0.00"))', 8);
});

test('The FORMATNUMBER function keeps the amount even with an empty display code', () => {
  check('FORMATNUMBER(7,"")*2', 14);
});

test('The FORMATNUMBER function leaves logical values unchanged', () => {
  check('FORMATNUMBER(TRUE,"0.00")', true);
});

test('The FORMATNUMBER function leaves a text value unchanged', () => {
  check('FORMATNUMBER("7.2","0")', '7.2');
});

test('The FORMATNUMBER function formats each numeric item in a range before summation', () => {
  check('SUM(FORMATNUMBER(Inputs!B4:B7,"0.00"))', 20);
});

test('The FORMATNUMBER function lets a comparison read the original value', () => {
  check('FORMATNUMBER(1.75,"0")=1.75', true);
});

test('The FORMATNUMBER function leaves a constructed entity intact', () => {
  check('FIELDVALUE(FORMATNUMBER(ENTITY("item","cost",3),"0.00"),"cost")', 3);
});

test('The FORMATNUMBER function propagates the input error', () => {
  check('FORMATNUMBER(1/0,"0.00")', { kind: 'error', code: '#DIV/0!' });
});

test('The .GetFieldNames function orders names independently of insertion order', () => {
  check('INDEX((7).SetFields("Zone",8,"Team",6).GetFieldNames(),1,1)', 'Team');
});

test('The .GetFieldNames function keeps the last spelling of a repeated name', () => {
  check('(4).SetFields("team",8,"TEAM",3).GetFieldNames()', 'TEAM');
});

test('The .GetFieldNames function gives one name per row', () => {
  check('ROWS(ENTITY("Row",{"Zone";"Code";"Area"},{4;5;6}).GetFieldNames())', 3);
});

test('The .GetFieldNames function counts distinct names after replacement', () => {
  check('ROWS((2).SetFields("Team",1,"Code",2,"TEAM",8).GetFieldNames())', 2);
});

test('The .GetFieldNames function keeps an ordinary key with two leading underscores', () => {
  check('(1).SetFields("__proto__",2).GetFieldNames()', '__proto__');
});

test('The .GetFieldNames function propagates an error in the receiver', () => {
  check('(1/0).GetFieldNames()', { kind: 'error', code: '#DIV/0!' });
});

test('The .GetFieldValues function selects the name from a worksheet', () => {
  check('(1).SetFields("Al",9).GetFieldValues(Inputs!A2)', 9);
});

test('The .GetFieldValues function sums the selected fields', () => {
  check('SUM((2).SetFields("Cost",12,"Tax",3,"Qty",6).GetFieldValues("Qty","Tax"))', 9);
});

test('The .GetFieldValues function returns values in the requested order', () => {
  check('INDEX((7).SetFields("B",6,"A",8).GetFieldValues("B","A"),1,1)', 6);
});

test('The .GetFieldValues function keeps values aligned with sorted names', () => {
  check('INDEX((7).SetFields("B",6,"A",8).GetFieldValues(),1,1)', 8);
});

test('The .GetFieldValues function can read an input range as fields', () => {
  check('(1).SetFields({"a";"b";"c"},Inputs!B4:B6).GetFieldValues("C")', 6);
});

test('The .GetFieldValues function matches a numeric name to its text', () => {
  check('(1).SetFields(8,20).GetFieldValues("8")', 20);
});

test('The .GetFieldValues function can select a literal dotted name', () => {
  check('"ref".SetFields("a.b",4).GetFieldValues("a.b")', 4);
});

test('The .GetFieldValues function reports a missing name', () => {
  check('(1).SetFields("a",4).GetFieldValues("b")', { kind: 'error', code: '#FIELD!' });
});

test('The .GetFieldValues function lets error handling detect a missing name', () => {
  check('IFERROR((1).SetFields("a",2).GetFieldValues("b"),19)', 19);
});

test('The .GetFields function puts names and values in two columns', () => {
  check('COLUMNS((2).SetFields("label","t").GetFields())', 2);
});

test('The .GetFields function keeps the case of a requested name in the first column', () => {
  check('INDEX((2).SetFields("Cost",4).GetFields("coST"),1,1)', 'coST');
});

test('The .GetFields function uses the order of the request', () => {
  check('INDEX((2).SetFields("Cost",4,"Tax",1).GetFields("Tax","Cost"),2,2)', 4);
});

test('The .GetFields function keeps each name next to its value in the sorted array', () => {
  check('INDEX(ENTITY("row","Label","v","Key",2).GetFields(),1,2)', 2);
});

test('The .GetFields function returns a logical field in column two', () => {
  check('INDEX((1).SetFields("retained",TRUE).GetFields(),1,2)', true);
});

test('The .GetFields function returns the error in the missing value slot', () => {
  check('INDEX((2).SetFields("a",4).GetFields("b"),1,2)', { kind: 'error', code: '#FIELD!' });
});

test('The .HasField function matches names without regard to letter case', () => {
  check('(2).SetFields("Tax",3).HasField("TAX")', true);
});

test('The .HasField function returns false for an absent name', () => {
  check('(2).SetFields("Tax",3).HasField("Price")', false);
});

test('The .HasField function matches a field with a false value', () => {
  check('(2).SetFields("paid",FALSE).HasField("paid")', true);
});

test('The .HasField function tests an array of names without losing its shape', () => {
  check('INDEX((2).SetFields("a",4).HasField({"b","a"}),1,2)', true);
});

test('The .HasField function does not inherit a prototype member', () => {
  check('(2).SetFields("x",4).HasField("constructor")', false);
});

test('The .HasField function drops the attached fields after arithmetic', () => {
  check('((8).SetFields("a",4)+1).HasField("a")', false);
});

test('The .HasField function reads a field on a local value', () => {
  check('LET(item,ENTITY("x","Cost",7),item.HasField("cost"))', true);
});

test('The .HasField function propagates an error in a field name', () => {
  check('(2).SetFields("x",4).HasField(1/0)', { kind: 'error', code: '#DIV/0!' });
});

test('The .RemoveFields function removes a named field and leaves others intact', () => {
  check('(2).SetFields("Cost",3,"Tax",1).RemoveFields("cost").GetFieldValues("Tax")', 1);
});

test('The .RemoveFields function ignores an absent name', () => {
  check('(2).SetFields("Tax",3).RemoveFields("Qty").HasField("Tax")', true);
});

test('The .RemoveFields function returns the original scalar after the last field is removed', () => {
  check('(2).SetFields("Tax",3).RemoveFields("TAX")', 2);
});

test('The .RemoveFields function removes multiple names supplied in an array', () => {
  check('(2).SetFields("a",1,"b",2).RemoveFields({"b","a"}).HasField("b")', false);
});

test('The .RemoveFields function keeps the original value immutable', () => {
  check('LET(item,(3).SetFields("a",4),copy,item.RemoveFields("a"),item.HasField("a"))', true);
});

test('The .RemoveFields function retains an entity label when no fields remain', () => {
  check('VALUETOTEXT(ENTITY("west","zone",1).RemoveFields("zone"))', 'west');
});

test('The .RemoveFields function reports an attempt to read the removed field', () => {
  check('(4).SetFields("x",1).RemoveFields("x").GetFieldValues("x")', {
    kind: 'error',
    code: '#FIELD!',
  });
});

test('The .SetEntityText function updates the label of a local entity', () => {
  check('VALUETOTEXT(ENTITY("alpha","Team","R").SetEntityText("beta"))', 'beta');
});

test('The .SetEntityText function leaves an existing field unchanged', () => {
  check('ENTITY("alpha","Name","alpha").SetEntityText("beta").GetFieldValues("name")', 'alpha');
});

test('The .SetEntityText function allows a blank label', () => {
  check('VALUETOTEXT(ENTITY("alpha","x",5).SetEntityText(""))', '');
});

test('The .SetEntityText function takes a label from another sheet', () => {
  check('VALUETOTEXT(ENTITY("x","Cost",2).SetEntityText(Inputs!A3))', 'Alpha');
});

test('The .SetEntityText function rejects a number with fields', () => {
  check('(2).SetFields("a",4).SetEntityText("new")', { kind: 'error', code: '#VALUE!' });
});

test('The .SetEntityText function rejects plain text', () => {
  check('"old".SetEntityText("new")', { kind: 'error', code: '#VALUE!' });
});

test('The .SetFields function reads back a new field', () => {
  check('(14).SetFields("unit","m").GetFieldValues("Unit")', 'm');
});

test('The .SetFields function keeps a number usable in arithmetic', () => {
  check('(30).SetFields("count",4)*2', 60);
});

test('The .SetFields function keeps a logical base usable in a condition', () => {
  check('IF(TRUE.SetFields("x",4),2,3)', 2);
});

test('The .SetFields function keeps text usable in concatenation', () => {
  check('"x".SetFields("count",4)&"y"', 'xy');
});

test('The .SetFields function updates the value of a field', () => {
  check('(2).SetFields("cost",4).SetFields("COST",8).GetFieldValues("cost")', 8);
});

test('The .SetFields function copies the aligned keys and values of another entity', () => {
  check(
    'LET(item,ENTITY("x","B",7,"A",3),(4).SetFields(item.GetFieldNames(),item.GetFieldValues()).GetFieldValues("b"))',
    7
  );
});

test('The .SetFields function uses a cell as the receiver and preserves its value', () => {
  check('Inputs!C2.SetFields("Name",Inputs!A2)+1', 6);
});

test('The .SetFields function treats the full key as text', () => {
  check('(1).SetFields("constructor",9).GetFieldValues("constructor")', 9);
});

test('The .SetFields function propagates an error in the name', () => {
  check('(2).SetFields(1/0,4).HasField("a")', { kind: 'error', code: '#DIV/0!' });
});

test('The .SetIcon function keeps the numeric base', () => {
  check('(7).SetIcon(9)+1', 8);
});

test('The .SetIcon function allows removal of an assigned icon', () => {
  check('(7).SetIcon(3).SetIcon()', 7);
});

test('The .SetIcon function keeps attached fields', () => {
  check('(7).SetFields("a",9).SetIcon(23).GetFieldValues("a")', 9);
});

test('The .SetIcon function uses an integer index for a fractional number', () => {
  check('(5).SetIcon(3.9).SetIcon()', 5);
});

test('The .SetIcon function preserves the value when the index exceeds the built in set', () => {
  check('(2).SetIcon(551).SetIcon()', 2);
});

test('The .SetIcon function keeps the label of a constructed entity', () => {
  check('VALUETOTEXT(ENTITY("box","a",5).SetIcon(23))', 'box');
});

test('The .SetIcon function rejects an icon name', () => {
  check('(2).SetIcon("name")', { kind: 'error', code: '#VALUE!' });
});

test('The .SetNumberFormat function keeps a numeric value for subtraction', () => {
  check('(12.5).SetNumberFormat("0.00")-2', 10.5);
});

test('The .SetNumberFormat function removes a preferred format', () => {
  check('(2).SetNumberFormat("00").SetNumberFormat()', 2);
});

test('The .SetNumberFormat function keeps the field map intact', () => {
  check('(2).SetFields("qty",4).SetNumberFormat("00").GetFieldValues("qty")', 4);
});

test('The .SetNumberFormat function leaves logical values unchanged', () => {
  check('TRUE.SetNumberFormat("0.00")', true);
});

test('The .SetNumberFormat function can format numeric cells for an aggregate', () => {
  check('SUM(Inputs!C2:C4.SetNumberFormat("000"))', 21);
});

test('The .SetNumberFormat function preserves an empty format through another field operation', () => {
  check('(7).SetNumberFormat("").SetFields("m",3)*2', 14);
});

test('The .SetNumberFormat function propagates a format error', () => {
  check('(3).SetNumberFormat(1/0)', { kind: 'error', code: '#DIV/0!' });
});
