/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// x:c (CT_Cell, 18.3.1.4), x:is (CT_Rst, 18.3.1.53), x:t
// (ST_Xstring, 18.4.12), x:rPh (CT_PhoneticRun, 18.4.6), x:calcPr
// (CT_CalcPr, 18.2.2) and 18.17.7.34, 18.17.7.168, 18.17.7.251.
import { expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { c, check, error, f, row, refuse, session, workbook } from './writer-functions';

const hint1 = '<rPh sb="0" eb="1"><t>とう</t></rPh>';
const hint2 = '<rPh sb="1" eb="2"><t>きょう</t></rPh>';
const base = '<t>東京</t>';
function annotated(text = base, hints = hint1 + hint2) {
  const cell = '<c r="B1" t="inlineStr"><is>' + text + hints + '</is></c>';
  return [{ name: 'Inputs', rows: row(1, [cell]) }];
}
test('The CELL function reports the absolute reference of its own cell', () => {
  check('CELL("address",A1)', '$A$1');
});
test('The CELL function reports the last column number', () => {
  check('CELL("col",XFD1048576)', 16384);
});
test('The CELL function reports the last row number', () => {
  check('CELL("row",XFD1048576)', 1048576);
});
test('The CELL function takes contents from the upper left cell', () => {
  check('CELL("contents",Rates!C3:E6)', 5);
});
test('The CELL function returns zero for absent contents', () => {
  check('CELL("contents",B1)', 0);
});
test('The CELL function identifies a blank', () => {
  check('CELL("type",B1)', 'b');
});
test('The CELL function identifies a text constant', () => {
  check('CELL("type",Rates!A2)', 'l');
});
test('The CELL function distinguishes calculated text from a text constant', () => {
  check('CELL("type",Inputs!A1)', 'v', [{ name: 'Inputs', rows: row(1, [f('A1', '"text"')]) }]);
});
test('The CELL function classifies a stored error as a value', () => {
  check('CELL("type",Rates!D4)', 'v');
});
test('The CELL function propagates a referenced error for contents', () => {
  check('CELL("contents",Rates!E4)', error('#N/A'));
});
test('The CELL function propagates a category error', () => {
  check('CELL(1/0,Rates!A2)', error('#DIV/0!'));
});
test('The CELL function requires a reference for a location', () => {
  check('CELL("row",7)', error('#VALUE!'));
});
test('The INFO function reads the validated calculation mode', () => {
  check('INFO("ReCaLc")', 'Manual');
});
test('The INFO function rejects an unknown category', () => {
  check('INFO("unknown")', error('#VALUE!'));
});
test('The INFO function returns an error from the category', () => {
  check('INFO(1/0)', error('#DIV/0!'));
});
test('The PHONETIC function reads contiguous annotations from the upper left position', () => {
  check('PHONETIC(Inputs!B1:XFD1048576)', 'とうきょう', annotated());
});
test('The PHONETIC function reads a pronunciation across two styled runs', () => {
  check('PHONETIC(Inputs!B1)', 'とうきょう', annotated('<r><t>東</t></r><r><t>京</t></r>'));
});
test('The PHONETIC function propagates an input error', () => {
  check('PHONETIC(1/0)', error('#DIV/0!'));
});
test('host and selection state stay unavailable', () => {
  for (const category of [
    'system',
    'directory',
    'osversion',
    'release',
    'numfile',
    'origin',
    'memavail',
    'memused',
    'totmem',
  ])
    refuse('INFO("' + category + '")', 'function-not-calculated');
  for (const input of [
    'CELL("filename",A1)',
    'CELL("format",A1)',
    'CELL("row")',
    'PHONETIC("東京")',
    'PHONETIC(Inputs!A1)',
  ])
    refuse(input, 'function-not-calculated');
});

test('annotations must be complete, in order, simple and unambiguous', () => {
  for (const hints of [
    '',
    hint1,
    hint2,
    hint1 + hint1,
    hint2 + hint1,
    hint1 + hint2.replace('="2"', '="3"'),
    hint1 + hint2.replace('"1"', '"-1"'),
    hint1 + hint2.replace('"1"', '"1e0"'),
    hint1 + hint2.replace('きょう', '<v/>'),
    hint1 + hint2.replace('<t>', '<t/><t>'),
    hint1 + hint2.replace('<t>', '<t xmlns="urn:other">'),
  ])
    refuse('PHONETIC(Inputs!B1)', 'function-not-calculated', annotated(base, hints));
});

test('removing annotations makes the previous reading unavailable and undo restores it', () => {
  const book = session(workbook('PHONETIC(Inputs!B1)', annotated()));
  try {
    book.run();
    expect(book.read()).toEqual({ kind: 'string', text: 'とうきょう' });
    book.edit('B1', { type: 'string', value: '新' });
    expect(book.run().result.complete).toBe(false);
    expect(book.read()).toMatchObject({ kind: 'unsupported' });
    book.undo();
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual({ kind: 'string', text: 'とうきょう' });
    book.redo();
    expect(book.run().result.complete).toBe(false);
  } finally {
    book.dispose();
  }
});
test('the shared string index selects one annotated item and decodes text once', () => {
  const bytes = buildXlsx({
    rawStrings: [
      '<si><t>other</t></si>',
      '<si>' + base + hint1 + hint2.replace('きょう', '_x304D_ょう') + '</si>',
    ],
    calcPr: 'calcMode="manual" fullCalcOnLoad="1" calcCompleted="0"',
    sheets: [{ name: 'Result', rows: row(1, [f('A1', 'PHONETIC(B1)'), c('B1', 1, { t: 's' })]) }],
  });
  const book = session(bytes);
  try {
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual({ kind: 'string', text: 'とうきょう' });
    const copy = session(book.save().bytes);
    try {
      expect(copy.stored()).toMatchObject({
        kind: 'formula',
        stored: { kind: 'string', text: 'とうきょう' },
      });
      copy.run({ kind: 'rebuild' });
      expect(copy.read()).toEqual(book.read());
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
});

test('a fixed CELL query reuses a clean result and reads the new input after an edit', () => {
  const book = session(
    workbook('CELL("contents",Inputs!A1:A1048576)', [
      { name: 'Inputs', rows: row(1, [c('A1', 2)]) + row(4, [c('A4', 3)]) },
    ])
  );
  try {
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 2 });
    expect(book.run().counts.evaluations).toBe(0);
    book.edit('A1', { type: 'number', value: 7 });
    expect(book.run().counts.evaluations).toBe(1);
    expect(book.read()).toEqual({ kind: 'number', value: 7 });
    book.undo();
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 2 });
  } finally {
    book.dispose();
  }
});

test('a computed category retains the conservative refresh', () => {
  const book = session(
    workbook('CELL(Inputs!A1,Inputs!B1)', [
      { name: 'Inputs', rows: row(1, [c('A1', 'contents'), c('B1', 4)]) },
    ])
  );
  try {
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 4 });
    expect(book.run().counts.evaluations).toBe(1);
    book.edit('A1', { type: 'string', value: 'col' });
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 2 });
  } finally {
    book.dispose();
  }
});
