/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Read x:f (CT_CellFormula, 18.3.1.40) independently of its stored x:v
// (ST_Xstring, 18.3.1.96). Metadata changes can matter even for equal results.
import { expect, test } from 'bun:test';
import { session, f, c, row, manual, expected, error, refuse, workbook } from './writer-functions';

const resultOnly = { kind: 'cell', sheet: 1, row: 0, col: 0 } as const;

test('Text, presence and number readers track a change that keeps the calculated value', () => {
  const s = session(
    manual([
      { name: 'Inputs', rows: row(1, [f('A1', '1+2'), c('B1', 3)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', '_xlfn.FORMULATEXT(Inputs!A1)'),
          f('B1', '_xlfn.ISFORMULA(Inputs!A1)'),
          f('C1', 'Inputs!A1+10'),
          f('D1', 'LEN(IFERROR(A1,""))'),
          f('E1', '_xlfn.SHEET(Inputs!A1)'),
          f('F1', '_xlfn.SHEETS(Inputs!A1)'),
        ]),
      },
    ])
  );
  const verify = (text?: string) => {
    expect(s.read()).toEqual(text ? expected(text) : error('#N/A'));
    expect(s.read('B1')).toEqual(expected(!!text));
    expect(s.read('C1')).toEqual(expected(13));
    expect(s.read('D1')).toEqual(expected(text?.length ?? 0));
    expect(s.read('E1')).toEqual(expected(1));
    expect(s.read('F1')).toEqual(expected(1));
  };
  try {
    expect(s.run().result.complete).toBe(true);
    verify('=1+2');
    s.edit('A1', { type: 'formula', text: '1+1+1' });
    expect(s.run().counts.invalidated).toBe(5);
    verify('=1+1+1');
    s.edit('A1', { type: 'number', value: 3 });
    expect(s.run().result.complete).toBe(true);
    verify();
    s.undo();
    s.run();
    verify('=1+1+1');
    s.redo();
    s.run();
    verify();
    s.edit('B1', { type: 'number', value: 4 });
    expect(s.run().counts.evaluations).toBe(0);
    verify();
    const clean = session(s.save().bytes);
    try {
      expect(clean.stored('A1')).toMatchObject({ kind: 'formula', stored: error('#N/A') });
      expect(clean.stored('B1')).toMatchObject({ kind: 'formula', stored: expected(false) });
      expect(clean.run({ kind: 'rebuild' }).result.complete).toBe(true);
      expect(clean.read('C1')).toEqual(expected(13));
    } finally {
      clean.dispose();
    }
  } finally {
    s.dispose();
  }
});

test('A request for text does not calculate a referenced formula or need its result', () => {
  const s = session(
    workbook('_xlfn.FORMULATEXT(Inputs!A1)', [
      { name: 'Inputs', rows: row(1, [f('A1', 'Result!A1')]) },
    ])
  );
  try {
    // The discovery probe and the calculation read the same single position.
    expect(s.run(resultOnly).counts).toMatchObject({
      evaluations: 2,
      current: 1,
      missing: 1,
      invalidated: 2,
    });
    expect(s.read()).toEqual(expected('=Result!A1'));
    expect(s.ledger.cell('Inputs', 0, 0).state).not.toBe('current');
    expect(s.run().result.complete).toBe(true);
    expect(s.read('A1', 'Inputs')).toEqual(expected('=Result!A1'));
    s.edit('A1', { type: 'formula', text: 'SUM(B1:B3)' });
    s.run(resultOnly);
    expect(s.read()).toEqual(expected('=SUM(B1:B3)'));
    s.undo();
    s.run(resultOnly);
    expect(s.read()).toEqual(expected('=Result!A1'));
  } finally {
    s.dispose();
  }
});

test('A reader follows a changed reference and releases the previous cell', () => {
  const s = session(
    workbook('_xlfn.FORMULATEXT(IF(Inputs!C1,Inputs!A1,Inputs!B1))', [
      { name: 'Inputs', rows: row(1, [f('A1', '1+2'), f('B1', '2+1'), c('C1', 1)]) },
    ])
  );
  try {
    s.run();
    expect(s.read()).toEqual(expected('=1+2'));
    s.edit('C1', { type: 'number', value: 0 });
    s.run();
    expect(s.read()).toEqual(expected('=2+1'));
    s.edit('A1', { type: 'formula', text: '3' });
    expect(s.run().counts.invalidated).toBe(1);
    expect(s.read()).toEqual(expected('=2+1'));
    s.edit('B1', { type: 'formula', text: '3' });
    expect(s.run().counts.invalidated).toBe(2);
    expect(s.read()).toEqual(expected('=3'));
  } finally {
    s.dispose();
  }
});

test('An inspection cannot break a separate value cycle', () => {
  const s = session(workbook('IF(_xlfn.ISFORMULA(A1),A1,0)'));
  try {
    s.run();
    expect(s.read()).toMatchObject({ kind: 'unsupported', reason: 'circular-reference' });
  } finally {
    s.dispose();
  }
});

test('No text from a protected sheet can become a result without visibility evidence', () => {
  // x:sheetProtection (CT_SheetProtection, 18.3.1.85), x:protection
  // (CT_CellProtection, 18.8.33).
  const protection = '<sheetProtection sheet="1"/>';
  const alternate =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:example">' +
    '<mc:Choice Requires="u">' +
    protection +
    '</mc:Choice><mc:Fallback/></mc:AlternateContent>';
  for (const beforeMerges of [protection, alternate, '<sheetProtection sheet="unknown"/>']) {
    refuse('_xlfn.FORMULATEXT(Inputs!A1)', 'function-not-calculated', [
      { name: 'Inputs', rows: row(1, [f('A1', '1234')]), beforeMerges },
    ]);
  }
});

test('A scalar result does not silently replace a Boolean grid', () => {
  refuse('_xlfn.ISFORMULA(Inputs!A:A)', 'function-not-calculated');
});
