/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The modes of the database family: mixed data, repeated labels, empty records and criteria
// rows, computed criteria, data errors, shapes, the order of argument errors, sparse reads, the
// step cap, and the criteria family in the same evaluation. Each expected value is counted by
// hand from the stated cells, or follows the subclause that the test names (ECMA-376 Part 1,
// 18.17.7.77 to 18.17.7.103). An open case names its gap.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { db, evalDb } from './database-eval';

const open = (name: string, gap: string) => `function-not-calculated ${name} (${name} ${gap})`;

/** A small database in A1:C5 and criteria in E1:G3. */
function book(extra: Record<string, MemoryCell> = {}): Record<string, MemoryCell> {
  return {
    A1: 'Name',
    B1: 'Qty',
    C1: 'Note',
    A2: 'Pea',
    B2: 4,
    C2: 'x',
    A3: 'Pear',
    B3: 6,
    C3: 'y',
    A4: 'Peach',
    B4: 'n/a',
    C4: 'z',
    A5: 'Plum',
    B5: 3,
    E1: 'Name',
    F1: 'Qty',
    ...extra,
  };
}

describe('criteria (18.17.7.77)', () => {
  test('a text with no operator matches each text that starts with it, = only itself', () => {
    expect(db('DCOUNTA(A1:C5,"Name",E1:E2)', book({ E2: 'Pea' }))).toBe('3');
    expect(db('DCOUNTA(A1:C5,"Name",E1:E2)', book({ E2: '=Pea' }))).toBe('1');
    expect(db('DCOUNTA(A1:C5,"Name",E1:E2)', book({ E2: 'P?a*' }))).toBe('3');
  });

  test('conditions of one row all hold, rows are alternatives, and a label can repeat', () => {
    const cells = book({ E2: 'Pe', F2: '>4', E3: 'Plum', G1: 'Qty', G2: '<9' });
    expect(db('DSUM(A1:C5,"Qty",E1:G3)', cells)).toBe('9');
    expect(db('DSUM(A1:C5,"Qty",E1:F2)', cells)).toBe('6');
  });

  test('a row with no condition selects every record', () => {
    expect(db('DSUM(A1:C5,"Qty",E1:E3)', book({ E2: 'Plum' }))).toBe('13');
    expect(db('DSUM(A1:C5,"Qty",E:E)', book({ E2: 'Plum' }))).toBe('13');
  });

  test('a number condition is equality, a digit text with no operator is open', () => {
    expect(db('DCOUNTA(A1:C5,"Name",F1:F2)', book({ F2: 6 }))).toBe('1');
    expect(db('DCOUNTA(A1:C5,"Name",F1:F2)', book({ F2: '6' }))).toBe(
      open('DCOUNTA', 'criterion-text')
    );
    expect(db('DCOUNTA(A1:C5,"Name",F1:F2)', book({ F2: '=6' }))).toBe('1');
  });

  test('computed criteria are open', () => {
    // A computed criterion: a formula under a label that names no column, read by its value.
    const computed = book({
      H1: 'Big',
      H2: { f: 'B2>4', stored: { kind: 'boolean', value: false } },
    });
    expect(db('DSUM(A1:C5,"Qty",H1:H2)', computed)).toBe(open('DSUM', 'criteria-label'));
    const logical = book({ F2: { f: 'B2>4', stored: { kind: 'boolean', value: true } } });
    expect(db('DSUM(A1:C5,"Qty",F1:F2)', logical)).toBe(open('DSUM', 'computed-criterion'));
    // A criteria formula with no value to read stops the call where the read reaches it.
    const run = evalDb('DSUM(A1:C5,"Qty",F1:F2)', book({ F2: { f: 'B2>4' } }));
    expect([run.text, run.events]).toEqual(['input-not-calculated F2', ['F2']]);
    // An empty text, the value of a formula such as ="" in a criteria cell, is open.
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', book({ E2: '' }))).toBe(open('DSUM', 'criterion-text'));
  });

  test('an error in a criteria cell is open', () => {
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', book({ E2: { error: '#N/A' } }))).toBe(
      open('DSUM', 'criteria-error')
    );
  });
});

describe('mixed data in the field', () => {
  test('text and empty cells are skipped, and DCOUNTA counts every value', () => {
    const cells = book({ E2: 'P' });
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', cells)).toBe('13');
    expect(db('DCOUNT(A1:C5,"Qty",E1:E2)', cells)).toBe('3');
    expect(db('DCOUNTA(A1:C5,"Qty",E1:E2)', cells)).toBe('4');
    expect(db('DCOUNTA(A1:C5,"Note",E1:E2)', cells)).toBe('3');
    expect(db('DAVERAGE(A1:C5,"Qty",E1:E2)', cells)).toBe('4.333333333333333');
  });

  test('a logical value in a selected field is open; DCOUNT skips it, DCOUNTA counts it', () => {
    const cells = book({ E2: 'P', B4: true });
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', cells)).toBe(open('DSUM', 'field-value'));
    expect(db('DCOUNT(A1:C5,"Qty",E1:E2)', cells)).toBe('3');
    expect(db('DCOUNTA(A1:C5,"Qty",E1:E2)', cells)).toBe('4');
    // Not selected: the record of Peach fails the criterion.
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', { ...cells, E2: '=Pear' })).toBe('6');
  });

  test('an error in a selected field is open, and in a record that is not selected it is not used', () => {
    const cells = book({ E2: 'P', B4: { error: '#DIV/0!' } });
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', cells)).toBe(open('DSUM', 'field-value'));
    expect(db('DMAX(A1:C5,"Qty",E1:E2)', cells)).toBe(open('DMAX', 'field-value'));
    expect(db('DCOUNT(A1:C5,"Qty",E1:E2)', cells)).toBe('3');
    expect(db('DCOUNTA(A1:C5,"Qty",E1:E2)', cells)).toBe('4');
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', { ...cells, E2: 'Pl' })).toBe('3');
  });

  test('an error in a criteria column is open, unless another condition of the row fails', () => {
    const cells = book({ B4: { error: '#N/A' }, F2: '>1' });
    expect(db('DSUM(A1:C5,"Qty",F1:F2)', cells)).toBe(open('DSUM', 'error-cell'));
    expect(db('DSUM(A1:C5,"Qty",E1:F2)', { ...cells, E2: '=Pear' })).toBe('6');
  });

  test('a text in an ordered number condition: the readings of 18.17.2.2 differ', () => {
    // Peach holds the text n/a in Qty: ">1" holds for it in one reading only.
    expect(db('DCOUNTA(A1:C5,"Name",F1:F2)', book({ F2: '>1' }))).toBe(
      open('DCOUNTA', 'mixed-types')
    );
    expect(db('DCOUNTA(A1:C5,"Name",F1:F2)', book({ F2: '<5' }))).toBe('2');
    // In the field itself the text is skipped in either reading.
    expect(db('DSUM(A1:C5,"Qty",F1:F2)', book({ F2: '>1' }))).toBe('13');
  });

  test('a sum past the double range is #NUM!, and DGET gives a number only', () => {
    const big = book({ E2: 'Pea', B2: 1e308, B3: 1e308, B4: 1e308 });
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', big)).toBe('#NUM!');
    expect(db('DPRODUCT(A1:C5,"Qty",E1:E2)', big)).toBe('#NUM!');
    expect(db('DAVERAGE(A1:C5,"Qty",E1:E2)', big)).toBe('1e+308');
    expect(db('DGET(A1:C5,"Note",E1:E2)', book({ E2: '=Pea' }))).toBe(open('DGET', 'get-value'));
    expect(db('DGET(A1:C5,"Qty",E1:E2)', book({ E2: '=Pea' }))).toBe('4');
  });
});

describe('labels and fields', () => {
  test('a label of two columns is open when a field or a condition names it', () => {
    const cells = book({ C1: 'Qty', E2: '=Pea' });
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', cells)).toBe(open('DSUM', 'duplicate-header'));
    expect(db('DSUM(A1:C5,2,E1:E2)', cells)).toBe('4');
    expect(db('DSUM(A1:C5,2,F1:F2)', { ...cells, F2: '>1' })).toBe(
      open('DSUM', 'duplicate-header')
    );
  });

  test('field forms that the subclause does not define are open', () => {
    const cells = book({ E2: '=Pea' });
    expect(db('DSUM(A1:C5,1.5,E1:E2)', cells)).toBe(open('DSUM', 'field-number'));
    expect(db('DSUM(A1:C5,-1,E1:E2)', cells)).toBe(open('DSUM', 'field-number'));
    expect(db('DSUM(A1:C5,FALSE,E1:E2)', cells)).toBe(open('DSUM', 'field-number'));
    expect(db('DSUM(A1:C5,"Q*",E1:E2)', cells)).toBe(open('DSUM', 'field-label'));
    expect(db('DSUM(A1:C5,{2},E1:E2)', cells)).toBe(open('DSUM', 'field-shape'));
    // A label that names no text column, beside a number label, can name it by its text.
    expect(db('DSUM(A1:C5,"2020",E1:E2)', { ...cells, C1: 2020 })).toBe(
      open('DSUM', 'field-label')
    );
    expect(db('DSUM(A1:C5,"Count",E1:E2)', cells)).toBe(open('DSUM', 'field-label'));
  });

  test('labels compare without ASCII case, and other text depends on the locale', () => {
    expect(db('DSUM(A1:C5,"QTY",E1:E2)', book({ E2: '=Pea' }))).toBe('4');
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', book({ E2: '=Pea', C1: 'Notiz é' }))).toBe('text-locale');
  });
});

describe('empty records', () => {
  /** The database A1:C20: rows 6 to 20 have no cell. */
  const tall = (extra: Record<string, MemoryCell> = {}) => book(extra);

  test('an empty record adds no value to a column', () => {
    expect(db('DSUM(A1:C20,"Qty",E1:E2)', tall({ E2: 'Pe' }))).toBe('10');
    expect(db('DSUM(A1:C20,"Qty",E1:E3)', tall({ E2: 'Pe' }))).toBe('13');
    // "<5" is open on an empty Qty, but an empty record has no Qty to add.
    expect(db('DSUM(A1:C20,"Qty",F1:F2)', tall({ F2: '<5', B4: 2 }))).toBe('9');
  });

  test('an empty record is open only where it can change the result', () => {
    // "<5" holds for an empty Qty in one reading only: a record more for DGET, none for a count.
    const cells = tall({ F2: '<5', B2: 9, B4: 8 });
    expect(db('DGET(A1:C20,"Name",F1:F2)', cells)).toBe(open('DGET', 'empty-cell'));
    expect(db('DCOUNTA(A1:C20,"Name",F1:F2)', cells)).toBe('1');
  });

  test('DGET counts an empty record that a row with no condition selects', () => {
    expect(db('DGET(A1:C20,"Qty",E1:E2)', tall({ E2: '=Plum' }))).toBe('3');
    expect(db('DGET(A1:C6,"Qty",E1:E3)', tall({ E2: '=Plum', E3: '=Pea' }))).toBe('#NUM!');
    expect(db('DGET(A1:C5,"Qty",E1:E2)', tall({ E2: '=Fig' }))).toBe('#VALUE!');
  });

  test('a database with labels only has no records', () => {
    expect(db('DSUM(A1:C1,"Qty",E1:E2)', book({ E2: 'P' }))).toBe('0');
    expect(db('DCOUNT(A1:C1,"Qty",E1:E2)', book({ E2: 'P' }))).toBe('0');
    expect(db('DAVERAGE(A1:C1,"Qty",E1:E2)', book({ E2: 'P' }))).toBe(
      open('DAVERAGE', 'empty-sample')
    );
  });
});

describe('shapes and arguments', () => {
  const cells = book({ E2: '=Pea' });

  test('the database and the criteria are one area, and the criteria have a row of conditions', () => {
    expect(db('DSUM((A1:C2,A4:C5),"Qty",E1:E2)', cells)).toBe(open('DSUM', 'database-shape'));
    expect(db('DSUM(A1:C5,"Qty",E1:F1)', cells)).toBe(open('DSUM', 'criteria-shape'));
    expect(db('DSUM(A1:C5,"Qty",{"Name";"Pea"})', cells)).toBe(open('DSUM', 'criteria-shape'));
  });

  test('the first unsupported argument, else the first error, stops the call before any read', () => {
    expect(db('DSUM(#REF!,1/0,E1:E2)', cells)).toBe('#REF!');
    expect(db('DSUM(A1:C5,1/0,INDIRECT("E1:E2"))', cells)).toBe('outside-subset dynamic-range');
    expect(evalDb('DSUM(A1:C5,"Qty",#N/A)', { ...cells, B2: { f: '1+1' } }).events).toEqual([]);
  });

  test('criteria without a label of the database are open, and select nothing', () => {
    // H1:H2 is blank. A blank row selects every record only below a label (18.17.7.77).
    for (const name of ['DSUM', 'DCOUNT', 'DGET'])
      expect(db(`${name}(A1:C5,"Qty",H1:H2)`, book())).toBe(open(name, 'criteria-label'));
    // A label with an error in its spelling, over a blank condition and with no record.
    expect(db('DSUM(A1:C5,"Qty",H1:H2)', book({ H1: 'Nmae' }))).toBe(
      open('DSUM', 'criteria-label')
    );
    expect(db('DSUM(A1:C1,"Qty",H1:H2)', book({ H1: 'Nmae' }))).toBe(
      open('DSUM', 'criteria-label')
    );
    // One label of the database is enough, in any column of the range.
    expect(db('DSUM(A1:C5,"Qty",H1:I2)', book({ I1: 'name' }))).toBe('13');
    expect(db('DSUM(A1:C5,"Qty",H1:I2)', book({ H1: 'Nmae', I1: 'Name', I2: '=Pea' }))).toBe('4');
  });
});

describe('the columns that a call reads', () => {
  test('an unused column is no input, whatever its cells hold', () => {
    const blocked = { f: 'X()' };
    const cells = book({ C2: blocked, C3: blocked, E2: 'Pe' });
    for (const [name, want] of [
      ['DSUM', '10'],
      ['DCOUNT', '2'],
      ['DMAX', '6'],
    ]) {
      const run = evalDb(`${name}(A1:C5,"Qty",E1:E2)`, cells);
      expect([run.text, run.events]).toEqual([want!, []]);
    }
    expect(evalDb('DGET(A1:C5,"Qty",E1:E2)', { ...cells, E2: '=Pear' }).text).toBe('6');
    // The field, a condition and a label are inputs.
    expect(db('DCOUNTA(A1:C5,"Note",E1:E2)', cells)).toBe('input-not-calculated C2');
    expect(db('DSUM(A1:C5,"Qty",G1:G2)', { ...cells, G1: 'Note', G2: 'x' })).toBe(
      'input-not-calculated C2'
    );
    expect(db('DSUM(A1:C5,"Qty",E1:E2)', { ...cells, C1: blocked })).toBe(
      'input-not-calculated C1'
    );
  });

  test('a wide database costs its field and condition columns, and one label row', () => {
    /** `width` columns by 1,000 records, with every cell filled. */
    const wide = (width: number) => {
      const cells: Record<string, MemoryCell> = { Y1: 'F0', Y2: '=x' };
      for (let col = 0; col < width; col += 1) {
        const letter = String.fromCharCode(65 + col);
        cells[`${letter}1`] = `F${col}`;
        for (let row = 2; row <= 1001; row += 1) cells[`${letter}${row}`] = col === 0 ? 'x' : 1;
      }
      return cells;
    };
    const two = evalDb('DSUM(A1:B1001,2,Y1:Y2)', wide(2));
    const cells = wide(20);
    const twenty = evalDb('DSUM(A1:T1001,2,Y1:Y2)', cells);
    expect([two.text, twenty.text]).toEqual(['1000', '1000']);
    // Each added column costs its label only: the cell and the comparison of two short texts.
    expect(twenty.steps - two.steps).toBeLessThan(18 * 7);
    // The 20,000 record cells are more than this cap.
    expect(evalDb('DVAR(A1:T1001,2,Y1:Y2)', cells, { limits: { maxRunSteps: 10_000 } }).text).toBe(
      '0'
    );
  });

  test('the records add in row order, also when a condition column starts first', () => {
    const cells: Record<string, MemoryCell> = {
      ...{ A1: 'K', B1: 'V', D1: 'K', D2: '>0' },
      ...{ A2: 1, A3: 1, A4: 1, B2: 10.1, B3: 20.2, B4: 0.7 },
    };
    expect(db('DSUM(A1:B4,"V",D1:D2)', cells)).toBe(String(10.1 + 20.2 + 0.7));
  });
});

describe('work', () => {
  test('a whole-column database reads the existing cells, not the rows', () => {
    const cells = book({ E2: 'Pe' });
    // A1:C20 has 15 empty records, A:C 1,048,571: one check judges them all.
    const part = evalDb('DSUM(A1:C20,"Qty",E1:E2)', cells);
    const whole = evalDb('DSUM(A:C,"Qty",E1:E2)', cells);
    expect([part.text, whole.text]).toEqual(['10', '10']);
    expect(whole.steps).toBe(part.steps);
  });

  test('the variance calculation counts one step for each selected number', () => {
    // Pea, Pear, and Plum hold the numbers 4, 6, and 3.
    const cells = book({ E2: 'P' });
    const sum = evalDb('DSUM(A1:C5,"Qty",E1:E2)', cells);
    const variance = evalDb('DVARP(A1:C5,"Qty",E1:E2)', cells);
    expect(variance.steps - sum.steps).toBe(3);
  });

  test('a call past the step cap gives the limit and no value', () => {
    const cells = book({ E2: 'Pe' });
    const steps = evalDb('DSUM(A1:C5,"Qty",E1:E2)', cells).steps;
    expect(evalDb('DSUM(A1:C5,"Qty",E1:E2)', cells, { limits: { maxRunSteps: steps } }).text).toBe(
      '10'
    );
    expect(
      evalDb('DSUM(A1:C5,"Qty",E1:E2)', cells, { limits: { maxRunSteps: steps - 1 } }).text
    ).toBe('limit');
  });

  test('the database and the criteria families in one evaluation', () => {
    const cells = book({ E2: 'Pe' });
    expect(
      db('DSUM(A1:C5,"Qty",E1:E2)+SUMIF(A2:A5,"=Pea",B2:B5)+COUNTIFS(A2:A5,"P*")', cells)
    ).toBe('18');
    // The criteria family keeps its own rule: a text in a selected SUMIF target is open.
    expect(db('SUMIF(A2:A5,"Pe*",B2:B5)', cells)).toBe(open('SUMIF', 'target-value'));
  });
});
