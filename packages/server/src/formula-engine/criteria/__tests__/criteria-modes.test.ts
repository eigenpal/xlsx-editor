/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The modes of the conditional group: empty cells, the order of errors, open cases, sparse
// reads, and the step cap. Each expected value is counted by hand from the stated cells, or
// follows the rule of the subclause that the test names (ECMA-376 Part 1, 18.17.7.20,
// 18.17.7.21, 18.17.7.55, 18.17.7.56, 18.17.7.307, 18.17.7.308). An open case names its gap.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../__tests__/memory-source';
import { evalCriteria, valueOf } from './criteria-eval';

const refused = (name: string, gap: string) => `function-not-calculated ${name} (${name} ${gap})`;

describe('empty cells', () => {
  test('a sparse whole column counts its empty positions by arithmetic', () => {
    const cells = { A1: 1, A2: 'x', A3: 3 };
    // 1,048,576 rows, three of them with a value. An empty cell is 0 in COUNTIFS (18.17.7.56).
    expect(valueOf('COUNTIFS(A:A,0)', cells)).toBe('1048573');
    expect(valueOf('COUNTIF(A:A,"=3")', cells)).toBe('1');
  });

  test('the work follows the existing cells, not the rows of the range', () => {
    const cells = { A1: 1, A2: 2, A3: 3 };
    const small = evalCriteria('COUNTIF(A1:A10,">0")', cells);
    const column = evalCriteria('COUNTIF(A:A,">0")', cells);
    expect([small.value, column.value]).toEqual(['3', '3']);
    expect(column.steps).toBe(small.steps);
    // The node steps, one step for each area and each existing cell, and the lookups.
    expect(column.steps).toBe(16);
    expect(evalCriteria('COUNTIFS(A:A,0)', cells).steps).toBe(11);
    const sum = evalCriteria('SUMIFS(B:B,A:A,">1",A:A,"<3")', { ...cells, B2: 20 });
    expect(sum.value).toBe('20');
    expect(sum.steps).toBe(29);
  });

  test('COUNTIF refuses a criterion that an empty cell can meet under one reading only', () => {
    const cells = { A1: 1, A2: 2, A3: 3 };
    // An empty cell is 0 (18.17.7.56), "" (`EmptyCompare`), ignored (18.17.7.20), or no value.
    expect(valueOf('COUNTIF(A1:A4,"<5")', cells)).toBe(refused('COUNTIF', 'empty-cell'));
    expect(valueOf('COUNTIF(A1:A4,"<>2")', cells)).toBe(refused('COUNTIF', 'empty-cell'));
    expect(valueOf('COUNTIF(A1:A4,"*")', { A1: 'a' })).toBe(refused('COUNTIF', 'empty-cell'));
    // With no empty position the readings agree.
    expect(valueOf('COUNTIF(A1:A3,"<5")', cells)).toBe('3');
    expect(valueOf('COUNTIF(A1:A3,"<>2")', cells)).toBe('2');
  });

  test('no reading lets an empty row leave a total with no notice', () => {
    // A blank status with an amount: "<>0" excludes it as 0, and includes it as no value.
    const cells = { A1: 5, A3: 0, C1: 10, C2: 7, C3: 4 };
    expect(valueOf('COUNTIF(A1:A4,"<>0")', cells)).toBe(refused('COUNTIF', 'empty-cell'));
    expect(valueOf('SUMIF(A1:A3,"<>0",C1:C3)', cells)).toBe(refused('SUMIF', 'empty-cell'));
    expect(valueOf('SUMIFS(C1:C3,A1:A3,"<>0")', cells)).toBe(refused('SUMIFS', 'empty-cell'));
    // COUNTIFS (18.17.7.56) and AVERAGEIFS (18.17.7.21) state that the cell is 0.
    expect(valueOf('COUNTIFS(A1:A4,"<>0")', cells)).toBe('1');
    expect(valueOf('AVERAGEIFS(C1:C3,A1:A3,"<>0")', cells)).toBe('10');
    // AVERAGEIF ignores the cell (18.17.7.20).
    expect(valueOf('AVERAGEIF(A1:A3,"<>0",C1:C3)', cells)).toBe('10');
    // No reading of an empty cell is above 0, below 0, or equal to 5.
    expect(valueOf('SUMIF(A1:A3,">0",C1:C3)', cells)).toBe('10');
    expect(valueOf('SUMIF(A1:A3,"<0",C1:C3)', cells)).toBe('0');
    expect(valueOf('SUMIF(A1:A3,5,C1:C3)', cells)).toBe('10');
  });

  test('an empty text is not an empty cell', () => {
    const cells = { A1: '', A2: 'x' };
    expect(valueOf('COUNTIF(A1:A2,"")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,"")', cells)).toBe(refused('COUNTIF', 'empty-cell'));
  });

  test('COUNTIFS reads an empty cell as 0 (18.17.7.56)', () => {
    const cells = { A1: 1, A2: 2, A3: 3 };
    expect(valueOf('COUNTIFS(A1:A4,"<5")', cells)).toBe('4');
    expect(valueOf('COUNTIFS(A1:A4,"=0")', cells)).toBe('1');
    expect(valueOf('COUNTIFS(A1:A4,">0")', cells)).toBe('3');
    // An operator compares an empty cell as "" with a text (`EmptyCompare`): the readings differ.
    expect(valueOf('COUNTIFS(A1:A4,"")', cells)).toBe(refused('COUNTIFS', 'empty-cell'));
  });

  test('AVERAGEIF ignores empty and logical cells of the cell range (18.17.7.20)', () => {
    expect(valueOf('AVERAGEIF(A1:A4,"<5")', { A1: 2, A2: true, A4: 4 })).toBe('3');
  });

  test('AVERAGEIFS reads an empty cell as 0, TRUE as 1, and FALSE as 0 (18.17.7.21)', () => {
    const cells = { A1: true, A2: false, B1: 10, B2: 20, B3: 30 };
    expect(valueOf('AVERAGEIFS(B1:B3,A1:A3,"=0")', cells)).toBe('25');
    expect(valueOf('AVERAGEIFS(B1:B3,A1:A3,"=1")', cells)).toBe('10');
  });

  test('an empty target cell adds nothing, and no number to average is #DIV/0!', () => {
    const cells = { A1: 'x', A2: 'x', B1: 4 };
    expect(valueOf('SUMIF(A1:A2,"x",B1:B2)', cells)).toBe('4');
    expect(valueOf('AVERAGEIF(A1:A2,"x",B1:B2)', cells)).toBe('4');
    expect(valueOf('AVERAGEIF(A1:A2,"x",C1:C2)', cells)).toBe('#DIV/0!');
  });

  test('an open match on a position with an empty target changes nothing', () => {
    // A3 is empty and "<5" is open there, but B3 is empty too.
    expect(valueOf('SUMIF(A1:A3,"<5",B1:B3)', { A1: 1, A2: 9, B1: 10, B2: 20 })).toBe('10');
    expect(valueOf('SUMIF(A1:A3,"<5",B1:B3)', { A1: 1, A2: 9, B1: 10, B3: 5 })).toBe(
      refused('SUMIF', 'empty-cell')
    );
  });
});

describe('errors', () => {
  test('an unsupported argument, then an error criterion, then a range error stops the call', () => {
    // No subclause says whether an error criterion selects error cells.
    expect(valueOf('COUNTIF(A1:A3,1/0)')).toBe(refused('COUNTIF', 'criterion-error'));
    expect(valueOf('SUMIF(#REF!,1/0,B1:B3)')).toBe(refused('SUMIF', 'criterion-error'));
    expect(valueOf('SUMIFS(#REF!,B1:B3,1/0)')).toBe(refused('SUMIFS', 'criterion-error'));
    // A range that cannot be evaluated is an error (18.17.3).
    expect(valueOf('COUNTIF(#REF!,">0")')).toBe('#REF!');
    expect(valueOf('SUMIF(A1:A3,">0",#REF!)')).toBe('#REF!');
    expect(valueOf('SUMIFS(A1:A3,B1:B3,">0",#REF!,">0")')).toBe('#REF!');
    expect(valueOf('COUNTIF(1/0,INDIRECT("A1"))')).toBe('outside-subset dynamic-range');
  });

  test('a formula input with no result stops the call where the read reaches it', () => {
    const run = evalCriteria('SUMIF(A1:A3,">0",B1:B3)', { A1: 1, A2: 2, B3: { f: 'A1*2' } });
    expect(run.value).toBe('input-not-calculated B3');
    expect(run.events).toEqual(['B3']);
  });

  test('an error cell of a criteria range is open, unless another criterion fails there', () => {
    const cells = { A1: 1, A2: { error: '#N/A' }, A3: 3, B1: 'x', B2: 'y', B3: 'x' } as const;
    expect(valueOf('COUNTIF(A1:A3,">0")', cells)).toBe(refused('COUNTIF', 'error-cell'));
    expect(valueOf('COUNTIFS(A1:A3,">0",B1:B3,"x")', cells)).toBe('2');
  });

  test('an error in a selected target cell is open, and an unselected one is not read', () => {
    const cells = { A1: 1, A2: 2, A3: 3, B1: 10, B2: { error: '#DIV/0!' }, B3: 30 } as const;
    expect(valueOf('SUMIF(A1:A3,"<>2",B1:B3)', cells)).toBe('40');
    expect(valueOf('SUMIF(A1:A3,">1",B1:B3)', cells)).toBe(refused('SUMIF', 'target-value'));
  });

  test('a sum past the double range is #NUM! (18.17.5.4), and its mean is a double', () => {
    const cells = { A1: 1e308, A2: 1e308 };
    expect(valueOf('SUMIF(A1:A2,">0")', cells)).toBe('#NUM!');
    expect(valueOf('AVERAGEIF(A1:A2,">0")', cells)).toBe('1e+308');
  });
});

describe('criteria', () => {
  const WORDS = { A1: 'apple', A2: 'Apricot', A3: 'b*c', A4: 'b?c', A5: 'bxc', A6: 'b~c' };

  test('wildcards and tildes (18.17.7.55)', () => {
    expect(valueOf('COUNTIF(A1:A6,"ap*")', WORDS)).toBe('2');
    // `?` matches any one unit: b*c, b?c, bxc, and b~c.
    expect(valueOf('COUNTIF(A1:A6,"b?c")', WORDS)).toBe('4');
    expect(valueOf('COUNTIF(A1:A6,"b~*c")', WORDS)).toBe('1');
    expect(valueOf('COUNTIF(A1:A6,"b~?c")', WORDS)).toBe('1');
    expect(valueOf('COUNTIF(A1:A6,"b~~c")', WORDS)).toBe('1');
    expect(valueOf('COUNTIF(A1:A6,"*")', WORDS)).toBe('6');
  });

  test('a pattern can hold digits: it is never a number', () => {
    const cells = { A1: 'INV-2024-01', A2: 'inv-2024-02', A3: 'INV-2023-09', A4: 5 };
    expect(valueOf('COUNTIF(A1:A4,"INV-2024*")', cells)).toBe('2');
    expect(valueOf('COUNTIF(A1:A3,"=*0?")', cells)).toBe('3');
    expect(valueOf('COUNTIF(A1:A3,"INV-2024-01")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A4,"INV-2024-01")', cells)).toBe('text-conversion');
  });

  test('a pattern is open on a number or a logical value whose text it can match', () => {
    expect(valueOf('COUNTIF(A1:A2,"1*")', { A1: 12, A2: '12a' })).toBe(
      refused('COUNTIF', 'number-text')
    );
    expect(valueOf('COUNTIF(A1:A2,"*")', { A1: 12, A2: 'a' })).toBe(
      refused('COUNTIF', 'number-text')
    );
    expect(valueOf('COUNTIF(A1:A2,"t*")', { A1: true, A2: 'tin' })).toBe(
      refused('COUNTIF', 'logical-cell')
    );
    expect(valueOf('COUNTIF(A1:A3,"ti*")', { A1: 12, A2: 'tin', A3: 'cup' })).toBe('1');
    expect(valueOf('COUNTIF(A1:A2,"tin*")', { A1: true, A2: 'tin' })).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,"e*")', { A1: 12, A2: 'elm' })).toBe('1');
  });

  test('an operator needs an operand', () => {
    for (const op of ['=', '<>', '<', '<=', '>', '>='])
      expect(valueOf(`COUNTIF(A1:A2,"${op}")`, { A1: '', A2: 'x' })).toBe(
        refused('COUNTIF', 'criterion-text')
      );
  });

  test('open wildcard forms', () => {
    expect(valueOf('COUNTIF(A1:A6,"b~c")', WORDS)).toBe(refused('COUNTIF', 'tilde'));
    expect(valueOf('COUNTIF(A1:A6,"<>ap*")', WORDS)).toBe(refused('COUNTIF', 'wildcard-operator'));
    expect(valueOf('COUNTIF(A1:A6,">a*")', WORDS)).toBe(refused('COUNTIF', 'wildcard-operator'));
  });

  test('texts compare without ASCII case, and other texts depend on the locale', () => {
    expect(valueOf('COUNTIF(A1:A3,">b")', { A1: 'a', A2: 'B', A3: 'C' })).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,"<>b")', { A1: 'a', A2: 'B', A3: 'C' })).toBe('2');
    expect(valueOf('COUNTIF(A1:A2,"a")', { A1: 'a', A2: 'é' })).toBe('text-locale');
    expect(valueOf('COUNTIF(A1:A2,">a")', { A1: 'a', A2: 'a-b' })).toBe('text-locale');
  });

  test('an equality condition compares the whole text code and preserves its zeros', () => {
    const cells = {
      A1: '0012',
      A2: 'B12',
      A3: 'b12',
      A4: 'B012',
      A5: 'B120',
      A6: 'B12a',
      A7: 'B12',
    };
    expect(valueOf('COUNTIF(A1:A6,"B12")', cells)).toBe('2');
    expect(valueOf('COUNTIF(A1:A6,"=b12")', cells)).toBe('2');
    expect(valueOf('COUNTIF(A1:A6,A7)', cells)).toBe('2');
    expect(valueOf('COUNTIF(A1:A6,"b012")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A6,"B12A")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A6,"B12*")', cells)).toBe('4');
    expect(valueOf('COUNTIF(A1:A6,"B13")', cells)).toBe('0');
  });

  test('separated labels match exact text, including case variants, across empty positions', () => {
    const labels = {
      A1: 'AP-101',
      A2: 'ap-101',
      A4: 'AP-0101',
      A5: 'AP101',
      A6: 'AP-1010',
      A7: 'AP 101',
      A8: '1 to 30',
      A9: '61 plus',
    };
    expect(valueOf('COUNTIF(A1:A9,"AP-101")', labels)).toBe('2');
    expect(valueOf('COUNTIF(A1:A9,"=AP 101")', labels)).toBe('1');
    expect(valueOf('COUNTIF(A1:A9,"=1 to 30")', labels)).toBe('1');
    expect(valueOf('COUNTIF(A1:A9,A9)', labels)).toBe('1');
    expect(valueOf('COUNTIF(A1:A9,"AP-01")', labels)).toBe('0');
  });

  test('the text code rule does not choose an order, a number format or a date', () => {
    for (const text of [
      '>B12',
      '<>B12',
      '<>A-7',
      '>AP-20',
      '1E-3',
      '1e+3',
      '1/2',
      '1.5',
      '1,5',
      '1E3',
      '2025-05-07',
      'May-24',
      'A 1',
      'Å7',
    ]) {
      expect(valueOf(`COUNTIF(A1:A2,"${text}")`, { A1: 'B12', A2: 1 })).toBe('text-conversion');
    }
  });

  test('a criterion text converts to a number by design D3 only', () => {
    const cells = { A1: 1, A2: 15 };
    expect(valueOf('COUNTIF(A1:A2,">+10")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A2,"<-1")', cells)).toBe('0');
    expect(valueOf('COUNTIF(A1:A2,">1.5")', cells)).toBe('text-conversion');
    expect(valueOf('COUNTIF(A1:A2,"item1")', cells)).toBe('0');
    expect(valueOf('COUNTIF(A1:A2,"true")', cells)).toBe(refused('COUNTIF', 'criterion-text'));
    expect(valueOf('COUNTIF(A1:A2,"#N/A")', cells)).toBe(refused('COUNTIF', 'criterion-text'));
    expect(valueOf('COUNTIF(A1:A2,"<")', cells)).toBe(refused('COUNTIF', 'criterion-text'));
  });

  test('values of different types agree for = only', () => {
    // A text header in a column of numbers.
    const cells = { A1: 'Qty', A2: 4, A3: 6 };
    expect(valueOf('COUNTIF(A1:A3,"=4")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,"Qty")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,">5")', cells)).toBe(refused('COUNTIF', 'mixed-types'));
    // The order of 18.17.2.2 puts texts after numbers, so "<5" holds for no text in either reading.
    expect(valueOf('COUNTIF(A1:A3,"<5")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,"=4")', { A1: '4', A2: 4 })).toBe(
      refused('COUNTIF', 'number-text')
    );
    // The text "4" is 4 or a text (design D3): neither is 5, or below 3.
    expect(valueOf('COUNTIF(A1:A2,5)', { A1: '4', A2: 5 })).toBe('1');
    expect(valueOf('COUNTIF(A1:A2,"<3")', { A1: '4', A2: 2 })).toBe('1');
    expect(valueOf('COUNTIF(A1:A2,">3")', { A1: '4', A2: 5 })).toBe(
      refused('COUNTIF', 'number-text')
    );
    expect(valueOf('COUNTIF(A1:A2,5)', { A1: '4.0', A2: 5 })).toBe(
      refused('COUNTIF', 'number-text')
    );
  });

  test('a logical cell is itself and 1 or 0 where the subclause is silent', () => {
    const cells = { A1: true, A2: 2, A3: 1 };
    expect(valueOf('COUNTIF(A1:A3,"=2")', cells)).toBe('1');
    expect(valueOf('COUNTIF(A1:A3,"=1")', cells)).toBe(refused('COUNTIF', 'logical-cell'));
  });

  test('a logical criterion matches equal logical cells, and is open on an equal number', () => {
    const cells = { A1: true, A2: false, A3: true, A4: 'Paid', A5: 7, B1: 10, B2: 20, B3: 30 };
    expect(valueOf('COUNTIF(A1:A5,TRUE)', cells)).toBe('2');
    expect(valueOf('COUNTIFS(A1:A5,FALSE)', cells)).toBe('1');
    expect(valueOf('SUMIF(A1:A3,TRUE,B1:B3)', cells)).toBe('40');
    expect(valueOf('SUMIFS(B1:B3,A1:A3,FALSE)', cells)).toBe('20');
    expect(valueOf('AVERAGEIFS(B1:B3,A1:A3,TRUE)', cells)).toBe('20');
    // AVERAGEIF ignores a logical cell (18.17.7.20), and lists no logical criterion.
    expect(valueOf('AVERAGEIF(A1:A3,TRUE,B1:B3)', cells)).toBe(
      refused('AVERAGEIF', 'logical-cell')
    );
    // TRUE is also 1, and FALSE is also 0. A text can name a logical value.
    expect(valueOf('COUNTIF(C1:C2,TRUE)', { C1: 1, C2: true })).toBe(
      refused('COUNTIF', 'mixed-types')
    );
    expect(valueOf('COUNTIF(C1:C2,1)', { C1: 1, C2: true })).toBe(
      refused('COUNTIF', 'logical-cell')
    );
    expect(valueOf('COUNTIF(C1:C2,TRUE)', { C1: 'true', C2: true })).toBe(
      refused('COUNTIF', 'mixed-types')
    );
    // An empty cell is never TRUE. It can be FALSE (`EmptyCompare`).
    expect(valueOf('COUNTIF(A1:A9,TRUE)', cells)).toBe('2');
    expect(valueOf('COUNTIF(A1:A9,FALSE)', cells)).toBe(refused('COUNTIF', 'empty-cell'));
  });

  test('SUMIFS reads a selected logical target as 1 or 0 (18.17.7.308), SUMIF does not', () => {
    const cells = { A1: 'x', A2: 'x', B1: true, B2: 5 };
    expect(valueOf('SUMIFS(B1:B2,A1:A2,"x")', cells)).toBe('6');
    expect(valueOf('SUMIF(A1:A2,"x",B1:B2)', cells)).toBe(refused('SUMIF', 'target-value'));
    expect(valueOf('SUMIF(A1:A2,"x")', cells)).toBe(refused('SUMIF', 'target-value'));
  });
});

describe('shapes and arguments', () => {
  const cells = { A1: 1, A2: 2, B1: 10, B2: 20 };

  test('a range is a reference of one area', () => {
    expect(valueOf('COUNTIF((A1,A2),">0")', cells)).toBe(refused('COUNTIF', 'range-shape'));
    expect(valueOf('COUNTIF({1,2},">0")', cells)).toBe(refused('COUNTIF', 'range-shape'));
    expect(valueOf('SUMIFS(5,A1:A2,">0")', cells)).toBe(refused('SUMIFS', 'range-shape'));
  });

  test('pairs must be complete', () => {
    expect(valueOf('COUNTIFS(A1:A2,">0",B1:B2)', cells)).toBe(
      refused('COUNTIFS', 'argument-count')
    );
    expect(valueOf('SUMIFS(B1:B2,A1:A2,">0",A1:A2)', cells)).toBe(
      refused('SUMIFS', 'argument-count')
    );
    // The entry takes at least three arguments: the evaluator refuses before the call.
    expect(valueOf('SUMIFS(B1:B2,A1:A2)', cells)).toBe('function-not-calculated SUMIFS');
    expect(valueOf('COUNTIF(A1:A2,)', cells)).toBe('function-not-calculated COUNTIF');
  });

  test('a target inside the written reference needs no resize past it', () => {
    expect(valueOf('SUMIF(A1:A2,">1",B1:B9)', cells)).toBe('20');
    expect(valueOf('SUMIF(A1:A2,">1",B1048576)', cells)).toBe(refused('SUMIF', 'resized-target'));
    expect(valueOf('SUMIF(A1:A2,">1",B1048576)', cells, { readsBeyondReference: true })).toBe(
      refused('SUMIF', 'resized-target')
    );
  });

  test('criteria on another sheet than the formula', () => {
    expect(valueOf('COUNTIF(S!A1:A2,">1")', cells)).toBe('1');
  });
});

// The committed case `Doubles!A2` of `fixtures/calculated.json` holds TRUE for 0.1+0.2=0.3, where
// the doubles give FALSE. A total that depends on that difference has no result.
describe('a calculated decimal', () => {
  const open = (name: string) => refused(name, 'number-precision');
  const cells: Record<string, MemoryCell> = {
    A1: 0.1 + 0.2,
    A2: 0.3,
    A3: 9,
    A4: 0.7 - 0.4,
    B1: 100,
    B2: 50,
    B3: 7,
    B4: 1000,
    C1: 4.35 * 100,
    C2: 435,
    D1: '435',
    E1: 0.3,
  };

  test('each function refuses an equality that the two readings decide differently', () => {
    for (const criterion of ['0.3', 'E1', '0.1+0.2']) {
      expect(valueOf(`COUNTIF(A1:A4,${criterion})`, cells)).toBe(open('COUNTIF'));
      expect(valueOf(`COUNTIFS(A1:A4,${criterion})`, cells)).toBe(open('COUNTIFS'));
      expect(valueOf(`SUMIF(A1:A4,${criterion},B1:B4)`, cells)).toBe(open('SUMIF'));
      expect(valueOf(`SUMIFS(B1:B4,A1:A4,${criterion})`, cells)).toBe(open('SUMIFS'));
      expect(valueOf(`AVERAGEIF(A1:A4,${criterion},B1:B4)`, cells)).toBe(open('AVERAGEIF'));
      expect(valueOf(`AVERAGEIFS(B1:B4,A1:A4,${criterion})`, cells)).toBe(open('AVERAGEIFS'));
      expect(valueOf(`MAXIFS(B1:B4,A1:A4,${criterion})`, cells)).toBe(open('MAXIFS'));
    }
  });

  test('an operator is open only when the difference changes its result', () => {
    // C1 is 434.99999999999994 as a double and 435 at 15 significant digits.
    for (const criterion of ['=435', '<>435', '<435', '>=435'])
      expect(valueOf(`COUNTIF(C1:C2,"${criterion}")`, cells)).toBe(open('COUNTIF'));
    expect(valueOf('COUNTIF(C1:C2,"<=435")', cells)).toBe('2');
    expect(valueOf('COUNTIF(C1:C2,">435")', cells)).toBe('0');
    expect(valueOf('COUNTIF(C1:C2,">434")', cells)).toBe('2');
    // The criterion can be the calculated number.
    expect(valueOf('COUNTIF(C2,4.35*100)', cells)).toBe(open('COUNTIF'));
    // A text of digits compares as its number in the same way.
    expect(valueOf('COUNTIF(D1,4.35*100)', cells)).toBe(refused('COUNTIF', 'number-text'));
  });

  test('a definite failure of another criterion decides the position', () => {
    expect(valueOf('SUMIFS(B1:B4,A1:A4,0.3,B1:B4,"<60")', cells)).toBe('50');
  });

  test('rounded inputs give the total', () => {
    const rounded = { ...cells, A1: 0.3, A4: 0.3 };
    expect(valueOf('SUMIF(A1:A4,0.3,B1:B4)', rounded)).toBe('1150');
    expect(valueOf('COUNTIF(A1:A4,0.3)', rounded)).toBe('3');
  });
});

describe('MAXIFS and MINIFS', () => {
  const cells = { A1: 1, A2: 3, A3: 5, B1: 'a', B2: 'b', B3: 'a' };

  test('the greatest and least selected number', () => {
    expect(valueOf('MAXIFS(A1:A3,B1:B3,"a")', cells)).toBe('5');
    expect(valueOf('MINIFS(A1:A3,B1:B3,"a")', cells)).toBe('1');
    expect(valueOf('MAXIFS(A1:A3,B1:B3,"b",A1:A3,">1")', cells)).toBe('3');
  });

  test('no selected number has no defined result', () => {
    expect(valueOf('MAXIFS(A1:A3,B1:B3,"z")', cells)).toBe(refused('MAXIFS', 'no-match'));
    expect(valueOf('MINIFS(C1:C3,B1:B3,"a")', cells)).toBe(refused('MINIFS', 'no-match'));
  });

  test('every reading of an empty cell applies', () => {
    expect(valueOf('MAXIFS(A1:A4,A1:A4,"<9")', cells)).toBe('5');
    // A4 is empty, and C4 holds a number: "<9" holds there under one reading only.
    expect(valueOf('MAXIFS(C1:C4,A1:A4,"<9")', { ...cells, C1: 10, C4: 7 })).toBe(
      refused('MAXIFS', 'empty-cell')
    );
  });
});

describe('the step cap', () => {
  test('a call past the cap gives the limit and no value', () => {
    const cells: Record<string, number> = {};
    for (let r = 1; r <= 50; r += 1) cells[`A${r}`] = r;
    expect(evalCriteria('COUNTIF(A:A,">0")', cells).value).toBe('50');
    expect(evalCriteria('COUNTIF(A:A,">0")', cells, { limits: { maxRunSteps: 40 } }).value).toBe(
      'limit'
    );
  });

  test('the wildcard matcher counts each iteration', () => {
    const long = 'a'.repeat(400);
    const run = evalCriteria('COUNTIF(A1,"*a*a*a*b")', { A1: long });
    expect(run.value).toBe('0');
    // The lookup of a long text counts its 400 code units, and the comparison counts 407 steps.
    // The matcher adds one step for each iteration.
    expect(run.steps).toBe(1238);
    expect(evalCriteria('COUNTIF(A1,"=b")', { A1: long }).steps).toBe(813);
    expect(
      evalCriteria('COUNTIF(A1,"*a*a*a*b")', { A1: long }, { limits: { maxRunSteps: 600 } }).value
    ).toBe('limit');
  });
});
