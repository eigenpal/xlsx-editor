// The references of a formula draft, and the edits that point at cells (`formula-point.ts`).
// A draft marks its caret with one `|`, or its selection with two.

import { describe, expect, test } from 'bun:test';
import type { GridRange } from '../../contracts/index.ts';
import { MAX_COLS, MAX_FORMULA_DEPTH, MAX_FORMULA_LENGTH, MAX_ROWS } from '../../store/index.ts';
import {
  completeFormula,
  formulaReferences,
  pointFormula,
  selectedCellAt,
  toggleFormulaReference,
  waitsForReference,
} from '../formula-point.ts';

const box = (r1: number, c1: number, r2 = r1, c2 = c1): GridRange => ({
  start: { row: r1, col: c1 },
  end: { row: r2, col: c2 },
});
const C3 = box(2, 2);
const C3D5 = box(2, 2, 4, 3);
const COLUMNS = box(0, 2, MAX_ROWS - 1, 3);
const ROWS = box(2, 0, 4, MAX_COLS - 1);

/** The text and the selection of a draft with `|` marks. */
function marked(draft: string): [string, number, number] {
  const [a, b, c] = draft.split('|');
  if (b === undefined) throw new Error('no mark');
  return c === undefined
    ? [a! + b, a!.length, a!.length]
    : [a! + b + c, a!.length, a!.length + b.length];
}

/** An edit result with `|` marks around the written reference, or null. */
const show = (edit: ReturnType<typeof toggleFormulaReference>): string | null =>
  edit &&
  `${edit.text.slice(0, edit.start)}|${edit.text.slice(edit.start, edit.end)}|${edit.text.slice(edit.end)}`;

test('a correction starts from the selected end only on the sheet of that reference', () => {
  const on = (draft: string, sheet: string) => selectedCellAt(...marked(draft), sheet, 'Payroll');
  expect(on('=|C3|', 'Payroll')).toEqual(C3.start);
  expect(on('=|C3|', 'Pay Rates')).toBeUndefined();
  const rates = "=SUM('Pay Rates'!C3:|$D$5|)";
  expect(on(rates, 'PAY RATES')).toEqual(C3D5.end);
  expect(on(rates, 'Payroll')).toBeUndefined();
  expect(on("=|'Pay Rates'!C3|", 'Pay Rates')).toEqual(C3.start);
});

const point = (draft: string, range = C3, sheet = 'Data'): string | null =>
  show(pointFormula(...marked(draft), range, sheet));
const toggle = (draft: string): string | null => show(toggleFormulaReference(...marked(draft)));

const named = (text: string, sheet = 'Data') =>
  formulaReferences(text, sheet).map((r) => [text.slice(r.start, r.end), r.color]);

describe('formulaReferences', () => {
  test('gives offsets from the equals sign, zero-based ranges, and the prefix in the token', () => {
    expect(formulaReferences("=SUM(A1, 'Data'!$B$2:C3)", 'data')).toEqual([
      { start: 5, end: 7, range: box(0, 0), color: 0 },
      { start: 9, end: 23, range: box(1, 1, 2, 2), color: 1 },
    ]);
  });

  test('normalizes reversed ends, and takes whole columns and rows to the grid edges', () => {
    expect(formulaReferences('=C3:B1+D:C+5:$3', 'Data').map((r) => r.range)).toEqual([
      box(0, 1, 2, 2),
      COLUMNS,
      ROWS,
    ]);
  });

  test('repeats the color of a repeated range, and takes six colors in turn', () => {
    expect(named('=A1+$A$1+Data!a1+B1+C1+D1+E1+F1+G1+B1').map(([, color]) => color)).toEqual([
      0, 0, 0, 1, 2, 3, 4, 5, 0, 1,
    ]);
  });

  test('leaves out other sheets, other workbooks, strings, names and function names', () => {
    const text = "=LOG10(A1)&\"B2\"&Other!C1&[1]Data!C2&Data:Other!C3&tax&T[C4]&'It''s'!C5";
    expect(named(text)).toEqual([['A1', 0]]);
    expect(named(text, "it's")).toEqual([
      ['A1', 0],
      ["'It''s'!C5", 1],
    ]);
  });

  test('reads an unfinished draft up to the text that does not read', () => {
    for (const draft of ['=A1+SUM(B2', '=A1+SUM((B2,', '=A1+B2+"C3', '=A1+B2+{1,', '=A1+B2)+C3'])
      expect(named(draft)).toEqual([
        ['A1', 0],
        ['B2', 1],
      ]);
    expect(named('=SUM(A1:')).toEqual([['A1', 0]]);
    for (const draft of ['', '=', 'A1', ' =A1', '=(', '=A1\u0001'])
      expect(formulaReferences(draft, 'Data')).toEqual([]);
  });

  test('stops at 64 references, and at the tokenizer caps', () => {
    expect(formulaReferences(`=${'A1+'.repeat(200)}A1`, 'Data')).toHaveLength(64);
    expect(formulaReferences(`=A1+${'1'.repeat(MAX_FORMULA_LENGTH)}`, 'Data')).toEqual([]);
    expect(named(`=A1+${'('.repeat(MAX_FORMULA_DEPTH)}B2`)).toHaveLength(2);
    expect(named(`=A1+${'('.repeat(MAX_FORMULA_DEPTH + 1)}B2`)).toEqual([['A1', 0]]);
  });
});

describe('pointFormula: insertion', () => {
  test.each([
    ['=|', '=|C3|'],
    ['= |', '= |C3|'],
    ['=SUM(|', '=SUM(|C3|'],
    ['=SUM(|)', '=SUM(|C3|)'],
    ['=sum(a1, | )', '=sum(a1, |C3| )'],
    ['=IF(A1>|,"x","y")', '=IF(A1>|C3|,"x","y")'],
    ['=IF(A1,|,1)', '=IF(A1,|C3|,1)'],
    ['=-|', '=-|C3|'],
    ['=5%+|', '=5%+|C3|'],
    ['=A1<>|', '=A1<>|C3|'],
    ['=SUM((A1,|', '=SUM((A1,|C3|'],
    ['=SUM({1,2},|', '=SUM({1,2},|C3|'],
    ['=SUM(|+tax,"a""b")', '=SUM(|C3|+tax,"a""b")'],
  ])('%s', (draft, result) => {
    expect(point(draft)).toBe(result);
  });

  test.each(['+', '-', '*', '/', '^', '&', '=', '<', '>', '<=', '>=', '<>'])(
    'after the operator %s',
    (op) => {
      expect(point(`=A1${op}|`)).toBe(`=A1${op}|C3|`);
    }
  );

  test('writes a range, whole columns and whole rows', () => {
    expect(point('=SUM(|', C3D5)).toBe('=SUM(|C3:D5|');
    expect(point('=SUM(|', COLUMNS)).toBe('=SUM(|C:D|');
    expect(point('=SUM(|', ROWS)).toBe('=SUM(|3:5|');
    expect(point('=|', box(MAX_ROWS - 1, MAX_COLS - 1))).toBe('=|XFD1048576|');
  });

  test('takes one cell of the same sheet after a range operator', () => {
    expect(point('=SUM(A1:|')).toBe('=SUM(A1:|C3|');
    expect(point('=SUM(Data!A1:|)')).toBe('=SUM(Data!A1:|C3|)');
    expect(point('=OFFSET(A1,1,1):|')).toBe('=OFFSET(A1,1,1):|C3|');
    expect(point('=A1:B2:|')).toBe('=A1:B2:|C3|');
    expect(point('=SUM(A1:|', C3D5)).toBeNull();
    for (const draft of [
      '=Other!A1:|',
      '=Other!A1:B2:|',
      '=[1]Data!A1:|',
      '=A:|',
      '=5:|',
      '="a":|',
    ])
      expect(point(draft)).toBeNull();
  });

  test('a drag from the first draft gives each range, with no trace of the one before', () => {
    const start = marked('=SUM(|)');
    expect(pointFormula(...start, C3, 'Data')?.text).toBe('=SUM(C3)');
    expect(pointFormula(...start, C3D5, 'Data')?.text).toBe('=SUM(C3:D5)');
  });
});

describe('pointFormula: replacement', () => {
  test.each([
    ['=|A1|', '=|C3|'],
    ['=A1+|B2|', '=A1+|C3|'],
    ['=A|1+B2', '=|C3|+B2'],
    ['=A1|+B2', '=|C3|+B2'],
    ['=A1+|B2', '=A1+|C3|'],
    ['=A1+B|2', '=A1+|C3|'],
    ['=SUM(A1|)', '=SUM(|C3|)'],
    ['=SUM(A1|', '=SUM(|C3|'],
    ['=SUM(A1:|B2)', '=SUM(|C3|)'],
    ['=SUM(A1:B2:D|4)', '=SUM(A1:B2:|C3|)'],
    [' =A1|', null],
  ])('%s', (draft, result) => {
    expect(point(draft)).toBe(result);
  });

  test('keeps the markers of each side', () => {
    expect(point('=SUM($A$|1)', C3D5)).toBe('=SUM(|$C$3:$D$5|)');
    expect(point('=SUM($A1:B$|2)', C3D5)).toBe('=SUM(|$C3:D$5|)');
    // The second end is the first corner here.
    expect(point('=SUM(B$2:$A|1)', C3D5)).toBe('=SUM(|$C3:D$5|)');
    expect(point('=SUM($A:|B)', COLUMNS)).toBe('=SUM(|$C:D|)');
    expect(point('=SUM($1:|$2)', ROWS)).toBe('=SUM(|$3:$5|)');
    expect(point('=SUM($A:|$B)')).toBe('=SUM(|$C3|)');
  });

  test('keeps the prefix of the same sheet as it is written', () => {
    expect(point("=1+'data'!$A1|*2")).toBe("=1+|'data'!$C3|*2");
    expect(point("=|'It''s'!A1|", C3D5, "It's")).toBe("=|'It''s'!C3:D5|");
    expect(point('=da|ta!A1')).toBe('=|data!C3|');
  });

  test('keeps all other text', () => {
    const draft = '= sum( a1|,\n"A1 ""x""" , Other!B2,\ttax ) & {1,2} ';
    expect(point(draft)).toBe('= sum( |C3|,\n"A1 ""x""" , Other!B2,\ttax ) & {1,2} ');
  });

  test('refuses a reference to another sheet or workbook, or to several sheets', () => {
    for (const ref of ['Other!A1', '[1]Data!A1', '[Book.xlsx]Data!A1', 'Data:Other!A1'])
      for (const draft of [`=|${ref}|`, `=${ref}|+1`, `=|${ref}`]) expect(point(draft)).toBeNull();
  });
});

describe('pointFormula: one end of a range', () => {
  const E10 = box(9, 4);

  test.each([
    ['the last end', '=SUM(E5:|E14|)', '=SUM(E5:|E10|)'],
    ['the first end', '=SUM(|E5|:E14)', '=SUM(|E10|:E14)'],
    ['an end of an open call', '=SUM(E5:|E14|', '=SUM(E5:|E10|'],
    ['an end at the end of a complete formula', '=E5:|E14|', '=E5:|E10|'],
    ['an end that the other end passes', '=SUM(E12:|E14|)', '=SUM(E12:|E10|)'],
    ['the end of one range among others', '=E5:E14+E5:|E14|+E14', '=E5:E14+E5:|E10|+E14'],
    ['an end next to another range operator', '=SUM(A1:|B2|:D4)', '=SUM(A1:|E10|:D4)'],
  ])('%s', (_, draft, result) => {
    expect(point(draft, E10)).toBe(result);
  });

  test('each end keeps its own markers, and the other end keeps its text', () => {
    expect(point('=SUM($E$5:|$E$14|)', E10)).toBe('=SUM($E$5:|$E$10|)');
    expect(point('=SUM(|$E5|:E$14)', E10)).toBe('=SUM(|$E10|:E$14)');
    expect(point('=SUM($E5:|E$14|)', E10)).toBe('=SUM($E5:|E$10|)');
    // The markers follow the written end, not the corner of the range.
    expect(point('=SUM($E$14:|E5|)', E10)).toBe('=SUM($E$14:|E10|)');
    expect(point('=sum(e5:|e14|)', E10)).toBe('=sum(e5:|E10|)');
  });

  test('keeps the prefix of the same sheet, selected with the first end or not', () => {
    expect(point("=SUM('data'!e5:|e14|)", E10)).toBe("=SUM('data'!e5:|E10|)");
    expect(point('=SUM(Data!|E5|:E14)', E10)).toBe('=SUM(Data!|E10|:E14)');
    expect(point('=SUM(|Data!E5|:E14)', E10)).toBe('=SUM(Data!|E10|:E14)');
    expect(point("=SUM('It''s'!|E5|:E14)", E10, "It's")).toBe("=SUM('It''s'!|E10|:E14)");
    expect(point("=SUM('E5'!|E5|:E14)", E10, 'E5')).toBe("=SUM('E5'!|E10|:E14)");
  });

  test('keeps the spaces and all other text', () => {
    expect(point('=SUM( E5 : |E14| )', E10)).toBe('=SUM( E5 : |E10| )');
    expect(point('=SUM( |E5| : E14 )', E10)).toBe('=SUM( |E10| : E14 )');
    expect(point('= sum( "E5:E14" ,\n\tE5:|E14| , tax ) ', E10)).toBe(
      '= sum( "E5:E14" ,\n\tE5:|E10| , tax ) '
    );
  });

  test('takes one cell, so a drag writes no range inside a range', () => {
    for (const draft of [
      '=SUM(E5:|E14|)',
      '=SUM(|E5|:E14)',
      '=SUM(E5 : |E14|)',
      '=SUM(|E5| : E14)',
      '=SUM(E5 : E1|4)',
      '=SUM(A1:B2:|D4|)',
      '=SUM(Data!E5:|Data!E14|)',
    ])
      for (const range of [C3D5, COLUMNS, ROWS])
        expect([draft, point(draft, range)]).toEqual([draft, null]);
  });

  test('the moving corner replaces one end even when a drag goes up or left', () => {
    const move = (draft: string, cell: GridRange['start']) =>
      show(pointFormula(...marked(draft), C3D5, 'Data', cell));
    expect(move('=SUM(Data!|$E5|:E$14)', C3D5.start)).toBe('=SUM(Data!|$C3|:E$14)');
    expect(move('=SUM(E5:|E$14|)', C3D5.end)).toBe('=SUM(E5:|D$5|)');
    expect(move('=SUM(E5:|)', C3D5.start)).toBe('=SUM(E5:|C3|)');
    expect(move('=SUM(|E5:E14|)', C3D5.start)).toBe('=SUM(|C3:D5|)');
    expect(move('=SUM(E5:|E14|)', { row: 5, col: 3 })).toBeNull();
    expect(move('=SUM(Other!E5:|E14|)', C3D5.end)).toBeNull();
  });

  test('a new press from the first draft leaves no trace of the one before', () => {
    const start = marked('=SUM(E5:|E14|)');
    expect(pointFormula(...start, E10, 'Data')?.text).toBe('=SUM(E5:E10)');
    expect(pointFormula(...start, C3, 'Data')?.text).toBe('=SUM(E5:C3)');
  });

  test('the whole range and the caret alone still give the whole reference', () => {
    for (const draft of ['=SUM(|E5:E14|)', '=SUM(E5:E1|4)', '=SUM(E5:|E14)', '=SUM(E|5:E14)']) {
      expect(point(draft, E10)).toBe('=SUM(|E10|)');
      expect(point(draft, C3D5)).toBe('=SUM(|C3:D5|)');
    }
  });

  test.each([
    [
      'part of an end, or more than one end',
      [
        '=E5:|E1|4',
        '=E5:E|14|',
        '=$E$5:$|E$14|',
        '=E5|:E14|',
        '=|E5:|E14',
        '=E|5:E14|',
        '=E5|:|E14',
      ],
    ],
    ['an end with other text', ['=SUM(E5:|E14)|', '=SUM(|(E5|:E14)', '=E5:|E14+|1']],
    ['part of a prefix', ['=Da|ta!E5|:E14', '=Data|!E5|:E14', '=|Data!|E5:E14']],
    [
      'a range of another sheet or workbook, or of several sheets',
      [
        '=SUM(Other!E5:|E14|)',
        '=SUM(Other!|E5|:E14)',
        '=SUM(|Other!E5|:E14)',
        '=SUM(Other!E5 : |E14|)',
        '=SUM([1]Data!E5:|E14|)',
        '=SUM([1]Data!|E5|:E14)',
        "=SUM('[Book.xlsx]Data'!E5:|E14|)",
        '=SUM(Data:Other!E5:|E14|)',
        "=SUM('Data:Other'!|E5|:E14)",
        '=SUM(|E5|:Other!E14)',
      ],
    ],
    ['the text of a string', ['="E5:|E14|"', '="|E5|:E14"', '="SUM(E5:|E14|)"&A1']],
    ['a quoted sheet name', ["='E14 |E5|'!A1:B2", "='|E14|'!E5:E14"]],
    ['whole columns and whole rows', ['=SUM(A:|B|)', '=SUM(|A|:B)', '=SUM(1:|5|)', '=SUM(|$1|:5)']],
    ['a draft with a problem before the end', ['=*E5:|E14|', '=1 2+E5:|E14|']],
  ])('refuses %s', (_, drafts) => {
    for (const draft of drafts) expect([draft, point(draft, E10)]).toEqual([draft, null]);
  });

  test('refuses a cell outside the grid and a result past the formula length', () => {
    expect(point('=E5:|E14|', box(MAX_ROWS, 0))).toBeNull();
    const draft = `=E5:E14${' '.repeat(MAX_FORMULA_LENGTH - 6)}`;
    expect(pointFormula(draft, 4, 7, E10, 'Data')?.text).toHaveLength(MAX_FORMULA_LENGTH + 1);
    expect(pointFormula(draft, 4, 7, box(99, 4), 'Data')).toBeNull();
  });
});

describe('pointFormula: refusals', () => {
  test('the end of a complete formula points at nothing', () => {
    for (const draft of [
      '=A1|',
      '=A1+B2|',
      '=A1| ',
      '=A1 |',
      '=A1:B2|',
      '=SUM(A1)|',
      '=5|',
      '=5%|',
    ])
      expect(point(draft)).toBeNull();
  });

  test.each([
    ['a caret in or after a string', ['="a|b"', '="a"|', '=A1&"|"', '="|A1|"']],
    ['a string with no end', ['="A1|', '=|&"a']],
    [
      'a number, a name, a function or an error',
      ['=1|2', '=ta|x', '=tax|', '=SU|M(A1)', '=SUM|(A1)', '=|#REF!'],
    ],
    ['an unfinished reference', ['=A|', '=A1:B|', '=Data!|', '=$|', '=Data!A|']],
    [
      'an operand with no operator before it',
      ['=|5', '=|SUM(A1)', '=| A1', '=A1 |B', '=SUM(A1 |', '=(A1)|'],
    ],
    [
      'a selection that is not one reference',
      ['=|A|1', '=A|1:B|2', '=|A1+B2|', '=A1|+|B2', '=|5|', '|=A1|', '=Data!|A1|'],
    ],
    ['a caret inside an operator', ['=A1<|>B1']],
    ['a comma outside a call', ['=A1,|', '=A1,B2|']],
    ['an array constant', ['={|', '={1,|', '={1,|}', '=SUM({1;|})', '={A1|}']],
    ['a problem before the caret', ['=*|', '=1 2+|', '=A1)+|', '=SUM(A1))|', '=1+*A1|+2']],
    ['an array operand that a range changes', ['=|:B2', '=A|1:B2:D4:E5+R1C1']],
    ['text that is not a formula', ['A1|', 'SUM(|', '|', '|=', '|=A1']],
  ])('%s', (_, drafts) => {
    for (const draft of drafts) expect([draft, point(draft)]).toEqual([draft, null]);
  });

  test('offsets outside the draft and ranges outside the grid', () => {
    for (const [start, end] of [
      [0, 0],
      [0, 1],
      [2, 1],
      [1, 2],
      [2, 2],
      [1.5, 1.5],
      [NaN, NaN],
    ])
      expect(pointFormula('=', start!, end!, C3, 'Data')).toBeNull();
    for (const range of [
      box(-1, 0),
      box(0, -1),
      box(2, 2, 1, 2),
      box(0, 3, 0, 2),
      box(0, 0, MAX_ROWS, 0),
      box(0, 0, 0, MAX_COLS),
      box(0.5, 0),
      box(NaN, NaN),
    ])
      expect(point('=|', range)).toBeNull();
  });

  test('a result past the formula length', () => {
    const fits = `=${' '.repeat(MAX_FORMULA_LENGTH - 2)}`;
    expect(pointFormula(fits, 1, 1, C3, 'Data')?.text).toHaveLength(MAX_FORMULA_LENGTH + 1);
    expect(pointFormula(`${fits} `, 1, 1, C3, 'Data')).toBeNull();
  });
});

describe('toggleFormulaReference', () => {
  const cycle = (draft: string, steps: number): string[] => {
    let [text, start, end] = marked(draft);
    return Array.from({ length: steps }, () => {
      const next = toggleFormulaReference(text, start, end)!;
      ({ text, start, end } = next);
      return text;
    });
  };

  test('goes through the four forms of a cell from the result of each step', () => {
    expect(cycle('=A1|', 4)).toEqual(['=$A$1', '=A$1', '=$A1', '=A1']);
    expect(cycle('=SUM(|A1:B2|)', 4)).toEqual([
      '=SUM($A$1:$B$2)',
      '=SUM(A$1:B$2)',
      '=SUM($A1:$B2)',
      '=SUM(A1:B2)',
    ]);
  });

  test('whole columns and whole rows have two forms', () => {
    expect(cycle('=SUM(A:C|)', 2)).toEqual(['=SUM($A:$C)', '=SUM(A:C)']);
    expect(cycle('=SUM(1:3|', 2)).toEqual(['=SUM($1:$3', '=SUM(1:3']);
  });

  test('both ends follow the first end, in their order', () => {
    expect(toggle('=B2:$A$1|')).toBe('=|$B$2:$A$1|');
    expect(toggle('=B$2:$A1|')).toBe('=|$B2:$A1|');
  });

  test('keeps the prefix and all other text', () => {
    expect(toggle('= sum( "A1" ,\'My data\'!b2| , tax')).toBe(
      '= sum( "A1" ,|\'My data\'!$B$2| , tax'
    );
  });

  test('refuses anything that is not one reference of the workbook', () => {
    for (const draft of [
      '=[1]Data!A1|',
      '=Data:Other!A1|',
      '="A1|"',
      '=tax|',
      '=LOG10|(1)',
      '=A1+|',
      '=|A1+B2|',
      '=|A|1',
      '=A1+"B2|',
      'A1|',
      '|=A1',
      '=|',
    ])
      expect([draft, toggle(draft)]).toEqual([draft, null]);
  });
});

describe('waitsForReference', () => {
  const at = (text: string) => {
    const caret = text.indexOf('|');
    return waitsForReference(text.replaceAll('|', ''), caret, 'Costs');
  };

  test('is true only where an operand is missing (Part 1, 18.17.2.2)', () => {
    for (const text of ['=|', '=SUM(|', '=SUM(|)', '=B1+|', '=SUM(B1,|', '=SUM(B1, |', '=(|'])
      expect([text, at(text)]).toEqual([text, {}]);
    for (const text of ['=B1|', '=|B1', '=SUM(B1|', '=5%|', '=SUM(B1)|', '="a|', 'B1+|', '|=B1'])
      expect([text, at(text)]).toEqual([text, null]);
  });

  test('gives the cell before a range operator on the same sheet', () => {
    expect(at('=SUM(B3:|')).toEqual({ from: { row: 2, col: 1 } });
    expect(at('=SUM(costs!$B$3 : |)')).toEqual({ from: { row: 2, col: 1 } });
    for (const text of ['=Other!B3:|', '=Rate:|', '=B3:C4:|'])
      expect([text, at(text)]).toEqual([text, {}]);
  });
});
// A reference with no sheet name is on the sheet of the formula (ECMA-376 Part 1, 18.17.2.3).
describe('a shown sheet that is not the sheet of the formula', () => {
  const away = (draft: string, range = C3, shown = 'Costs'): string | null =>
    show(pointFormula(...marked(draft), range, shown, undefined, 'Data'));

  test.each([
    ['=SUM(|', C3D5, 'Costs', '=SUM(|Costs!C3:D5|'],
    ['=SUM(|)', C3, 'Unit costs', "=SUM(|'Unit costs'!C3|)"],
    ['=SUM(|)', C3, "Bob's", "=SUM(|'Bob''s'!C3|)"],
    ['=SUM(A1,|)', COLUMNS, 'Costs', '=SUM(A1,|Costs!C:D|)'],
    ['=IF(SUM(|),1)', ROWS, 'Costs', '=IF(SUM(|Costs!3:5|),1)'],
    // A selected reference goes, with the name of its sheet.
    ['=SUM(|A1:B2|)', C3, 'Costs', '=SUM(|Costs!C3|)'],
    ['=SUM(|Costs!A1|)', C3D5, 'Costs', '=SUM(|Costs!C3:D5|)'],
    // A reference to a third sheet, to another workbook, or to several sheets goes too.
    ['=SUM(|Other!$A1|,B2)', C3, "Bob's", "=SUM(|'Bob''s'!$C3|,B2)"],
    ['=SUM([1]Data!A$1|)', C3, 'Costs', '=SUM(|Costs!C$3|)'],
    ['=SUM(|Costs:Other!A1|)', C3, 'Costs', '=SUM(|Costs!C3|)'],
  ])('%s with %o on %s', (draft, range, shown, result) => {
    expect(away(draft, range, shown)).toBe(result);
  });

  test('one operand of a range operator keeps its sheet', () => {
    for (const draft of ['=SUM(|A1| : B2)', '=SUM(A1:|B2|)', '=SUM(Other!A1:|B2|)'])
      expect(away(draft)).toBeNull();
  });

  test('back on the sheet of the formula, `anySheet` takes a reference to another sheet', () => {
    const back = (draft: string): string | null =>
      show(pointFormula(...marked(draft), C3, 'Data', undefined, 'Data', true));
    expect(back('=SUM(|Other!$A$1|,B2)')).toBe('=SUM(|$C$3|,B2)');
    expect(back('=SUM(Data!A1|,B2)')).toBe('=SUM(|Data!C3|,B2)');
    expect(back('=Other!A1|')).toBeNull();
  });

  test('the sheet of the formula needs no name', () => {
    expect(away('=SUM(|', C3, 'Data')).toBe('=SUM(|C3|');
    expect(away('=SUM(|', C3, 'DATA')).toBe('=SUM(|C3|');
  });

  test('only the references to the shown sheet are found', () => {
    const text = "=A1+Costs!B2+'costs'!B3+Data!C4+[1]Costs!D5+Costs:Data!E6";
    const found = (shown: string): string[] =>
      formulaReferences(text, shown, 'Data').map((r) => text.slice(r.start, r.end));
    expect(found('Costs')).toEqual(['Costs!B2', "'costs'!B3"]);
    expect(found('Data')).toEqual(['A1', 'Data!C4']);
  });
});

test('completeFormula takes a formula that can be read to its end', () => {
  const complete = (text: string): boolean => completeFormula(text);
  expect(['=1', '=A1', '=SUM(A1)', '=PI()', '=A1+Costs!B2'].filter(complete)).toHaveLength(5);
  expect(['', 'A1', '=', '=SUM(', '=SUM(A1', '=A1+', '="a'].filter(complete)).toEqual([]);
});
