import { describe, expect, test } from 'bun:test';
import { PREDEFINED_FUNCTIONS } from '../../store/formula/predefined-functions.generated.ts';
import { MAX_FORMULA_DEPTH, MAX_FORMULA_LENGTH } from '../../store/formula/tokenizer.ts';
import { readFormulaInput } from '../../store/index.ts';
import { formulaHint, formulaSuggestions, MAX_SUGGESTIONS } from '../formula-suggest.ts';

/** A draft with `|` at the caret, as its text and offset. */
function at(draft: string): [text: string, caret: number] {
  const caret = draft.indexOf('|');
  if (caret < 0) throw new Error(`no caret in ${draft}`);
  return [draft.slice(0, caret) + draft.slice(caret + 1), caret];
}

const suggest = (draft: string) => {
  const [text, caret] = at(draft);
  return formulaSuggestions(text, caret, caret);
};
const names = (draft: string) => suggest(draft).map((s) => s.name);

/** The draft after the choice `name`, with `|` at its caret. */
function accept(draft: string, name: string): string {
  const choice = suggest(draft).find((s) => s.name === name);
  if (!choice) throw new Error(`${name} is not offered for ${draft}`);
  return `${choice.text.slice(0, choice.caret)}|${choice.text.slice(choice.caret)}`;
}

/** The hint as `NAME:active`, or null. */
function hint(draft: string): string | null {
  const found = formulaHint(...at(draft));
  return found && `${found.name}:${found.active}`;
}

/** Every function with known parameters. */
const OFFERED = [...PREDEFINED_FUNCTIONS].filter((name) => hint(`=${name}(|`) !== null);

describe('formulaSuggestions', () => {
  test('offers common functions first and reaches all listed functions from their first letter', () => {
    expect(names('=su|')).toEqual([
      'SUM',
      'SUMIF',
      'SUMIFS',
      'SUBTOTAL',
      'SUMPRODUCT',
      'SUMSQ',
      'SUBSTITUTE',
    ]);
    expect(names('=A|')[0]).toBe('AVERAGE');
    expect(names('=i|').slice(0, 2)).toEqual(['IF', 'IFERROR']);
    for (const letter of 'ABCDEFGHIJKLMNOPQRSTUVWXYZ') {
      const matches = names(`=${letter}|`);
      expect(matches.length).toBeLessThanOrEqual(MAX_SUGGESTIONS);
      expect(new Set(matches)).toEqual(new Set(OFFERED.filter((name) => name.startsWith(letter))));
    }
    expect(names('=s|').indexOf('SEARCH')).toBeGreaterThan(7);
  });

  test('leaves a complete logical constant alone', () => {
    expect(names('=TRU|')).toContain('TRUNC');
    expect(names('=TRUE|')).toEqual([]);
    expect(names('=IF(A1,falSe|,B1)')).toEqual([]);
  });

  test('puts an exact name first', () => {
    expect(names('=count|')).toEqual(['COUNT', 'COUNTA', 'COUNTIF', 'COUNTIFS', 'COUNTBLANK']);
    expect(names('=DAY|')[0]).toBe('DAY');
  });

  test('gives the draft and the caret after the choice', () => {
    expect(suggest('=su|')[1]).toEqual({
      name: 'SUMIF',
      signature: 'SUMIF(cell-range, selection-criteria, [sum-range])',
      text: '=SUMIF(',
      caret: 7,
    });
    expect(accept('=IF(A1,rou|', 'ROUND')).toBe('=IF(A1,ROUND(|');
    expect(accept('=IF(A1,rou|,B2)', 'ROUND')).toBe('=IF(A1,ROUND(|,B2)');
    expect(accept("=su|'My sheet'!A1)", 'SUM')).toBe("=SUM(|'My sheet'!A1)");
    expect(accept('=A1*2 +\n su|', 'SUM')).toBe('=A1*2 +\n SUM(|');
  });

  test('uses the parenthesis that follows the name', () => {
    expect(accept('=su|(A1:A3)', 'SUM')).toBe('=SUM(|A1:A3)');
    expect(accept('=log1|(8)', 'LOG10')).toBe('=LOG10(|8)');
    // No space can separate the name from its parenthesis (18.17.2).
    expect(names('=su| (A1:A3)')).toEqual([]);
  });

  test.each([
    ['arguments', '=SUM|(F5:F14)', 'SUMIF', '=SUMIF(|F5:F14)'],
    ['a shorter name', '=S|(F5:F14)', 'SUM', '=SUM(|F5:F14)'],
    ['another name', '=av|(F5:F14)', 'AVERAGE', '=AVERAGE(|F5:F14)'],
    ['no argument', '=COUNT|()', 'COUNTA', '=COUNTA(|)'],
    ['no closing parenthesis', '=COUNT|(F5', 'COUNTA', '=COUNTA(|F5'],
    ['spacing', '= COUNT|( F5 : F14 ,\n G5 ) * 2', 'COUNTA', '= COUNTA(| F5 : F14 ,\n G5 ) * 2'],
    ['a call around it', '=IF(A1,SUM|(B1:B3),"a)")&"("', 'SUMSQ', '=IF(A1,SUMSQ(|B1:B3),"a)")&"("'],
    ['calls inside it', '=ROUND|(SUM(A1,B1),2)', 'ROUNDUP', '=ROUNDUP(|SUM(A1,B1),2)'],
    [
      'a quoted sheet name',
      "=COUNT|('It''s (1)'!A1:A3)",
      'COUNTIF',
      "=COUNTIF(|'It''s (1)'!A1:A3)",
    ],
    ['the same name twice', '=SUM(A1)+SUM|(A1)', 'SUMSQ', '=SUM(A1)+SUMSQ(|A1)'],
    ['after an operator', '=A1:B2+LOG|(8)', 'LOG10', '=A1:B2+LOG10(|8)'],
  ])('changes the name of a call and keeps the rest: %s', (_, draft, name, after) => {
    expect(accept(draft, name)).toBe(after);
  });

  test('puts a complete call first, and marks that row only', () => {
    const list = suggest('=count|(F5:F14)');
    expect(list.map((s) => s.name)).toEqual([
      'COUNT',
      'COUNTA',
      'COUNTIF',
      'COUNTIFS',
      'COUNTBLANK',
    ]);
    expect(list.map((s) => s.complete)).toEqual([true, ...Array(4).fill(undefined)]);
    // The choice changes the case of the name only.
    expect(accept('=count|(F5:F14)', 'COUNT')).toBe('=COUNT(|F5:F14)');
    // Without its `(`, or as a part of a name, the draft is not complete.
    for (const draft of ['=count|', '=coun|(F5:F14)', '=count|+1'])
      expect(suggest(draft).some((s) => 'complete' in s)).toBe(false);
  });

  test('never offers to replace a complete call without that call as the first row', () => {
    for (const name of PREDEFINED_FUNCTIONS) {
      const list = suggest(`=${name}|(A1)`);
      if (list.length === 0) continue;
      expect([list[0]!.name, list[0]!.complete, list[0]!.text]).toEqual([
        name,
        true,
        `=${name}(A1)`,
      ]);
      expect(list.length).toBeGreaterThan(1);
      for (const s of list) expect(s.text).toBe(`=${s.name}(A1)`);
    }
    // `N` and `T` are functions with no row in the list, and they start other names.
    expect([names('=N|(A1)'), names('=T|(A1)')]).toEqual([[], []]);
    expect(names('=no|(A1)').slice(0, 2)).toEqual(['NOT', 'NOW']);
    expect(names('=to|(A1)')).toEqual(['TODAY']);
  });

  test.each([
    ['no longer name', '=MAX|(F5:F14)'],
    ['the longest name of its kind', '=SUMIFS|(F5:F14)'],
    ['the caret inside a complete name', '=S|UM(F5:F14)'],
    ['the caret before the name', '=|SUM(F5:F14)'],
    ['the caret in the arguments', '=SUM(F5|:F14)'],
    ['a space before the parenthesis', '=SUM| (F5:F14)'],
    ['a string', '="SUM|(F5:F14)"'],
    ['a quoted sheet name', "='SUM|(1)'!A1"],
    ['after a sheet prefix', '=Costs!SUM|(A1)'],
    ['after a quoted sheet prefix', "='My sheet'!SUM|(A1)"],
    ['the end of a range', '=A1:COUNT|(A1)'],
    ['an external name', '=[1]!SUM|(A1)'],
    ['an array constant', '={SUM|(A1)}'],
    ['after an operand', '=A1 SUM|(A1)'],
    ['a name with a prefix', '=_xlfn.SUM|(A1)'],
    ['text that is not a formula', 'SUM|(F5:F14)'],
  ])('leaves a call alone: %s', (_, draft) => {
    expect(suggest(draft)).toEqual([]);
  });

  test('matches the whole name around the caret, so a choice drops no typed text', () => {
    expect(accept('=s|um', 'SUMIF')).toBe('=SUMIF(|');
    expect(names('=su|A1+2')).toEqual([]);
    expect(names('=su|x')).toEqual([]);
  });

  test('offers a name at each place where an operand can start', () => {
    for (const draft of [
      '=-su|',
      '=1+su|',
      '=A1&su|',
      '=A1<>su|',
      '=(su|',
      '=SUM((A1,su|',
      '= su|',
    ])
      expect(names(draft)[0]).toBe('SUM');
    expect(names('=IF("a,(""b",su|')[0]).toBe('SUM');
    expect(names("=IF('It''s (1'!A1,su|")[0]).toBe('SUM');
    expect(names('=SUM(Costs[[#Data],[Net]])+su|')[0]).toBe('SUM');
    expect(names('=SUM({1,2;3,4})+su|')[0]).toBe('SUM');
    expect(names('=#N/A+su|')[0]).toBe('SUM');
  });

  test.each([
    ['text that is not a formula', 'su|'],
    ['no name yet', '=|'],
    ['no argument yet', '=IF(|'],
    ['before a name', '=|su'],
    ['a number', '=12|'],
    ['an exponent', '=1e|'],
    ['a string', '="su|'],
    ['a closed string', '="su|"'],
    ['a string with a doubled quote', '="a""su|"'],
    ['a quoted sheet name', "='su|"],
    ['a sheet prefix', '=su|!A1'],
    ['a sheet range prefix', '=su|:Sheet3!A1'],
    ['after a sheet prefix', '=Sheet1!su|'],
    ['after a quoted sheet prefix', "='My sheet'!su|"],
    ['an external workbook', '=[su|'],
    ['an external sheet', '=[1]su|'],
    ['an external name', '=[1]Sheet1!su|'],
    ['a table name', '=su|[Net]'],
    ['a table column', '=Costs[su|'],
    ['a closed table column', '=Costs[su|]'],
    ['an escaped bracket in a column', "=Costs[a'] su|]"],
    ['the end of a range', '=A1:su|'],
    ['the start of a column range', '=su|:SV'],
    ['an absolute column', '=$su|'],
    ['a cell', '=SU1|'],
    ['a cell with the name of a function', '=LOG10|'],
    ['an array constant', '={su|'],
    ['an error constant', '=#N/A|'],
    ['an open error constant', '=#N|'],
    ['after an operand', '=A1 su|'],
    ['after a call', '=SUM(A1)su|'],
    ['a name with another character', '=su_|'],
    ['a letter that folds to ASCII', '=\u017Fu|'],
    ['brackets that do not match', '=SUM(A1})+su|'],
  ])('offers nothing: %s', (_, draft) => {
    expect(suggest(draft)).toEqual([]);
  });

  test('needs one caret inside the text', () => {
    expect(formulaSuggestions('=su', 1, 3)).toEqual([]);
    expect(formulaSuggestions('=SUM(F5:F14)', 1, 4)).toEqual([]);
    for (const caret of [-1, 0, 4, 1.5, NaN, Infinity])
      expect(formulaSuggestions('=su', caret, caret)).toEqual([]);
  });

  test.each(['TODAY', 'PI', 'RAND', 'NOW', 'NA'])('completes %s without arguments', (name) => {
    const typed = name.toLowerCase();
    expect(accept(`=${typed}|`, name)).toBe(`=${name}()|`);
    expect(accept(`=IF(A1,${typed}|,B1)`, name)).toBe(`=IF(A1,${name}()|,B1)`);
    expect(accept(`=SUM(${typed}|)`, name)).toBe(`=SUM(${name}()|)`);
  });

  test('uses the parentheses already in the draft and preserves any arguments', () => {
    expect(accept('=TO|()+1', 'TODAY')).toBe('=TODAY()|+1');
    expect(accept('=TO|(B4)', 'TODAY')).toBe('=TODAY(|B4)');
    expect(accept('=IF(A1,RO|,2)', 'ROUND')).toBe('=IF(A1,ROUND(|,2)');
  });

  test('writes signatures in formula notation', () => {
    const signature = (name: string) => suggest(`=${name}|`)[0]?.signature;
    expect(signature('SUM')).toBe('SUM(argument-1, [argument-2], …)');
    expect(signature('SUBTOTAL')).toBe('SUBTOTAL(function-number, argument-1, [argument-2], …)');
    expect(signature('SUMIFS')).toBe(
      'SUMIFS(sum-range, cell-range-1, selection-criteria-1, [cell-range-2], [selection-criteria-2], …)'
    );
    expect(signature('COUNTIFS')).toBe(
      'COUNTIFS(cell-range-1, selection-criteria-1, [cell-range-2], [selection-criteria-2], …)'
    );
    expect(signature('TODAY')).toBe('TODAY()');
  });

  test('offers each function by its whole name, and a formula entry accepts the call', () => {
    expect(OFFERED.length).toBeGreaterThan(100);
    for (const name of OFFERED) {
      // LOG10 alone is a cell (18.17.5.1), so it is offered for `LOG`.
      const typed = name === 'LOG10' ? 'LOG' : name;
      const choice = suggest(`=${typed.toLowerCase()}|`).find((s) => s.name === name);
      const tail = ['TODAY', 'PI', 'RAND', 'NOW', 'NA'].includes(name) ? '()' : '(';
      expect(choice?.text).toBe(`=${name}${tail}`);
      expect(readFormulaInput(`${name}(1)`)).toEqual({ ok: true, text: `${name}(1)` });
    }
    for (let c = 65; c <= 90; c += 1)
      for (const name of names(`=${String.fromCharCode(c)}|`)) expect(OFFERED).toContain(name);
  });
});

describe('formulaHint', () => {
  test('gives the call, its parameters and the active argument', () => {
    expect(formulaHint(...at('=sumif(A1:A3,|'))).toEqual({
      name: 'SUMIF',
      args: ['cell-range', 'selection-criteria', '[sum-range]'],
      active: 1,
    });
    expect(formulaHint(...at('=TODAY(|)'))).toEqual({ name: 'TODAY', args: [], active: 0 });
  });

  test.each([
    ['=SUM(|', 'SUM:0'],
    ['=SUM(|A1,B1)', 'SUM:0'],
    ['=SUM(A1|,B1)', 'SUM:0'],
    ['=SUM(A1,|B1)', 'SUM:1'],
    ['=IF(A1,,|', 'IF:2'],
    ['=IF(A1>1,ROUND(B1,|2),C1)', 'ROUND:1'],
    ['=IF(A1>1,ROUND(B1,2|),C1)', 'ROUND:1'],
    ['=IF(A1>1,ROUND(B1,2)|,C1)', 'IF:1'],
    ['=IF(A1>1,ROUND(B1,2),|C1)', 'IF:2'],
    ['=IF(A1,rou|', 'IF:1'],
    // Strings, with a comma, a parenthesis and a doubled quote (18.17.2.1).
    ['=SUMIF(A1:A3,">5,(|', 'SUMIF:1'],
    ['=IF(A1="a"",)",|', 'IF:1'],
    // Sheet names and an external workbook (18.17.2.3).
    ["=SUMIF('A, (b)''s'!A1:A3,|", 'SUMIF:1'],
    ["=SUMIF('[Book,1.xlsx]S'!A1:A3,|", 'SUMIF:1'],
    ['=SUMIF([1]Sheet1!A1:A3,|', 'SUMIF:1'],
    // Ranges, structured references and array constants.
    ['=VLOOKUP($A$1,B:D,|', 'VLOOKUP:2'],
    ['=SUMIF(Costs[[#Data],[Net]],|', 'SUMIF:1'],
    ["=SUMIF(Costs[a'],b],|", 'SUMIF:1'],
    ['=SUM({1,2;3,4},|', 'SUM:1'],
    ['=SUM({1,2|', 'SUM:0'],
    // The comma of a group is the union operator (18.17.2.2).
    ['=RANK(A1,(B1,C1|),1)', 'RANK:1'],
    ['=RANK(A1,(B1,C1),|1)', 'RANK:2'],
    ['=SUM(A1:(B1,|', 'SUM:0'],
    ['=SUM(#DIV/0!,#N/A,|', 'SUM:2'],
    ['=LOG10(|', 'LOG10:0'],
    ['=SUM(A1:INDEX(B:B,|', 'INDEX:1'],
  ])('reads %s', (draft, expected) => {
    expect(hint(draft)).toBe(expected);
  });

  test.each([
    '|=SUM(A1)',
    '=|SUM(A1)',
    '=SUM|(A1)',
    '=SUM(A1)|',
    'SUM(|',
    '=(A1,|',
    '=SUM (|',
    '="SUM(|',
    '=Sheet1!SUM(|',
    '=SUM(A1}|',
    '=SUM({1)|',
    // The innermost call has no known parameters, so the call around it is not the answer.
    '=SUM(myFunction(|',
    '=\u017Fum(|',
    '=constructor(|',
  ])('gives nothing for %s', (draft) => {
    expect(hint(draft)).toBeNull();
  });

  test('writes a repeated group out to the active argument', () => {
    const sum = formulaHint(...at('=SUM(1,2,3,|'))!;
    expect(sum.args).toEqual(['argument-1', '[argument-2]', '[argument-3]', '[argument-4]', '…']);
    expect(sum.args[sum.active]).toBe('[argument-4]');
    const sumifs = formulaHint(...at('=SUMIFS(A:A,B:B,1,C:C,2,D:D|'))!;
    expect(sumifs.args[sumifs.active]).toBe('[cell-range-3]');
    expect(sumifs.args.slice(-3)).toEqual(['[cell-range-3]', '[selection-criteria-3]', '…']);
  });

  test('puts an extra argument past the parameters', () => {
    const found = formulaHint(...at('=ROUND(1,2,|'))!;
    expect(found.active).toBe(2);
    expect(found.args[found.active]).toBeUndefined();
  });
});

describe('bounds', () => {
  test('refuses a draft past the length cap', () => {
    const long = `=SUM(${' '.repeat(MAX_FORMULA_LENGTH)}`;
    expect(formulaHint(long, 5)).toBeNull();
    expect(formulaSuggestions(`=su+${'1'.repeat(MAX_FORMULA_LENGTH)}`, 3, 3)).toEqual([]);
    // A choice that would pass the cap is not offered.
    const full = `=su${'+1'.repeat((MAX_FORMULA_LENGTH - 2) / 2)}`;
    expect(full.length - 1).toBe(MAX_FORMULA_LENGTH);
    expect(formulaSuggestions(full, 3, 3)).toEqual([]);
    // A complete call is no list by itself, when the cap leaves out each longer name.
    const call = `=SUM(${'1'.repeat(MAX_FORMULA_LENGTH - 5)})`;
    expect(call.length - 1).toBe(MAX_FORMULA_LENGTH);
    expect(formulaSuggestions(call, 4, 4)).toEqual([]);
  });

  test('refuses a draft past the depth cap', () => {
    const nested = (depth: number) => `=${'SUM('.repeat(depth)}|`;
    expect(hint(nested(MAX_FORMULA_DEPTH))).toBe('SUM:0');
    expect(hint(nested(MAX_FORMULA_DEPTH + 1))).toBeNull();
  });

  test('caps the parameters that a hint writes out', () => {
    const found = formulaHint(...at(`=SUM(${','.repeat(4000)}|`))!;
    expect(found.active).toBe(4000);
    expect(found.args).toHaveLength(256);
  });

  test('reads every caret of hostile text without a throw', () => {
    for (const text of [
      '=((({{{',
      `="'[#(`,
      "=['",
      '=#',
      '=#DIV/',
      "='''",
      '=su\u0000(',
      '=)(',
      '=!(',
      '=%(',
    ]) {
      for (let caret = 0; caret <= text.length; caret += 1) {
        expect(() => formulaHint(text, caret)).not.toThrow();
        expect(() => formulaSuggestions(text, caret, caret)).not.toThrow();
      }
    }
  });
});
