/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The parser of design D2 (workbook-formulas task 2.2): cell references (ECMA-376 Part 1,
// 18.17.2.3), the reference operators of 18.17.2.2, array constants (18.17.2.1), function calls
// and their prefixes (18.17.2.4), and names (18.17.2.5).
import { describe, expect, test } from 'bun:test';
import { calculatedCell, calculatedRecord } from '../../../../../scripts/fixtures/calculated.ts';
import { ParseBudget, UNITS_PER_TOKEN, parseFormulaText, type FormulaNode } from '../parser';
import { checkStructure, shape, tree } from './tree-shape';

const root = (text: string): FormulaNode => {
  const t = tree(text);
  return t.nodes[t.root]!;
};

describe('references (18.17.2.3)', () => {
  const cases: [string, string][] = [
    ['A1', 'A1'],
    ['$A$1+b7', '($A$1+B7)'],
    ['SUM(A1:B2)', 'SUM(A1:B2)'],
    ['SUM(A:A)', 'SUM(A:A)'],
    ['SUM($1:3)', 'SUM($1:3)'],
    ['Sheet1!A1+1', '(Sheet1!A1+1)'],
    ["'Other Sheet'!A1*2", "('Other Sheet'!A1*2)"],
    ['NoSheet!A1+1', '(NoSheet!A1+1)'],
    ['Sheet1:Sheet3!A1', 'Sheet1:Sheet3!A1'],
    ['[1]Sheet1!A1', '[1]Sheet1!A1'],
    ['Sheet1!#REF!+1', '(Sheet1!#REF!+1)'],
    ['-A1:A3', '(-A1:A3)'],
    ['A1:A3+1', '(A1:A3+1)'],
  ];
  test.each(cases)('%s reads as %s', (text, expected) => {
    expect(shape(tree(text))).toBe(expected);
    checkStructure(text);
  });

  test('a reference keeps its bounds and its sheet prefix', () => {
    expect(root("'My sheet'!$B$2:C3")).toEqual({
      kind: 'reference',
      shape: 'range',
      from: { col: { index: 1, absolute: true }, row: { index: 1, absolute: true } },
      to: { col: { index: 2, absolute: false }, row: { index: 2, absolute: false } },
      sheet: { raw: "'My sheet'!", sheets: ['My sheet'] },
      start: 0,
    });
    expect(root('[1]S!A1')).toMatchObject({ sheet: { raw: '[1]S!', sheets: ['S'], book: '1' } });
    expect(root('Sheet1!#REF!')).toEqual({
      kind: 'error',
      code: '#REF!',
      sheet: { raw: 'Sheet1!', sheets: ['Sheet1'] },
      start: 0,
    });
  });

  test('a range of the whole grid costs the work of any other reference', () => {
    // The work check of the syntax step: no range is reserved or listed while parsing.
    const work = (text: string) => {
      const read = parseFormulaText(text);
      if (!read.ok) throw new Error(text);
      return read.work;
    };
    // Every count of the parse, without the length of the text.
    const parse = (text: string) => {
      const { codeUnits: _c, validated: _v, scanned: _s, ...rest } = work(text);
      return rest;
    };
    const small = parse('SUM(A1:B2)');
    expect(small).toEqual({
      tokens: 4,
      grammarTokens: 4,
      parseTokens: 4,
      nodes: 2,
      arrayItems: 0,
      callArgs: 1,
      maxOperators: 1,
      maxOperands: 1,
      maxNesting: 1,
      reserved: 7,
      budget: 16,
      refused: 0,
    });
    expect(parse('SUM(A1:XFD1048576)')).toEqual(small);
    expect(parse('SUM(A:XFD)')).toEqual(small);
    expect(parse('SUM(1:1048576)')).toEqual(small);
  });

  test('the budget of a parse refuses a reservation of the cells of a range before it allocates', () => {
    // Negative control: a parse that reserved the cells of `A1:XFD1048576` asks for
    // 16,384 x 1,048,576 units. The budget of that parse refuses it and reserves nothing, so
    // no allocation follows. The shipped parser never asks; the work record above shows it.
    const read = parseFormulaText('SUM(A1:XFD1048576)');
    if (!read.ok) throw new Error('parse');
    const budget = new ParseBudget(read.work.budget);
    expect(budget.limit).toBe(UNITS_PER_TOKEN * 4);
    expect(budget.reserve(16384 * 1048576)).toBe(false);
    expect([budget.reserved, budget.refused]).toEqual([0, 16384 * 1048576]);
    // A size that is not a whole number of units is refused too, and the limit is exact.
    expect(budget.reserve(1.5)).toBe(false);
    expect(budget.reserve(-1)).toBe(false);
    expect(budget.reserve(Number.MAX_SAFE_INTEGER + 1)).toBe(false);
    expect(budget.reserve(read.work.reserved)).toBe(true);
    expect(budget.reserve(read.work.budget - read.work.reserved)).toBe(true);
    expect(budget.reserve(1)).toBe(false);
    expect(budget.reserved).toBe(read.work.budget);
  });
});

describe('names (18.17.2.5)', () => {
  test('a name, with and without a sheet prefix', () => {
    expect(shape(tree('Rate*2'))).toBe('(Rate*2)');
    expect(tree('NameLocal!Rate*7').nodes[0]).toEqual({
      kind: 'name',
      name: 'Rate',
      sheet: { raw: 'NameLocal!', sheets: ['NameLocal'] },
      start: 0,
    });
    expect(root('Total')).toEqual({ kind: 'name', name: 'Total', start: 0 });
    expect(shape(tree('SUM(Amounts)'))).toBe('SUM(Amounts)');
  });

  test('a structured reference stays as written', () => {
    expect(root('Table1[Col]')).toEqual({ kind: 'structured', text: 'Table1[Col]', start: 0 });
    expect(shape(tree('SUM(T[[#Headers],[A]])'))).toBe('SUM(T[[#Headers],[A]])');
  });
});

describe('reference operators (18.17.2.2)', () => {
  const cases: [string, string][] = [
    // Union binds tighter than intersection (18.17.2.2 and design D2).
    ['SUM((A1:A3,B1:B3 B2:C2))', 'SUM(((A1:A3,B1:B3) B2:C2))'],
    ['SUM((A1 B1,C1))', 'SUM((A1 (B1,C1)))'],
    ['SUM((A1,B1 C1,D1))', 'SUM(((A1,B1) (C1,D1)))'],
    ['SUM((A1,B1,C1))', 'SUM(((A1,B1),C1))'],
    ['SUM((A1,A1))', 'SUM((A1,A1))'],
    ['ABS((A1:A2,B1))', 'ABS((A1:A2,B1))'],
    // The examples of 18.17.2.2.
    ['SUM((B5:B15,D5:D15))', 'SUM((B5:B15,D5:D15))'],
    ['((B1:C1) (C1:D1))', '(B1:C1 C1:D1)'],
    ['((B1:D1) (B1,D1))', '(B1:D1 (B1,D1))'],
    ['SUM(A1:B3 B2:C2)', 'SUM((A1:B3 B2:C2))'],
    ['SUM(B1 C1)', 'SUM((B1 C1))'],
    ['-A1 B1', '(-(A1 B1))'],
    ['A1:B2 B1:C3+1', '((A1:B2 B1:C3)+1)'],
    ['A1 B1%', '((A1 B1)%)'],
    ['Rate:B2', '(Rate:B2)'],
    ['A1:INDEX(B1:B3,2)', '(A1:INDEX(B1:B3,2))'],
    ['Rate:B2 C1', '((Rate:B2) C1)'],
    ['(A1,B1)+1', '((A1,B1)+1)'],
    // No space may follow a function name (18.17.2.4): `SUM (A1)` is a name and a group.
    ['SUM (A1)', '(SUM A1)'],
  ];
  test.each(cases)('%s reads as %s', (text, expected) => {
    expect(shape(tree(text))).toBe(expected);
    checkStructure(text);
  });

  test('UnionIntersection!E5 gives 16 by the D2 order; the record holds 23', () => {
    // Evaluate the tree of the fixture formula over its inputs (calc-catalog.ts): each reference
    // is a list of areas, a union joins two lists, and an intersection keeps the common cells of
    // each pair of areas (18.17.2.2).
    type Area = { top: number; left: number; bottom: number; right: number };
    const inputs = new Map([
      ['0,0', 1],
      ['1,0', 2],
      ['2,0', 4],
      ['0,1', 8],
      ['1,1', 16],
      ['2,1', 32],
      ['1,2', 64],
    ]);
    const t = tree('SUM((A1:A3,B1:B3 B2:C2))');
    const areas: Area[][] = [];
    t.nodes.forEach((node, i) => {
      if (node.kind === 'reference') {
        const to = node.to ?? node.from;
        areas[i] = [
          {
            top: node.from.row!.index,
            left: node.from.col!.index,
            bottom: to.row!.index,
            right: to.col!.index,
          },
        ];
      } else if (node.kind === 'union') areas[i] = [...areas[node.left]!, ...areas[node.right]!];
      else if (node.kind === 'intersect')
        areas[i] = areas[node.left]!.flatMap((a) =>
          areas[node.right]!.flatMap((b) => {
            const c = {
              top: Math.max(a.top, b.top),
              left: Math.max(a.left, b.left),
              bottom: Math.min(a.bottom, b.bottom),
              right: Math.min(a.right, b.right),
            };
            return c.top <= c.bottom && c.left <= c.right ? [c] : [];
          })
        );
    });
    const call = t.nodes[t.root]!;
    if (call.kind !== 'call') throw new Error('call');
    let sum = 0;
    for (const a of areas[call.args[0]!]!)
      for (let r = a.top; r <= a.bottom; r += 1)
        for (let c = a.left; c <= a.right; c += 1) sum += inputs.get(`${r},${c}`) ?? 0;
    expect(sum).toBe(16);
    // The measured value differs, exactly as the case file pins it.
    const measured = calculatedCell(calculatedRecord(), 'UnionIntersection', 'E5');
    expect(measured).toEqual({ t: 'n', v: '23' });
  });

  test('a space between other operands is no operator', () => {
    expect(parseFormulaText('1 2')).toMatchObject({ ok: false, problem: 'missing-operator' });
    expect(parseFormulaText('A1 2')).toMatchObject({ ok: false, problem: 'missing-operator' });
    expect(parseFormulaText('"a" A1')).toMatchObject({ ok: false, problem: 'missing-operator' });
    expect(parseFormulaText('A1,B1')).toMatchObject({ ok: false, problem: 'misplaced-separator' });
    expect(parseFormulaText('1:2.5')).toMatchObject({ ok: false });
    expect(parseFormulaText('"a":A1')).toMatchObject({ ok: false, problem: 'bad-range' });
  });
});

describe('array constants (18.17.2.1)', () => {
  test('rows and columns, item by item', () => {
    expect(root('{1,2;3,4}')).toEqual({
      kind: 'array',
      rows: 2,
      cols: 2,
      items: [
        { kind: 'number', value: 1 },
        { kind: 'number', value: 2 },
        { kind: 'number', value: 3 },
        { kind: 'number', value: 4 },
      ],
      start: 0,
    });
    expect(shape(tree('SUM(ABS({-1,-2,3}))'))).toBe('SUM(ABS({-1,-2,3}))');
    expect(shape(tree('{1;2;3}'))).toBe('{1;2;3}');
    expect(shape(tree('{1,"a""b",true,#n/a}'))).toBe('{1,"a\\"b",TRUE,#N/A}');
    expect(shape(tree('{ 1 , 2 }'))).toBe('{1,2}');
    expect(shape(tree('{1.5E+3,-.5}'))).toBe('{1500,-0.5}');
    expect(shape(tree('{1E+400}'))).toBe('{#NUM!}');
    expect(shape(tree('{1,2}+1'))).toBe('({1,2}+1)');
  });

  const bad: [string, string, number][] = [
    ['{1,2;3}', 'bad-array', 6],
    ['{1;2,3}', 'bad-array', 6],
    ['{A1}', 'bad-array', 1],
    ['{1+2}', 'bad-array', 2],
    ['{-"a"}', 'bad-array', 2],
    ['{--1}', 'bad-array', 2],
    ['{+1}', 'bad-array', 1],
    ['{SUM(1)}', 'bad-array', 1],
    ['{Rate}', 'bad-array', 1],
    ['{Sheet1!#REF!}', 'bad-array', 1],
    ['{{1}}', 'bad-array', 1],
  ];
  test.each(bad)('%s gives unreadable-formula (%s at %d)', (text, problem, at) => {
    expect(parseFormulaText(text)).toMatchObject({
      ok: false,
      reason: 'unreadable-formula',
      problem,
      at,
    });
  });

  test('an array grows with its items and never reserves a size', () => {
    const items = Array.from({ length: 2000 }, () => '1').join(',');
    const read = parseFormulaText(`{${items}}`);
    expect(read.ok && read.tree.nodes).toHaveLength(1);
    expect(read.ok && read.work).toMatchObject({
      parseTokens: 4001,
      nodes: 1,
      maxOperators: 0,
      maxOperands: 1,
    });
    const node = read.ok ? read.tree.nodes[0]! : undefined;
    expect(node && node.kind === 'array' && [node.rows, node.cols, node.items.length]).toEqual([
      1, 2000, 2000,
    ]);
  });

  test('an array records its items, and its reservations, before a refusal', () => {
    const read = parseFormulaText('{1,2;3}');
    expect(read).toMatchObject({ ok: false, problem: 'bad-array' });
    // The three items were reserved and stored before the short row refused the array.
    expect(read.work).toMatchObject({ parseTokens: 7, arrayItems: 3, reserved: 3, nodes: 0 });
  });

  test('a negative number item keeps its overflow as #NUM! (18.17.5.4)', () => {
    expect(root('{-1e309}')).toMatchObject({
      kind: 'array',
      items: [{ kind: 'error', code: '#NUM!' }],
    });
    expect(root('{1e309}')).toMatchObject({
      kind: 'array',
      items: [{ kind: 'error', code: '#NUM!' }],
    });
    expect(root('{-2,3}')).toMatchObject({
      items: [
        { kind: 'number', value: -2 },
        { kind: 'number', value: 3 },
      ],
    });
    // The prefix-operator of the array grammar is `-` only, and it applies to a number only.
    expect(parseFormulaText('{+3}')).toMatchObject({ ok: false, problem: 'bad-array' });
    expect(parseFormulaText('{-"a"}')).toMatchObject({ ok: false, problem: 'bad-array' });
  });
});

describe('function calls (18.17.2.4)', () => {
  const cases: [string, string][] = [
    ['SUM(1,2,3)', 'SUM(1,2,3)'],
    ['sum(1)', 'SUM(1)'],
    ['NOW()', 'NOW()'],
    ['IF(A1,,1)', 'IF(A1,,1)'],
    ['F(1,)', 'F(1,)'],
    ['F(,1)', 'F(,1)'],
    ['F(,)', 'F(,)'],
    ['SUM(1,MAX(2,3))', 'SUM(1,MAX(2,3))'],
    ['SUM((A1,B1),C1)', 'SUM((A1,B1),C1)'],
    ['IF(A1>0,"pos","neg")', 'IF((A1>0),"pos","neg")'],
    ['SUM(IF(TRUE,A1:A3))', 'SUM(IF(TRUE,A1:A3))'],
    ['-SUM(1)^2', '((-SUM(1))^2)'],
    ['SUM(1)%', '(SUM(1)%)'],
    ['IF(TRUE,1,INDIRECT("A1"))', 'IF(TRUE,1,INDIRECT("A1"))'],
  ];
  test.each(cases)('%s reads as %s', (text, expected) => {
    expect(shape(tree(text))).toBe(expected);
    checkStructure(text);
  });

  test('an empty argument is null, and no argument is an empty list', () => {
    expect(root('IF(A1,,1)')).toMatchObject({ kind: 'call', args: [0, null, 1], omitted: 1 });
    expect(root('NOW()')).toEqual({
      kind: 'call',
      name: 'NOW',
      written: 'NOW',
      args: [],
      omitted: -1,
      start: 0,
    });
    expect(root('F(,)')).toMatchObject({ args: [null, null], omitted: 0 });
  });

  test('the first empty argument is recorded as the parser reads it', () => {
    expect(root('F(1,2)')).toMatchObject({ omitted: -1 });
    expect(root('F(1,2,)')).toMatchObject({ args: [0, 1, null], omitted: 2 });
    expect(root('F(1,,2,)')).toMatchObject({ omitted: 1 });
    // A call inside an empty-argument call has its own record.
    expect(root('F(,G(1))')).toMatchObject({ omitted: 0 });
    const read = parseFormulaText('F(,G(1))');
    if (!read.ok) throw new Error('parse');
    const inner = read.tree.nodes.find((n) => n.kind === 'call' && n.name === 'G');
    expect(inner).toMatchObject({ omitted: -1 });
  });

  test('the prefixes of a function name (design D2)', () => {
    expect(root('_xlfn.CONCAT(1)')).toMatchObject({ name: 'CONCAT', written: '_xlfn.CONCAT' });
    expect(root('_XLFN.SUM(1)')).toMatchObject({ name: 'SUM', written: '_XLFN.SUM' });
    expect(root('ECMA.CEILING(1,1)')).toMatchObject({ name: 'ECMA.CEILING' });
    expect(root('iso.ceiling(1)')).toMatchObject({ name: 'ISO.CEILING', written: 'iso.ceiling' });
    expect(root('_xlfn._xlws.SORT(A1:A3)')).toMatchObject({ name: '_XLWS.SORT' });
  });

  test('a function name folds in ASCII only, so a name outside ASCII calls no built-in', () => {
    // U+017F and U+0131 upper-case to the ASCII letters S and I outside ASCII; the lookup name
    // keeps them, so it never equals SUM or IF.
    expect(root('\u017Fum(1)')).toMatchObject({ kind: 'call', name: '\u017FUM' });
    expect(root('_xlfn.\u017Fum(1)')).toMatchObject({ kind: 'call', name: '\u017FUM' });
    expect(root('\u0131f(1,2,3)')).toMatchObject({ kind: 'call', name: '\u0131F' });
    expect(root('sum(1)')).toMatchObject({ kind: 'call', name: 'SUM' });
  });

  test('a `_xlfn.` prefix with no name is no call', () => {
    expect(parseFormulaText('_xlfn.()')).toMatchObject({ ok: false, problem: 'bad-name', at: 0 });
    expect(parseFormulaText('1+_XLFN.(2)')).toMatchObject({
      ok: false,
      problem: 'bad-name',
      at: 2,
    });
  });

  test('calls nested to the depth cap of the tokenizer', () => {
    const text = `${'ABS('.repeat(64)}1${')'.repeat(64)}`;
    const read = parseFormulaText(text);
    expect(read.ok && read.work).toMatchObject({
      parseTokens: 193,
      nodes: 65,
      maxOperators: 64,
      maxOperands: 1,
    });
    expect(parseFormulaText(`ABS(${text})`)).toMatchObject({ ok: false, problem: 'too-deep' });
  });

  test('a call with many arguments', () => {
    const text = `SUM(${Array.from({ length: 2046 }, () => 'A1').join(',')})`;
    const read = parseFormulaText(text);
    expect(read.ok && read.tree.nodes).toHaveLength(2047);
    const node = read.ok ? read.tree.nodes[2046]! : undefined;
    expect(node?.kind === 'call' && node.args.length).toBe(2046);
  });

  test('unreadable calls', () => {
    expect(parseFormulaText('SUM(1')).toMatchObject({ ok: false, problem: 'unbalanced' });
    expect(parseFormulaText('SUM(1))')).toMatchObject({ ok: false, problem: 'unbalanced' });
    expect(parseFormulaText('SUM(1 2)')).toMatchObject({ ok: false, problem: 'missing-operator' });
    expect(parseFormulaText('SUM(1+)')).toMatchObject({ ok: false, problem: 'missing-operand' });
  });
});

describe('the formulas of the calculation fixture', () => {
  test('each formula of the measured record parses, and keeps the tree rules', async () => {
    const { calcFormulaCells } = await import('../../../../../scripts/fixtures/calc-catalog.ts');
    for (const { sheet, ref, formula } of calcFormulaCells()) {
      const read = parseFormulaText(formula);
      expect({ cell: `${sheet}!${ref}`, ok: read.ok }).toEqual({
        cell: `${sheet}!${ref}`,
        ok: true,
      });
      checkStructure(formula);
    }
  });
});

describe('grouping parentheses and the precedence', () => {
  // Each formula, the same formula with the grouping that the precedence implies, and the
  // formula with the other grouping. The first two give one tree; the third gives another.
  const cases: [string, string, string][] = [
    ['-2^2', '(-2)^2', '-(2^2)'],
    ['2^3^2', '(2^3)^2', '2^(3^2)'],
    ['1+2*3', '1+(2*3)', '(1+2)*3'],
    ['1-2-3', '(1-2)-3', '1-(2-3)'],
    ['4^50%', '4^(50%)', '(4^50)%'],
    ['-50%', '(-50)%', '-(50%)'],
    ['"a"&1+2', '"a"&(1+2)', '("a"&1)+2'],
    ['1&2=12', '(1&2)=12', '1&(2=12)'],
    ['SUM((A1:A3,B1:B3 B2:C2))', 'SUM(((A1:A3,B1:B3) B2:C2))', 'SUM((A1:A3,(B1:B3 B2:C2)))'],
    ['SUM((A1 B1,C1))', 'SUM((A1 (B1,C1)))', 'SUM(((A1 B1),C1))'],
    ['-A1 B1', '-(A1 B1)', '(-A1) B1'],
    ['A1 B1:C2', 'A1 (B1:C2)', '(A1 B1):C2'],
  ];
  test.each(cases)('%s is %s, not %s', (plain, grouped, other) => {
    const a = tree(plain);
    const b = tree(grouped);
    expect(shape(b)).toBe(shape(a));
    // A grouping parenthesis makes no node.
    expect(b.nodes.length).toBe(a.nodes.length);
    expect(shape(tree(other))).not.toBe(shape(a));
    for (const text of [plain, grouped, other]) checkStructure(text);
  });

  test('redundant groups make no node', () => {
    expect(tree('((((1))))').nodes).toEqual([{ kind: 'number', value: 1, start: 4 }]);
    expect(shape(tree('SUM((((A1)),((B1))))'))).toBe('SUM((A1,B1))');
  });
});
