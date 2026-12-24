/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The parser of design D2 (workbook-formulas task 2.1): the operators and their precedence of
// ECMA-376 Part 1, 18.17.2.2, the number literals of 18.17.2.1 and 18.17.5.4, the explicit
// stacks, and the refusals.
import { describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { tokenizeFormula, MAX_FORMULA_TOKENS } from '@xlsx-editor.dev/core/store';
import { calculatedCell, calculatedRecord } from '../../../../../scripts/fixtures/calculated.ts';
import { parseFormula, parseFormulaText } from '../parser';
import { checkStructure, shape, tree } from './tree-shape';

test('immediate calls keep their own argument boundaries and original offsets', () => {
  const text = 'LAMBDA(x,LAMBDA(y,x+y)(2))(3)';
  checkStructure(text);
  const calls = tree(text).nodes.filter((node) => node.kind === 'call');
  expect(calls.map((node) => [node.start, node.definition, node.args.length])).toEqual([
    [9, 2, 3],
    [0, 2, 3],
  ]);
  expect(tree('_xlfn.LAMBDA(7)()').nodes.at(-1)).toMatchObject({ definition: 1, args: [0] });
  expect(tree('LAMBDA(x,y,x)(2,)').nodes.at(-1)).toMatchObject({
    definition: 3,
    omitted: 4,
    args: [0, 1, 2, 3, null],
  });
  for (const input of ['LAMBDA(7)()(2)', 'LAMBDA()(3)', 'SUM(1)(2)']) {
    expect(parseFormulaText(input)).toMatchObject({ ok: false, problem: 'missing-operator' });
  }
});

describe('operators and precedence (18.17.2.2)', () => {
  const cases: [string, string][] = [
    ['-2^2', '((-2)^2)'],
    ['2^3^2', '((2^3)^2)'],
    ['1+2*3', '(1+(2*3))'],
    ['(1+2)*3', '((1+2)*3)'],
    ['1-2-3', '((1-2)-3)'],
    ['12/3/2', '((12/3)/2)'],
    ['2*3^2', '(2*(3^2))'],
    ['4^50%', '(4^(50%))'],
    ['-50%', '((-50)%)'],
    ['10%%', '((10%)%)'],
    ['2^-1', '(2^(-1))'],
    ['--1', '(-(-1))'],
    ['+1', '(+1)'],
    ['2*-3^2', '(2*((-3)^2))'],
    ['-(1+2)', '(-(1+2))'],
    ['"a"&1+2', '("a"&(1+2))'],
    ['1+2&3', '((1+2)&3)'],
    ['1&2=12', '((1&2)=12)'],
    ['1<=2>=3', '((1<=2)>=3)'],
    ['1<>2', '(1<>2)'],
    ['1=2<3', '((1=2)<3)'],
    ['1*2/3*4', '(((1*2)/3)*4)'],
    ['((-1+4^2)*3-2)/2', '(((((-1)+(4^2))*3)-2)/2)'],
    [' 1 + 2 ', '(1+2)'],
    ['((1))', '1'],
  ];
  test.each(cases)('%s reads as %s', (text, expected) => {
    expect(shape(tree(text))).toBe(expected);
    checkStructure(text);
  });

  test('the measured record agrees with the precedence on numeric operator cases', () => {
    // Evaluate the numeric trees in index order and compare with the measured `x:v` of the
    // fixture `formula-calc` (design D7): an independent result for each precedence rule.
    const record = calculatedRecord();
    const numeric: [string, string][] = [
      ['A1', '-2^2'],
      ['A2', '2^3^2'],
      ['A3', '1+2*3'],
      ['A4', '(1+2)*3'],
      ['A5', '1-2-3'],
      ['A6', '12/3/2'],
      ['A7', '2*3^2'],
      ['A8', '4^50%'],
      ['A9', '10.5%'],
      ['A13', '((-1+4^2)*3-2)/2'],
      ['A15', '.5+.25'],
      ['A16', '2.5E-3*1E3'],
    ];
    for (const [ref, text] of numeric) {
      const t = tree(text);
      const value: number[] = [];
      t.nodes.forEach((node, i) => {
        if (node.kind === 'number') value[i] = node.value;
        else if (node.kind === 'prefix')
          value[i] = node.op === '-' ? -value[node.operand]! : value[node.operand]!;
        else if (node.kind === 'percent') value[i] = value[node.operand]! / 100;
        else if (node.kind === 'binary') {
          const [l, r] = [value[node.left]!, value[node.right]!];
          value[i] = { '^': l ** r, '*': l * r, '/': l / r, '+': l + r, '-': l - r }[
            node.op as '+'
          ]!;
        } else throw new Error(text);
      });
      const measured = calculatedCell(record, 'Ops', ref);
      expect({ ref, value: value[t.root] }).toEqual({ ref, value: Number(measured.v) });
    }
  });
});

describe('constants (18.17.2.1)', () => {
  test('number literals read as the nearest double', () => {
    const value = (text: string) => tree(text).nodes[0];
    expect(value('.5')).toEqual({ kind: 'number', value: 0.5, start: 0 });
    expect(value('5.')).toEqual({ kind: 'number', value: 5, start: 0 });
    expect(value('2.5E-3')).toEqual({ kind: 'number', value: 0.0025, start: 0 });
    expect(value('1e+308')).toEqual({ kind: 'number', value: 1e308, start: 0 });
    expect(value('123456789012345678')).toEqual({
      kind: 'number',
      value: 123456789012345680,
      start: 0,
    });
    // The tie goes to the even double, as the measured record holds (Doubles!A4).
    expect(value('4503599627370497.5')).toEqual({
      kind: 'number',
      value: 4503599627370498,
      start: 0,
    });
    expect(Number(calculatedCell(calculatedRecord(), 'Doubles', 'A4').v)).toBe(4503599627370498);
  });

  test('a literal past the largest double is #NUM! (18.17.5.4)', () => {
    expect(tree('1E+309').nodes).toEqual([{ kind: 'error', code: '#NUM!', start: 0 }]);
    expect(tree('1E+308*10').nodes[1]).toEqual({ kind: 'number', value: 10, start: 7 });
  });

  test('a literal that rounds down to the largest double is still #NUM! (18.17.5.4, step 4)', () => {
    // 1.7976931348623158e308 converts to the largest double, but it is above 2^1024 - 2^971.
    expect(Number('1.7976931348623158e308')).toBe(Number.MAX_VALUE);
    expect(tree('1.7976931348623158e308').nodes).toEqual([
      { kind: 'error', code: '#NUM!', start: 0 },
    ]);
    // The neighbour below the bound stays a number.
    expect(tree('1.7976931348623157e308').nodes).toEqual([
      { kind: 'number', value: Number.MAX_VALUE, start: 0 },
    ]);
    // The bound is the largest double itself: it is no larger than itself, one more is.
    const bound = 2n ** 1024n - 2n ** 971n;
    expect(tree(bound.toString()).nodes[0]).toMatchObject({ value: Number.MAX_VALUE });
    expect(tree(`${bound}.000001`).nodes[0]).toMatchObject({ code: '#NUM!' });
    expect(tree((bound + 1n).toString()).nodes[0]).toMatchObject({ code: '#NUM!' });
    expect(tree('17976931348623157e292').nodes[0]).toMatchObject({ value: Number.MAX_VALUE });
    expect(tree('2.5').nodes[0]).toMatchObject({ value: 2.5 });
  });

  test('a logical or error constant compares in ASCII only', () => {
    // U+017F and U+0131 upper-case to S and I outside ASCII; such a constant is unreadable.
    expect(parseFormulaText('FAL\u017FE')).toMatchObject({ ok: false, problem: 'bad-name', at: 0 });
    expect(parseFormulaText('1+#D\u0131V/0!')).toMatchObject({
      ok: false,
      problem: 'bad-error',
      at: 2,
    });
    expect(tree('false').nodes[0]).toEqual({ kind: 'boolean', value: false, start: 0 });
    expect(tree('#div/0!').nodes[0]).toEqual({ kind: 'error', code: '#DIV/0!', start: 0 });
  });

  test('strings, logical values, and errors', () => {
    expect(tree('"ab""cd"').nodes[0]).toEqual({ kind: 'string', text: 'ab"cd', start: 0 });
    expect(tree('""').nodes[0]).toEqual({ kind: 'string', text: '', start: 0 });
    expect(tree('"""abcd"""').nodes[0]).toEqual({ kind: 'string', text: '"abcd"', start: 0 });
    expect(tree('true').nodes[0]).toEqual({ kind: 'boolean', value: true, start: 0 });
    expect(tree('FALSE').nodes[0]).toEqual({ kind: 'boolean', value: false, start: 0 });
    expect(tree('#n/a+#DIV/0!').nodes.slice(0, 2)).toEqual([
      { kind: 'error', code: '#N/A', start: 0 },
      { kind: 'error', code: '#DIV/0!', start: 5 },
    ]);
  });

  test('each node keeps the offset of its token', () => {
    expect(tree('1 + -2').nodes).toEqual([
      { kind: 'number', value: 1, start: 0 },
      { kind: 'number', value: 2, start: 5 },
      { kind: 'prefix', op: '-', operand: 1, start: 4 },
      { kind: 'binary', op: '+', left: 0, right: 2, start: 2 },
    ]);
  });

  test.each([
    ['SUM(A1 B1)', 6],
    ['SUM(A1   B1)', 6],
    ['SUM((A1:A3,B1:B3 B2:C2))', 16],
  ] as const)('the intersection in %s starts at the space token', (formula, start) => {
    const node = tree(formula).nodes.find((entry) => entry.kind === 'intersect');
    expect(node?.start).toBe(start);
    expect(formula[start]).toBe(' ');
  });
});

/**
 * Run `stack-child.ts` in a new process with a call stack of 256 KiB, about 1,100 frames of a
 * small function, so 4,000 nested calls cannot fit.
 */
function smallStack(mode: 'parse' | 'recurse') {
  const run = Bun.spawnSync([process.execPath, join(import.meta.dir, 'stack-child.ts'), mode], {
    env: { ...process.env, BUN_JSC_maxPerThreadStackUsage: '262144' },
  });
  return { exit: run.exitCode, out: run.stdout.toString().trim(), err: run.stderr.toString() };
}

describe('explicit stacks', () => {
  const chain = `${'-'.repeat(4000)}1`;

  test('4,000 unary minus operators parse with no stack overflow', () => {
    const read = parseFormulaText(chain);
    expect(read.ok).toBe(true);
    if (!read.ok) return;
    expect(read.tree.nodes).toHaveLength(4001);
    expect(read.work).toMatchObject({
      tokens: 4001,
      parseTokens: 4001,
      nodes: 4001,
      maxOperators: 4000,
      maxOperands: 1,
    });
    expect(read.tree.nodes[4000]).toMatchObject({ kind: 'prefix', op: '-', operand: 3999 });
  });

  test('the parse needs no stack depth for the chain', () => {
    expect(smallStack('parse')).toMatchObject({ exit: 0, out: 'nodes 4001' });
  });

  test('the small stack refuses a parse that recurses on the chain (negative control)', () => {
    const run = smallStack('recurse');
    expect(run.exit).not.toBe(0);
    expect(run.err).toContain('Maximum call stack size exceeded');
  });

  test('a long chain of left-associative operators keeps two pending operators', () => {
    const text = Array.from({ length: 2048 }, () => '1').join('+');
    const read = parseFormulaText(text);
    expect(read.ok && read.work).toMatchObject({
      parseTokens: 4095,
      nodes: 4095,
      maxOperators: 1,
      maxOperands: 2,
    });
    checkStructure(text);
  });

  test('the token cap of the tokenizer bounds the parse', () => {
    const text = Array.from({ length: MAX_FORMULA_TOKENS / 2 + 1 }, () => '1').join('+');
    expect(parseFormulaText(text)).toMatchObject({ ok: false, problem: 'too-many-tokens' });
    expect(parseFormulaText(`${'('.repeat(65)}1${')'.repeat(65)}`)).toMatchObject({
      ok: false,
      problem: 'too-deep',
    });
    expect(parseFormulaText(`${'('.repeat(64)}1${')'.repeat(64)}`).ok).toBe(true);
  });
});

describe('unreadable formulas', () => {
  const cases: [string, string, number][] = [
    ['1+', 'missing-operand', 1],
    ['*1', 'missing-operand', 0],
    ['1 2', 'missing-operator', 2],
    ['()', 'missing-operand', 1],
    ['(1', 'unbalanced', 2],
    ['1)', 'unbalanced', 1],
    ['1,2', 'misplaced-separator', 1],
    ['%1', 'missing-operand', 0],
    ['"abc', 'unterminated-string', 0],
    ['1..2', 'bad-number', 0],
    ['', 'empty', 0],
  ];
  test.each(cases)('%s gives unreadable-formula (%s)', (text, problem, at) => {
    expect(parseFormulaText(text)).toMatchObject({
      ok: false,
      reason: 'unreadable-formula',
      problem,
      at,
    });
  });

  test('each phase records its work, also for a refused text', () => {
    // The grammar check of core read both tokens of `1+` and refused; the parse read none.
    expect(parseFormulaText('1+').work).toEqual({
      codeUnits: 2,
      validated: 2,
      scanned: 2,
      tokens: 2,
      grammarTokens: 2,
      parseTokens: 0,
      nodes: 0,
      arrayItems: 0,
      callArgs: 0,
      maxOperators: 0,
      maxOperands: 0,
      maxNesting: 0,
      reserved: 0,
      budget: 8,
      refused: 0,
    });
    // The tokenizer refuses a text past its cap before it checks a character.
    const long = parseFormulaText('1'.repeat(9000));
    expect(long).toMatchObject({ ok: false, problem: 'too-long', at: 0 });
    expect(long.work).toMatchObject({ codeUnits: 9000, validated: 0, scanned: 0, tokens: null });
    // It checks each character up to the first that it refuses, and scans none.
    const bad = parseFormulaText('1+\u0001');
    expect(bad).toMatchObject({ ok: false, problem: 'invalid-character', at: 2 });
    expect(bad.work).toMatchObject({ validated: 3, scanned: 0, tokens: null });
    // A scan refusal records the offset that the scan reached.
    const open = parseFormulaText('1+"ab');
    expect(open).toMatchObject({ ok: false, problem: 'unterminated-string', at: 2 });
    expect(open.work).toMatchObject({ validated: 5, scanned: 2, tokens: null, parseTokens: 0 });
  });

  test('the grammar record is the extent that the check read, past its problem offset', () => {
    // The last operand is missing: the check read the space after `+` before it refused at `+`.
    const spaced = parseFormulaText('1+ ');
    expect(spaced).toMatchObject({ ok: false, problem: 'missing-operand', at: 1 });
    expect(spaced.work).toMatchObject({ tokens: 3, grammarTokens: 3, parseTokens: 0 });
    // `:` looks past the spaces at its right operand before it refuses at `:`.
    const range = parseFormulaText('A1:  1');
    expect(range).toMatchObject({ ok: false, problem: 'bad-range', at: 2 });
    expect(range.work).toMatchObject({ tokens: 4, grammarTokens: 4, parseTokens: 0 });
    // A refusal in the middle reads no token after its own.
    const middle = parseFormulaText('*1+2');
    expect(middle).toMatchObject({ ok: false, problem: 'missing-operand', at: 0 });
    expect(middle.work).toMatchObject({ tokens: 4, grammarTokens: 1 });
    const pair = parseFormulaText('1 2+3');
    expect(pair).toMatchObject({ ok: false, problem: 'missing-operator', at: 2 });
    expect(pair.work).toMatchObject({ tokens: 5, grammarTokens: 3 });
  });

  test('each stack entry reserves one unit: a group or a call is two', () => {
    // ((1)): two operators, two frame positions, one node, and its operand entry.
    expect(parseFormulaText('((1))').work).toMatchObject({ reserved: 6, maxNesting: 2 });
    // SUM(1): the call operator, its frame, its argument, and two nodes with their entries.
    expect(parseFormulaText('SUM(1)').work).toMatchObject({ reserved: 7, callArgs: 1, nodes: 2 });
    // The refusal of SUM({1,2;3}) after the call and three items.
    const refused = parseFormulaText('SUM({1,2;3})');
    expect(refused).toMatchObject({ ok: false, problem: 'bad-array' });
    expect(refused.work).toMatchObject({ reserved: 5, arrayItems: 3, nodes: 0 });
  });

  test('the nesting record counts groups, and not prefix operators', () => {
    const groups = parseFormulaText('((1))');
    expect(groups.ok && groups.work).toMatchObject({ maxNesting: 2, maxOperators: 2 });
    const prefixes = parseFormulaText('---1');
    expect(prefixes.ok && prefixes.work).toMatchObject({ maxNesting: 0, maxOperators: 3 });
  });

  test('a grammar refusal reads no token', () => {
    const read = parseFormulaText(`${'1+'.repeat(1000)}`);
    expect(read).toMatchObject({ ok: false, problem: 'missing-operand' });
    // The tokenizer gave 2,000 tokens and the grammar check read them all; the parse read none.
    expect(read.work).toMatchObject({
      codeUnits: 2000,
      scanned: 2000,
      tokens: 2000,
      grammarTokens: 2000,
      parseTokens: 0,
      nodes: 0,
      reserved: 0,
    });
  });

  test('a parse stops at its first unreadable token', () => {
    const tokens = tokenizeFormula('1+{1,2;3}+2+3');
    if (!tokens.ok) throw new Error('tokens');
    const read = parseFormula(tokens.tokens);
    expect(read).toMatchObject({ ok: false, problem: 'bad-array', at: 8 });
    // `1`, `+`, and the array up to its `}`: nothing after it is read. The reservations are
    // two units for the node `1`, one for the operator `+`, and one for each array item.
    expect(read.work).toMatchObject({ parseTokens: 9, arrayItems: 3, nodes: 1, reserved: 6 });
  });
});
