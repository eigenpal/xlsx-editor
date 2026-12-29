/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BAHTTEXT (ECMA-376 Part 1, 18.17.7.22) at one cell over a memory sheet, with the Thai currency
// family as the function table of the evaluator (`EvalContext.functions`).
//
// The sheet S has probe cells: Z1 has no cell, Z2 is TRUE, Z3 is the text "2", Z4 is the text "x",
// Z5 is #N/A, and Y1:Y3 are 1, 2 and 3. The formula cell is S!H2, so a reference to Y1:Y3 meets
// Y2. Each expected text is a literal, written from the rules of `baht-text.ts`, never computed by
// the code under test.
import { describe, expect, test } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { memorySource } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries } from '../index';

const PROBES: Readonly<Record<string, MemoryCell>> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
};

/** The result of formula text at S!H2, with the steps and text units that the run counted. */
function run(text: string, limits?: Partial<EngineLimits>) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const at = { row: 1, col: 7 };
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const result = evaluateTree(read.tree, {
    functions: entries(),
    sheet: 'S',
    ...at,
    counter,
    references,
  });
  return { value: show(result), steps: counter.steps, textUnits: counter.textUnits };
}

/** The value of BAHTTEXT of an argument, as text: a quoted text, an error, or a reason. */
const baht = (arg: string) => run(`BAHTTEXT(${arg})`).value;
const q = (text: string) => JSON.stringify(text);

/** Each case: the argument and the expected text, as a literal. */
function check(cases: readonly (readonly [string, string])[]): void {
  expect(cases.map(([arg]) => [arg, baht(arg)])).toEqual(cases.map(([arg, text]) => [arg, text]));
}

describe('BAHTTEXT', () => {
  test('gives the example of 18.17.7.22', () => {
    expect(baht('1234')).toBe(q('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'));
  });

  test('writes the places of a group, with the tens and units words of Thai', () => {
    check([
      ['0', q('ศูนย์บาทถ้วน')],
      ['1', q('หนึ่งบาทถ้วน')],
      ['2', q('สองบาทถ้วน')],
      ['10', q('สิบบาทถ้วน')],
      ['11', q('สิบเอ็ดบาทถ้วน')],
      ['15', q('สิบห้าบาทถ้วน')],
      ['20', q('ยี่สิบบาทถ้วน')],
      ['21', q('ยี่สิบเอ็ดบาทถ้วน')],
      ['99', q('เก้าสิบเก้าบาทถ้วน')],
      ['100', q('หนึ่งร้อยบาทถ้วน')],
      ['101', q('หนึ่งร้อยเอ็ดบาทถ้วน')],
      ['110', q('หนึ่งร้อยสิบบาทถ้วน')],
      ['1001', q('หนึ่งพันเอ็ดบาทถ้วน')],
      ['12345', q('หนึ่งหมื่นสองพันสามร้อยสี่สิบห้าบาทถ้วน')],
      ['100000', q('หนึ่งแสนบาทถ้วน')],
      ['999999', q('เก้าแสนเก้าหมื่นเก้าพันเก้าร้อยเก้าสิบเก้าบาทถ้วน')],
    ]);
  });

  test('counts millions with the same words, and repeats ล้าน for a million millions', () => {
    check([
      ['1000000', q('หนึ่งล้านบาทถ้วน')],
      ['1000001', q('หนึ่งล้านเอ็ดบาทถ้วน')],
      ['11000000', q('สิบเอ็ดล้านบาทถ้วน')],
      ['21000021', q('ยี่สิบเอ็ดล้านยี่สิบเอ็ดบาทถ้วน')],
      ['101000000', q('หนึ่งร้อยเอ็ดล้านบาทถ้วน')],
      ['1000000000000', q('หนึ่งล้านล้านบาทถ้วน')],
      ['1000000000001', q('หนึ่งล้านล้านเอ็ดบาทถ้วน')],
      ['1000001000000', q('หนึ่งล้านเอ็ดล้านบาทถ้วน')],
      [
        '999999999999999',
        q(
          'เก้าร้อยเก้าสิบเก้าล้าน' +
            'เก้าแสนเก้าหมื่นเก้าพันเก้าร้อยเก้าสิบเก้าล้าน' +
            'เก้าแสนเก้าหมื่นเก้าพันเก้าร้อยเก้าสิบเก้าบาทถ้วน'
        ),
      ],
    ]);
  });

  test('writes satang after the baht, or alone, as their own count', () => {
    check([
      ['0.01', q('หนึ่งสตางค์')],
      ['0.1', q('สิบสตางค์')],
      ['0.11', q('สิบเอ็ดสตางค์')],
      ['0.21', q('ยี่สิบเอ็ดสตางค์')],
      ['0.5', q('ห้าสิบสตางค์')],
      ['0.99', q('เก้าสิบเก้าสตางค์')],
      ['1.01', q('หนึ่งบาทหนึ่งสตางค์')],
      ['12.34', q('สิบสองบาทสามสิบสี่สตางค์')],
      ['1000000.5', q('หนึ่งล้านบาทห้าสิบสตางค์')],
    ]);
  });

  test('rounds satang half away from zero on the decimal form at 15 significant digits', () => {
    check([
      ['1.004', q('หนึ่งบาทถ้วน')],
      // 1.005 is just below 1.005 as a double; its decimal form is 1.005.
      ['1.005', q('หนึ่งบาทหนึ่งสตางค์')],
      ['0.004', q('ศูนย์บาทถ้วน')],
      ['0.005', q('หนึ่งสตางค์')],
      // A carry reaches the baht, and a million.
      ['0.995', q('หนึ่งบาทถ้วน')],
      ['999999.995', q('หนึ่งล้านบาทถ้วน')],
      ['0.1+0.2', q('สามสิบสตางค์')],
      ['1E-300', q('ศูนย์บาทถ้วน')],
    ]);
  });

  test('starts a negative amount with ลบ, and gives no sign to an amount that rounds to 0', () => {
    check([
      ['-1234', q('ลบหนึ่งพันสองร้อยสามสิบสี่บาทถ้วน')],
      ['-0.5', q('ลบห้าสิบสตางค์')],
      ['-12.345', q('ลบสิบสองบาทสามสิบห้าสตางค์')],
      ['-1000001', q('ลบหนึ่งล้านเอ็ดบาทถ้วน')],
      ['-0.004', q('ศูนย์บาทถ้วน')],
      ['-0', q('ศูนย์บาทถ้วน')],
    ]);
  });

  test('keeps the satang of the decimal form up to 10^15 baht, and refuses 10^15 or more', () => {
    check([
      // The decimal form at 15 significant digits is 12345678901234.6.
      [
        '12345678901234.56',
        q(
          'สิบสองล้านสามแสนสี่หมื่นห้าพันหกร้อยเจ็ดสิบแปดล้านเก้าแสนหนึ่งพันสองร้อยสามสิบสี่บาทหกสิบสตางค์'
        ),
      ],
      // The decimal form is 999999999999999: no satang.
      [
        '999999999999999.4',
        q(
          'เก้าร้อยเก้าสิบเก้าล้าน' +
            'เก้าแสนเก้าหมื่นเก้าพันเก้าร้อยเก้าสิบเก้าล้าน' +
            'เก้าแสนเก้าหมื่นเก้าพันเก้าร้อยเก้าสิบเก้าบาทถ้วน'
        ),
      ],
      // The decimal form is 1E+15.
      ['999999999999999.6', 'function-not-calculated BAHTTEXT'],
      ['1E15', 'function-not-calculated BAHTTEXT'],
      ['-1E15', 'function-not-calculated BAHTTEXT'],
      ['1E308', 'function-not-calculated BAHTTEXT'],
    ]);
  });

  test('converts its argument as a number, and stops at an error', () => {
    check([
      ['TRUE', q('หนึ่งบาทถ้วน')],
      ['FALSE', q('ศูนย์บาทถ้วน')],
      ['"-12"', q('ลบสิบสองบาทถ้วน')],
      // Only signed digits read the same in each locale (design D3).
      ['"12.5"', 'text-conversion'],
      ['Z1', q('ศูนย์บาทถ้วน')],
      ['Z2', q('หนึ่งบาทถ้วน')],
      ['Z3', q('สองบาทถ้วน')],
      ['Y1:Y3', q('สองบาทถ้วน')],
      ['"x"', '#VALUE!'],
      ['Z4', '#VALUE!'],
      ['Z5', '#N/A'],
      ['1/0', '#DIV/0!'],
    ]);
    expect(run('bahttext(21)').value).toBe(q('ยี่สิบเอ็ดบาทถ้วน'));
    expect(run('BAHTTEXT()').value).toStartWith('function-not-calculated');
    expect(run('BAHTTEXT(1,2)').value).toStartWith('function-not-calculated');
  });

  test('counts one step for each code unit that it writes, before the result exists', () => {
    const zero = run('BAHTTEXT(0)');
    const example = run('BAHTTEXT(1234)');
    // ศูนย์บาทถ้วน has 12 code units, and the example 31: the other steps of the two runs are equal.
    expect(example.steps - zero.steps).toBe(31 - 12);
    expect(example.textUnits).toBe(31);
    expect(run('BAHTTEXT(1234)', { maxRunSteps: example.steps }).value).toBe(
      q('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน')
    );
    // A cap stops the run with no partial text.
    expect(run('BAHTTEXT(1234)', { maxRunSteps: example.steps - 1 })).toMatchObject({
      value: 'limit',
      textUnits: 0,
    });
    expect(run('BAHTTEXT(1234)', { maxTextCodeUnits: 30 })).toMatchObject({
      value: 'limit',
      textUnits: 0,
    });
    // A refused amount writes no text.
    expect(run('BAHTTEXT(1E15)').textUnits).toBe(0);
  });
});
