/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// COMPLEX (18.17.7.45), the IM functions (18.17.7.149 to 18.17.7.165) and the extension
// names IMCOSH to IMTAN, through the connected function table.
//
// The texts with fractions are the stated examples, or the values of the formulas of the
// subclauses rounded to 15 significant digits, so they compare exactly. The values of the
// extension names come from the complex functions of an independent standard library, compared
// part by part within 1e-14 of |z|: these identities use a few elementary functions each, with
// errors of a few units in the last place, so the bound has a wide margin.
import { describe, expect, test } from 'bun:test';
import { coefficientText, parseComplex } from '../complex-text';
import { expectClose, lexical, numberOf, run, SHARED, value } from './engineering-eval';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';

describe('the default mode: integer coefficients only', () => {
  test.each([
    // The suffix, a unit coefficient and a zero coefficient (18.17.7.45).
    ['COMPLEX(3,4)', '"3+4i"'],
    ['COMPLEX(3,4,"j")', '"3+4j"'],
    ['COMPLEX(3,4,)', '"3+4i"'],
    ['COMPLEX(0,1)', '"i"'],
    ['COMPLEX(0,-1)', '"-i"'],
    ['COMPLEX(3,0)', '"3"'],
    ['COMPLEX(0,0)', '"0"'],
    ['COMPLEX(Z1,4)', '"4i"'],
    ['COMPLEX(3,Z2)', '"3+i"'],
    ['COMPLEX(Y1:Y3,4)', '"2+4i"'],
    ['IMSUM("1+i","1-i")', '"2"'],
    ['IMSUM("3+4i","5-3i")', '"8+i"'],
    ['IMSUM("i","i","i")', '"3i"'],
    ['IMSUM(Y1:Y3,"1-i")', '"7-i"'],
    ['IMSUM("1+i","1+j")', '"2+2i"'],
    ['IMPRODUCT("1+i","1-i")', '"2"'],
    ['IMPRODUCT("i","i")', '"-1"'],
    ['IMPRODUCT(Y1:Y3,"1-i")', '"6-6i"'],
    ['IMPRODUCT("13+4i")', '"13+4i"'],
    ['IMPRODUCT("1+i","1+j")', '"2i"'],
    ['IMSUB("13+4i","5+3i")', '"8+i"'],
    ['IMSUB("1","1")', '"0"'],
    ['IMDIV("-2+4i","1+i")', '"1+3i"'],
    ['IMDIV("1+i","1+j")', '"1"'],
    ['IMCONJUGATE("3+4i")', '"3-4i"'],
    ['IMCONJUGATE("-1-4j")', '"-1+4j"'],
    ['IMCONJUGATE("i")', '"-i"'],
    ['IMCONJUGATE("3")', '"3"'],
    ['IMABS("3+4i")', '5'],
    ['IMABS("i")', '1'],
    ['IMABS(5)', '5'],
    ['IMAGINARY("3+4i")', '4'],
    ['IMAGINARY("-i")', '-1'],
    ['IMAGINARY(5)', '0'],
    ['IMREAL("3+4i")', '3'],
    ['IMREAL("i")', '0'],
    ['IMARGUMENT("-1")', String(Math.PI)],
    ['IMSQRT("-4")', '"2i"'],
    ['IMSQRT("4")', '"2"'],
    ['IMSQRT("0")', '"0"'],
    ['IMLN("1")', '"0"'],
    ['IMLOG10("100")', '"2"'],
    ['IMLOG2("8")', '"3"'],
    ['IMEXP("0")', '"1"'],
    ['IMCOS("0")', '"1"'],
    ['IMSIN("0")', '"0"'],
    ['IMPOWER("2",3)', '"8"'],
    ['IMPOWER("2+i",Z1)', '"1"'],
    ['IMPOWER("4",0.5)', '"2"'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula, { cells: SHARED })).toBe(expected);
  });

  test.each([
    // A coefficient with a fraction is not written or read in the default mode.
    'COMPLEX(-3.5,19.6)',
    'IMREAL("-2.5-34.6j")',
    'IMABS("1.5")',
    'IMCOS("1+i")',
    // The polar formula of IMPOWER leaves a rounding residue: 3.0000000000000004.
    'IMPOWER("2+i",2)',
    // An exponent form is not an integer form.
    'IMREAL("1E2")',
    // The text of a logical value depends on the locale.
    'IMABS(Z2)',
    'IMSUM(Z2,"1-i")',
    'COMPLEX(3,4,Z2)',
  ])('%s is text-conversion', (formula) => {
    expect(value(formula, { cells: SHARED })).toBe('text-conversion');
  });
});

describe('the decimal mode: the formulas and the stated examples', () => {
  test.each([
    ['COMPLEX(-3.5,19.6)', '-3.5+19.6i'],
    ['COMPLEX(3.5,-19.6,"j")', '3.5-19.6j'],
    ['COMPLEX(3.5,0)', '3.5'],
    ['COMPLEX(0,2.4)', '2.4i'],
    ['IMCONJUGATE("2.3+4.5i")', '2.3-4.5i'],
    ['IMCOS("1+i")', '0.833730025131149-0.988897705762865i'],
    ['IMCOS("2.3+4.5i")', '-29.9918288739746-33.5589799796873i'],
    ['IMCOS("-1-4j")', '14.7547011704838-22.963673499193j'],
    ['IMCOS("i")', '1.54308063481524'],
    ['IMSIN("1+i")', '1.29845758141598+0.634963914784736i'],
    ['IMSIN("2.3+4.5i")', '33.567264016308-29.9844272159606i'],
    ['IMSIN("-1-4j")', '-22.9790855778861-14.7448051885587j'],
    ['IMSIN("i")', '1.1752011936438i'],
    ['IMEXP("1+i")', '1.46869393991589+2.28735528717884i'],
    ['IMEXP("2.3+4.5i")', '-2.10251576423113-9.75006374866818i'],
    ['IMEXP("-1-4j")', '-0.240462049968584+0.278412079051034j'],
    ['IMEXP("1")', '2.71828182845905'],
    ['IMLN("1+i")', '0.346573590279973+0.785398163397448i'],
    ['IMLN("3+4i")', '1.6094379124341+0.927295218001612i'],
    ['IMLN("-2.5-34.6j")', '3.54645723627033-1.64292531532226j'],
    ['IMLOG10("3+4i")', '0.698970004336019+0.402719196273373i'],
    ['IMLOG10("-2.5-34.6j")', '1.54020680801806-0.713513398623616j'],
    ['IMLOG2("3+4i")', '2.32192809488736+1.33780421245098i'],
    ['IMLOG2("-2.5-34.6j")', '5.11645626749198-2.37024020496635j'],
    ['IMPOWER("2+i",2)', '3+4i'],
    ['IMPOWER("2.3+4.5i",2.5)', '-52.9752689709953+22.138528463954i'],
    ['IMPOWER("-1-4j",-3.56)', '0.00634818926783845+0.00116156377299512j'],
    ['IMPOWER("i",2)', '-1+1.22464679914735e-16i'],
    ['IMSQRT("2.3+4.5i")', '1.91751290835255+1.17339496918073i'],
    ['IMSQRT("-1-4j")', '1.24962106768765-1.60048518044024j'],
    ['IMSQRT("i")', '0.707106781186548+0.707106781186548i'],
    ['IMSQRT(2)', '1.4142135623731'],
    ['IMDIV("13+4i","5+3i")', '2.26470588235294-0.558823529411765i'],
    ['IMDIV("-3-3.5i","5+3i")', '-0.75-0.25i'],
    ['IMPRODUCT("-3-3.5i","5+3i")', '-4.5-26.5i'],
    ['IMPRODUCT("1.3-2j","-3.4+3j","2.3-6j")', '67.834+15.13j'],
    ['IMSUB("-3-3.5i","5+3i")', '-8-6.5i'],
  ])('%s is %s', (formula, expected) => {
    expect(lexical(formula, SHARED)).toBe(JSON.stringify(expected));
  });

  test('the number results', () => {
    const options = { options: { decimalCoefficients: true } };
    expect(numberOf('IMREAL("-2.5-34.6j")', options)).toBe(-2.5);
    expect(numberOf('IMAGINARY("-2.5-34.6j")', options)).toBe(-34.6);
    // The independent library values, exact here: one correctly rounded operation each.
    expect(numberOf('IMABS("-2.5-34.6j")', options)).toBe(34.69020034534249);
    expect(numberOf('IMARGUMENT("-2.5-5j")', options)).toBe(-2.0344439357957027);
    expect(numberOf('IMARGUMENT("13+4i")', options)).toBe(0.2984989315861793);
    expect(numberOf('IMARGUMENT("1+i")', options)).toBe(Math.PI / 4);
  });
});

describe('the text of a complex number', () => {
  const counter = () => new RunCounter(resolveEngineLimits());

  test.each([
    ['3+4i', 3, 4, 'i'],
    ['-2.5-34.6j', -2.5, -34.6, 'j'],
    ['i', 0, 1, 'i'],
    ['-i', 0, -1, 'i'],
    ['+i', 0, 1, 'i'],
    ['3+i', 3, 1, 'i'],
    ['3-j', 3, -1, 'j'],
    ['4i', 0, 4, 'i'],
    ['.5', 0.5, 0, undefined],
    ['5.', 5, 0, undefined],
    ['1.5E1+2e-1i', 15, 0.2, 'i'],
    ['-0', 0, 0, undefined],
    ['+3', 3, 0, undefined],
  ])('"%s" reads as %d and %d', (text, re, im, suffix) => {
    const z = parseComplex(text, 'lexical', counter());
    const expected: Record<string, unknown> = { re, im };
    if (suffix !== undefined) expected['suffix'] = suffix;
    expect(z as unknown).toEqual(expected);
  });

  test.each([
    '',
    '3+4',
    '3 + 4i',
    '4ii',
    '.',
    'i4',
    '3+4k',
    '3+4I',
    '--1',
    '1e',
    'x',
    '3+4i ',
    '1+2i+3i',
  ])('"%s" is ill-formed: #NUM!', (text) => {
    expect(parseComplex(text, 'lexical', counter())).toEqual({ kind: 'error', code: '#NUM!' });
  });

  test('a coefficient past the largest double is #NUM! (18.17.5.4)', () => {
    expect(parseComplex('1E+400', 'lexical', counter())).toEqual({ kind: 'error', code: '#NUM!' });
    expect(parseComplex('1+1E400i', 'lexical', counter())).toEqual({
      kind: 'error',
      code: '#NUM!',
    });
  });

  test('the written forms of a coefficient', () => {
    expect(coefficientText(0.00634818926783845, 'lexical')).toBe('0.00634818926783845');
    expect(coefficientText(1.2246467991473532e-16, 'lexical')).toBe('1.22464679914735e-16');
    expect(coefficientText(0.0001, 'lexical')).toBe('0.0001');
    expect(coefficientText(0.00001, 'lexical')).toBe('1e-05');
    expect(coefficientText(-1e-100, 'lexical')).toBe('-1e-100');
    expect(coefficientText(123456789012345, 'lexical')).toBe('123456789012345');
    // No case fixes the form at 10^15 or more.
    expect(coefficientText(1e15, 'lexical')).toBeUndefined();
    expect(coefficientText(999999999999999.9, 'lexical')).toBeUndefined();
    expect(coefficientText(1e15, 'integer')).toBeUndefined();
    expect(coefficientText(-999999999999999, 'integer')).toBe('-999999999999999');
    expect(coefficientText(0.5, 'integer')).toBeUndefined();
  });

  test('a result with no fixed form is text-conversion', () => {
    expect(lexical('COMPLEX(1E+15,0)')).toBe('text-conversion');
    expect(lexical('COMPLEX(0.00001,0)')).toBe('"1e-05"');
  });
});

describe('the conditions of the subclauses', () => {
  test.each([
    // An ill-formed number (each subclause). An empty text is one.
    'IMABS("3+4k")',
    'IMAGINARY("x")',
    'IMABS("")',
    'IMCONJUGATE(Z4)',
    'IMSUB("3+4i","")',
    'IMSUM("1+i",Z4)',
    // A zero where the subclause states #NUM!.
    'IMDIV("1","0")',
    'IMLN("0")',
    'IMLOG10("0")',
    'IMLOG2("0")',
    'IMPOWER("0",-1)',
    'IMPOWER("0",2)',
    // A result that is not finite (18.17.5.4).
    'IMEXP("1000")',
    'IMCOS("1000i")',
  ])('%s is #NUM!', (formula) => {
    expect(value(formula, { cells: SHARED })).toBe('#NUM!');
  });

  test('IMARGUMENT of zero is not calculated: the subclause gives no angle and no error', () => {
    expect(value('IMARGUMENT("0")')).toBe('function-not-calculated IMARGUMENT');
    expect(value('IMARGUMENT("0+0i")')).toBe('function-not-calculated IMARGUMENT');
  });

  test('COMPLEX takes the suffix "i" or "j" only', () => {
    expect(value('COMPLEX(3,4,"k")')).toBe('#VALUE!');
    expect(value('COMPLEX(3,4,"I")')).toBe('#VALUE!');
    // A blank cell is neither "i" nor "j".
    expect(value('COMPLEX(3,4,Z1)', { cells: SHARED })).toBe('#VALUE!');
    expect(value('COMPLEX("x",4)')).toBe('#VALUE!');
  });

  test('an error argument stops the call', () => {
    expect(value('IMABS(Z5)', { cells: SHARED })).toBe('#N/A');
    expect(value('IMSUM("1+i",Z5)', { cells: SHARED })).toBe('#N/A');
    expect(value('IMPOWER("2+i",Z5)', { cells: SHARED })).toBe('#N/A');
    expect(value('COMPLEX(3,Z5)', { cells: SHARED })).toBe('#N/A');
  });
});

describe('IMSUM and IMPRODUCT over references', () => {
  test('they read the existing cells of a range only', () => {
    const cells = { A1: '1+i', A2: 2, A3: '3i', A900000: 'x' };
    expect(value('IMSUM(A1:A3)', { cells })).toBe('"3+4i"');
    expect(value('IMPRODUCT(A1:A3)', { cells })).toBe('"-6+6i"');
    // The walk stops at the first cell past a blank, so it does not read the text at the end.
    const sparse = run('IMSUM(A1:A1000000)', { cells });
    expect(sparse.value).toBe('function-not-calculated IMSUM');
    expect(sparse.steps).toBeLessThan(40);
  });

  test('a cell that stops ends the read', () => {
    expect(value('IMSUM(A1:A3)', { cells: { A1: '1', A2: 'x', A3: { error: '#DIV/0!' } } })).toBe(
      '#NUM!'
    );
    expect(value('IMSUM(A1:A3)', { cells: { A1: '1', A2: { error: '#DIV/0!' }, A3: 'x' } })).toBe(
      '#DIV/0!'
    );
  });

  test('an array constant is read item by item', () => {
    expect(value('IMSUM({"1+i","2"})')).toBe('"3+i"');
  });

  test('a range of several columns and areas is read in row order', () => {
    const cells = { A1: '1', B1: 'i', A2: '2', B2: '2i', D4: '10' };
    expect(value('IMSUM(A1:B2)', { cells })).toBe('"3+3i"');
    expect(value('IMSUM((A1:B2,D4))', { cells })).toBe('"13+3i"');
    expect(value('IMSUM((A1:B2,D5))', { cells })).toBe('function-not-calculated IMSUM');
  });
});

describe('a blank complex number is not calculated: zero, no value and ill-formed differ', () => {
  const blank = { ...SHARED, A1: '1', A3: '2', B1: '1', C2: '1' };

  test.each([
    'IMABS(Z1)',
    'IMAGINARY(Z1)',
    'IMARGUMENT(Z1)',
    'IMCONJUGATE(Z1)',
    'IMCOS(Z1)',
    'IMDIV(Z1,"1")',
    'IMDIV("1",Z1)',
    'IMEXP(Z1)',
    'IMLN(Z1)',
    'IMLOG10(Z1)',
    'IMLOG2(Z1)',
    'IMPOWER(Z1,2)',
    'IMPRODUCT(Z1,"1-i")',
    'IMPRODUCT("1+i",Z1)',
    'IMREAL(Z1)',
    'IMSIN(Z1)',
    'IMSQRT(Z1)',
    'IMSUB(Z1,"1")',
    'IMSUB("1",Z1)',
    'IMSUM(Z1)',
    'IMSUM(Z1,"1")',
    'IMSUM("1",Z1)',
    'IMTAN(Z1)',
    // A blank between, after or before the cells of a range, and a blank range.
    'IMSUM(A1:A3)',
    'IMPRODUCT(B1:B2)',
    'IMPRODUCT(C1:C2)',
    'IMSUM(D1:D9)',
    // An empty result of another function.
    'IMSUM(IFERROR(Z1,"1"),"1")',
  ])('%s', (formula) => {
    const name = formula.slice(0, formula.indexOf('('));
    expect(value(formula, { cells: blank, options: { extensions: true } })).toBe(
      `function-not-calculated ${name}`
    );
  });

  test('a value that stops the call before the blank decides it', () => {
    expect(value('IMSUM("x",Z1)', { cells: SHARED })).toBe('#NUM!');
    expect(value('IMSUM(Z5,Z1)', { cells: SHARED })).toBe('#N/A');
  });
});

describe('the extension names', () => {
  test('they need the extensions option', () => {
    expect(value('IMTAN("1")')).toBe('function-not-calculated IMTAN');
  });

  const parts = (text: string): [number, number] => {
    const number = '\\d+(?:\\.\\d+)?(?:e-\\d+)?';
    const m = new RegExp(`^"(-?${number})([+-](?:${number})?)[ij]"$`).exec(text);
    if (m) return [Number(m[1]), Number(m[2]!.length === 1 ? `${m[2]}1` : m[2])];
    const r = new RegExp(`^"(-?${number})"$`).exec(text);
    if (r) return [Number(r[1]), 0];
    throw new Error(`not a complex text: ${text}`);
  };

  test.each([
    ['IMTAN("1+i")', 0.2717525853195118, 1.0839233273386946],
    ['IMTAN("-2.5-3j")', 0.0047471663649117984, -0.99858345578407048],
    ['IMTAN("0.5+30i")', 1.473669946993437e-26, 1],
    ['IMCOSH("1+i")', 0.83373002513114913, 0.98889770576286506],
    ['IMSINH("1+i")', 0.63496391478473613, 1.2984575814159773],
    ['IMSEC("1+i")', 0.49833703055518686, 0.59108384172104511],
    ['IMSECH("1+i")', 0.49833703055518686, -0.59108384172104511],
    ['IMCSC("1+i")', 0.62151801717042843, -0.30393100162842646],
    ['IMCSCH("1+i")', 0.30393100162842646, -0.62151801717042843],
    ['IMCOT("1+i")', 0.21762156185440273, -0.86801414289592493],
    ['IMCOT("0.001")', 999.99966666664432, 0],
  ])('%s', (formula, re, im) => {
    const text = run(formula, { options: { extensions: true, decimalCoefficients: true } }).value;
    const [a, b] = parts(text);
    const size = Math.hypot(re, im);
    // 15 significant digits in the text add up to 5e-15 relative to each part.
    expect(Math.abs(a - re)).toBeLessThanOrEqual(1e-14 * size);
    expect(Math.abs(b - im)).toBeLessThanOrEqual(1e-14 * size);
  });

  test('the identities at 0, and their poles', () => {
    const options = { options: { extensions: true } };
    expect(value('IMTAN("0")', options)).toBe('"0"');
    expect(value('IMCOSH("0")', options)).toBe('"1"');
    expect(value('IMSINH("0")', options)).toBe('"0"');
    expect(value('IMSEC("0")', options)).toBe('"1"');
    expect(value('IMSECH("0")', options)).toBe('"1"');
    // A pole has no value, and no subclause gives an error for it.
    for (const name of ['IMCSC', 'IMCOT', 'IMCSCH'])
      expect(value(`${name}("0")`, options)).toBe(`function-not-calculated ${name}`);
    // tan(2 - 400i) is -i to the last digit, where sinh(800) overflows.
    expect(value('IMTAN("2-400i")', options)).toBe('"-i"');
  });
});

describe('work bounds', () => {
  test('each code unit read is a step', () => {
    const short = run('IMABS(A1)', { cells: { A1: '1' } }).steps;
    const long = run('IMABS(A1)', { cells: { A1: `${'0'.repeat(1000)}1` } }).steps;
    expect(long - short).toBe(1000);
  });

  test('a run that passes its step cap stops with no result', () => {
    const cells = { A1: '1'.repeat(500) };
    expect(value('IMABS(A1)', { cells, limits: { maxRunSteps: 100 } })).toBe('limit');
    expect(value('IMSUM(A1:A3,"1")', { cells, limits: { maxRunSteps: 100 } })).toBe('limit');
  });

  test('a number result is the number of the formula', () => {
    expectClose(numberOf('IMABS("3+4i")'), 5, 0);
  });
});
