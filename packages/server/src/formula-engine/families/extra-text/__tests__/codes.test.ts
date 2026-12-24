/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// UNICHAR and UNICODE of the extra text family. The expected values are the readings that the
// family states (`codes.ts`): no subclause of ECMA-376 defines these names. Text is UTF-16 code
// units (design D3), so a code point above U+FFFF is a surrogate pair.
import { describe, expect, test } from 'bun:test';
import { evalX, value } from './extra-eval';

const NOT_UNICHAR = 'function-not-calculated UNICHAR';
const NOT_UNICODE = 'function-not-calculated UNICODE';

describe('UNICHAR', () => {
  test('gives the character of a code point, a pair above U+FFFF', () => {
    expect(value('UNICHAR(65)')).toBe('"A"');
    expect(value('_xlfn.UNICHAR(8364)')).toBe('"€"');
    expect(value('UNICHAR(1)')).toBe(JSON.stringify('\u0001'));
    expect(value('UNICHAR(128512)')).toBe(JSON.stringify('\u{1F600}'));
    expect(value('LEN(UNICHAR(128512))')).toBe('2');
    expect(value('UNICHAR(1114109)')).toBe(JSON.stringify('\u{10FFFD}'));
    expect(value('UNICHAR("66")')).toBe('"B"');
    expect(value('UNICHAR(A1)', { A1: 67 })).toBe('"C"');
  });

  test('a number below 1 or above U+10FFFF is #VALUE!', () => {
    expect(value('UNICHAR(0)')).toBe('#VALUE!');
    expect(value('UNICHAR(-65)')).toBe('#VALUE!');
    expect(value('UNICHAR(1114112)')).toBe('#VALUE!');
    expect(value('UNICHAR(1E+300)')).toBe('#VALUE!');
    expect(value('UNICHAR(Z9)')).toBe('#VALUE!');
  });

  test('a fraction, a surrogate and a noncharacter are not calculated', () => {
    expect(value('UNICHAR(65.5)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(55296)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(57343)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(64976)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(65534)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(65535)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(131071)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR(1114111)')).toBe(NOT_UNICHAR);
    expect(value('UNICHAR({65,66})')).toBe(NOT_UNICHAR);
  });

  test('stops as the number conversion of design D3 does', () => {
    expect(value('UNICHAR(#N/A)')).toBe('#N/A');
    expect(value('UNICHAR("x")')).toBe('#VALUE!');
    expect(value('UNICHAR(TRUE)')).toBe(JSON.stringify('\u0001'));
  });
});

describe('UNICODE', () => {
  test('gives the code point of the first character', () => {
    expect(value('UNICODE("A")')).toBe('65');
    expect(value('_xlfn.UNICODE("€uro")')).toBe('8364');
    expect(value('UNICODE(UNICHAR(128512))')).toBe('128512');
    expect(value(`UNICODE("${'\u{10FFFD}'}")`)).toBe('1114109');
    expect(value('UNICODE(7)')).toBe('55');
    expect(value('UNICODE(A1)', { A1: 'zeta' })).toBe('122');
  });

  test('an empty text is #VALUE!, and a surrogate with no pair is not calculated', () => {
    expect(value('UNICODE("")')).toBe('#VALUE!');
    expect(value('UNICODE(Z9)')).toBe('#VALUE!');
    expect(value('UNICODE(A1)', { A1: '\uD800' })).toBe(NOT_UNICODE);
    expect(value('UNICODE(A1)', { A1: '\uD800x' })).toBe(NOT_UNICODE);
    expect(value('UNICODE(A1)', { A1: '\uDC00' })).toBe(NOT_UNICODE);
    expect(value('UNICODE({"a","b"})')).toBe(NOT_UNICODE);
  });

  test('stops as the text conversion of design D3 does', () => {
    expect(value('UNICODE(#DIV/0!)')).toBe('#DIV/0!');
    expect(value('UNICODE(1.5)')).toBe('text-conversion');
    expect(value('UNICODE(TRUE)')).toBe('text-conversion');
  });

  test('reads at most two code units', () => {
    const cells = { A1: 'x'.padEnd(5000, 'y') };
    const got = evalX('UNICODE(A1)', { cells });
    expect(got.value).toBe('120');
    expect(got.steps).toBeLessThan(10);
  });
});
