/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The name sets of the engineering entries, and their use as the connected function table.
import { describe, expect, test } from 'bun:test';
import { FUNCTIONS } from '../../../functions';
import { entries } from '../index';
import { value } from './engineering-eval';

/** The engineering names with a subclause of ECMA-376 Part 1, 18.17.7. */
const STANDARD = [
  'BESSELI',
  'BESSELJ',
  'BESSELK',
  'BESSELY',
  'BIN2DEC',
  'BIN2HEX',
  'BIN2OCT',
  'COMPLEX',
  'CONVERT',
  'DEC2BIN',
  'DEC2HEX',
  'DEC2OCT',
  'DELTA',
  'ERF',
  'ERFC',
  'GESTEP',
  'HEX2BIN',
  'HEX2DEC',
  'HEX2OCT',
  'IMABS',
  'IMAGINARY',
  'IMARGUMENT',
  'IMCONJUGATE',
  'IMCOS',
  'IMDIV',
  'IMEXP',
  'IMLN',
  'IMLOG10',
  'IMLOG2',
  'IMPOWER',
  'IMPRODUCT',
  'IMREAL',
  'IMSIN',
  'IMSQRT',
  'IMSUB',
  'IMSUM',
  'OCT2BIN',
  'OCT2DEC',
  'OCT2HEX',
];

/** The engineering extension names, which have no subclause. */
const EXTENSIONS = [
  'BITAND',
  'BITLSHIFT',
  'BITOR',
  'BITRSHIFT',
  'BITXOR',
  'ERF.PRECISE',
  'ERFC.PRECISE',
  'IMCOSH',
  'IMCOT',
  'IMCSC',
  'IMCSCH',
  'IMSEC',
  'IMSECH',
  'IMSINH',
  'IMTAN',
];

describe('entries', () => {
  test('the default set is the standard names only', () => {
    expect([...entries().keys()].sort()).toEqual([...STANDARD].sort());
  });

  test('the extensions option adds the extension names', () => {
    expect([...entries({ extensions: true }).keys()].sort()).toEqual(
      [...STANDARD, ...EXTENSIONS].sort()
    );
  });

  test('no name replaces a function of the built-in table', () => {
    for (const name of entries({ extensions: true }).keys())
      expect(FUNCTIONS.has(name)).toBe(false);
  });

  test('each call reads a fresh state: one map serves many evaluations', () => {
    const functions = entries();
    expect(value('IMSUM("1","2")', { functions })).toBe('"3"');
    expect(value('IMSUM("1","2")', { functions })).toBe('"3"');
    expect(value('BIN2DEC(1)+BIN2DEC(10)', { functions })).toBe('3');
  });

  test('the engineering names compose with the built-in functions', () => {
    expect(value('SUM(BIN2DEC(11),HEX2DEC("A"))')).toBe('13');
    expect(value('IF(DELTA(1,1),COMPLEX(1,1),"no")')).toBe('"1+i"');
    expect(value('LEN(DEC2BIN(-1))')).toBe('10');
    expect(value('IFERROR(BESSELJ(1,-1),"stop")')).toBe('"stop"');
  });
});
