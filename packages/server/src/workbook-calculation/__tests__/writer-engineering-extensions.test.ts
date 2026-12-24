/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, row, check, error } from './writer-functions';
const data = [
  {
    name: 'Inputs',
    rows: row(1, [c('A1', 1)]) + row(2, [c('A2', 2)]) + row(3, [c('A3', 3)]) + row(4, [c('A4', 4)]),
  },
];
const regional = { decimal: '.' } as const;

test('The ACOT function retains its prefixed formula and result', () => {
  check('_xlfn.ACOT(1)', 0.7853981633974483, data, 3e-16, regional);
});

test('The ACOTH function retains its prefixed formula and result', () => {
  check('_xlfn.ACOTH(2)', 0.5493061443340549, data, 3e-16, regional);
});

test('The ARABIC function retains its prefixed formula and result', () => {
  check('_xlfn.ARABIC("MCMXLIV")', 1944, data, 0, regional);
});

test('The BASE function retains its prefixed formula and result', () => {
  check('_xlfn.BASE(Inputs!A2,2,5)', '00010', data, 0, regional);
});

test('The CEILING.MATH function retains its prefixed formula and result', () => {
  check('_xlfn.CEILING.MATH(Inputs!A2+1,2)', 4, data, 0, regional);
});

test('The CEILING.PRECISE function retains its prefixed formula and result', () => {
  check('_xlfn.CEILING.PRECISE(-5,2)', -4, data, 0, regional);
});

test('The FLOOR.MATH function retains its prefixed formula and result', () => {
  check('_xlfn.FLOOR.MATH(-5,2)', -6, data, 0, regional);
});

test('The FLOOR.PRECISE function retains its prefixed formula and result', () => {
  check('_xlfn.FLOOR.PRECISE(Inputs!A2+1,2)', 2, data, 0, regional);
});

test('The COMBINA function retains its prefixed formula and result', () => {
  check('_xlfn.COMBINA(4,Inputs!A2)', 10, data, 0, regional);
});

test('The COT function retains its prefixed formula and result', () => {
  check('_xlfn.COT(0.7853981633974483)', 1, data, 5e-16, regional);
});

test('The COTH function retains its prefixed formula and result', () => {
  check('_xlfn.COTH(0.6931471805599453)', 1.6666666666666667, data, 5e-16, regional);
});

test('The CSC function retains its prefixed formula and result', () => {
  check('_xlfn.CSC(0.5235987755982988)', 2, data, 1e-15, regional);
});

test('The CSCH function retains its prefixed formula and result', () => {
  check('_xlfn.CSCH(0.6931471805599453)', 1.3333333333333333, data, 5e-16, regional);
});

test('The DECIMAL function retains its prefixed formula and result', () => {
  check('_xlfn.DECIMAL("11011",2)', 27, data, 0, regional);
});

test('The PERCENTOF function retains its prefixed formula and result', () => {
  check('_xlfn.PERCENTOF(Inputs!A1:A2,Inputs!A1:A4)', 0.3, data, 1e-16, regional);
});

test('The SEC function retains its prefixed formula and result', () => {
  check('_xlfn.SEC(1.0471975511965976)', 2, data, 1e-15, regional);
});

test('The SECH function retains its prefixed formula and result', () => {
  check('_xlfn.SECH(0.6931471805599453)', 0.8, data, 3e-16, regional);
});

test('The BITAND function retains its prefixed formula and result', () => {
  check('_xlfn.BITAND(11,Inputs!A2)', 2, data, 0, regional);
});

test('The BITOR function retains its prefixed formula and result', () => {
  check('_xlfn.BITOR(9,Inputs!A2)', 11, data, 0, regional);
});

test('The BITXOR function retains its prefixed formula and result', () => {
  check('_xlfn.BITXOR(3,Inputs!A2)', 1, data, 0, regional);
});

test('The BITLSHIFT function retains its prefixed formula and result', () => {
  check('_xlfn.BITLSHIFT(3,Inputs!A2)', 12, data, 0, regional);
});

test('The BITRSHIFT function retains its prefixed formula and result', () => {
  check('_xlfn.BITRSHIFT(32,Inputs!A2)', 8, data, 0, regional);
});

test('The ERF.PRECISE function retains its prefixed formula and result', () => {
  check('_xlfn.ERF.PRECISE(0.5)', 0.5204998778130465, data, 3e-15, regional);
});

test('The ERFC.PRECISE function retains its prefixed formula and result', () => {
  check('_xlfn.ERFC.PRECISE(0.5)', 0.4795001221869535, data, 3e-15, regional);
});

test('The IMCOSH function retains its prefixed formula and result', () => {
  check('_xlfn.IMCOSH("1")', '1.54308063481524', data, 0, regional);
});

test('The IMSINH function retains its prefixed formula and result', () => {
  check('_xlfn.IMSINH("1")', '1.1752011936438', data, 0, regional);
});

test('The IMCOT function retains its prefixed formula and result', () => {
  check('_xlfn.IMCOT("1")', '0.642092615934331', data, 0, regional);
});

test('The IMCSC function retains its prefixed formula and result', () => {
  check('_xlfn.IMCSC("1")', '1.18839510577812', data, 0, regional);
});

test('The IMCSCH function retains its prefixed formula and result', () => {
  check('_xlfn.IMCSCH("1")', '0.850918128239322', data, 0, regional);
});

test('The IMSEC function retains its prefixed formula and result', () => {
  check('_xlfn.IMSEC("1")', '1.85081571768093', data, 0, regional);
});

test('The IMSECH function retains its prefixed formula and result', () => {
  check('_xlfn.IMSECH("1")', '0.648054273663885', data, 0, regional);
});

test('The IMTAN function retains its prefixed formula and result', () => {
  check('_xlfn.IMTAN("1")', '1.5574077246549', data, 0, regional);
});

test('The ACOT function calculates a boundary value', () => {
  check('_xlfn.ACOT(1)', 0.7853981633974483, data, 1e-15, regional);
});

test('The ACOTH function calculates a boundary value', () => {
  check('_xlfn.ACOTH(-2)', -0.5493061443340549, data, 1e-15, regional);
});

test('The COT function calculates a boundary value', () => {
  check('_xlfn.COT(-0.7853981633974483)', -1, data, 1e-15, regional);
});

test('The COTH function calculates a boundary value', () => {
  check('_xlfn.COTH(-0.6931471805599453)', -1.6666666666666667, data, 1e-15, regional);
});

test('The CSC function calculates a boundary value', () => {
  check('_xlfn.CSC(-0.5235987755982988)', -2, data, 1e-15, regional);
});

test('The CSCH function calculates a boundary value', () => {
  check('_xlfn.CSCH(-0.6931471805599453)', -1.3333333333333333, data, 1e-15, regional);
});

test('The SEC function calculates a boundary value', () => {
  check('_xlfn.SEC(0)', 1, data, 1e-15, regional);
});

test('The SECH function calculates a boundary value', () => {
  check('_xlfn.SECH(0)', 1, data, 1e-15, regional);
});

test('The ARABIC function calculates a boundary value', () => {
  check('_xlfn.ARABIC("MMMCMXCIX")', 3999, data, 0, regional);
});

test('The BASE function calculates a boundary value', () => {
  check('_xlfn.BASE(0,2)', '0', data, 0, regional);
});

test('The DECIMAL function calculates a boundary value', () => {
  check('_xlfn.DECIMAL("100001",2)', 33, data, 0, regional);
});

test('The COMBINA function calculates a boundary value', () => {
  check('_xlfn.COMBINA(4,0)', 1, data, 0, regional);
});

test('The CEILING.MATH function calculates a boundary value', () => {
  check('_xlfn.CEILING.MATH(-2.2)', -2, data, 0, regional);
});

test('The CEILING.PRECISE function calculates a boundary value', () => {
  check('_xlfn.CEILING.PRECISE(1.2)', 2, data, 0, regional);
});

test('The FLOOR.MATH function calculates a boundary value', () => {
  check('_xlfn.FLOOR.MATH(-2.2)', -3, data, 0, regional);
});

test('The FLOOR.PRECISE function calculates a boundary value', () => {
  check('_xlfn.FLOOR.PRECISE(1.2)', 1, data, 0, regional);
});

test('The PERCENTOF function calculates array inputs', () => {
  check('_xlfn.PERCENTOF({2,3},{10,10})', 0.25, data, 0, regional);
});

test('The DECIMAL function converts a scalar argument', () => {
  check('_xlfn.DECIMAL(101,2)', 5, data, 0, regional);
});

test('The ACOT function converts a scalar argument', () => {
  check('_xlfn.ACOT("1")', 0.7853981633974483, data, 3e-16, regional);
});

test('The BITAND function calculates a boundary value', () => {
  check('_xlfn.BITAND(4294967297,4294967296)', 4294967296, data, 0, regional);
});

test('The BITOR function calculates a boundary value', () => {
  check('_xlfn.BITOR(4294967296,1)', 4294967297, data, 0, regional);
});

test('The BITXOR function calculates a boundary value', () => {
  check('_xlfn.BITXOR(4294967297,1)', 4294967296, data, 0, regional);
});

test('The BITLSHIFT function calculates a boundary value', () => {
  check('_xlfn.BITLSHIFT(1,47)', 140737488355328, data, 0, regional);
});

test('The BITRSHIFT function calculates a boundary value', () => {
  check('_xlfn.BITRSHIFT(281474976710655,47)', 1, data, 0, regional);
});

test('The ERF.PRECISE function calculates a boundary value', () => {
  check('_xlfn.ERF.PRECISE(0)', 0, data, 0, regional);
});

test('The ERFC.PRECISE function calculates a boundary value', () => {
  check('_xlfn.ERFC.PRECISE(0)', 1, data, 0, regional);
});

test('The IMCOSH function calculates a boundary value', () => {
  check('_xlfn.IMCOSH("0")', '1', data, 0, regional);
});

test('The IMSINH function calculates a boundary value', () => {
  check('_xlfn.IMSINH("0")', '0', data, 0, regional);
});

test('The IMSEC function calculates a boundary value', () => {
  check('_xlfn.IMSEC("0")', '1', data, 0, regional);
});

test('The IMSECH function calculates a boundary value', () => {
  check('_xlfn.IMSECH("0")', '1', data, 0, regional);
});

test('The IMTAN function calculates a boundary value', () => {
  check('_xlfn.IMTAN("0")', '0', data, 0, regional);
});

test('The IMCOT function reports an invalid complex coefficient', () => {
  check('_xlfn.IMCOT("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMCSC function reports an invalid complex coefficient', () => {
  check('_xlfn.IMCSC("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMCSCH function reports an invalid complex coefficient', () => {
  check('_xlfn.IMCSCH("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMTAN function reports an invalid complex coefficient', () => {
  check('_xlfn.IMTAN("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMCOSH function reports an invalid complex coefficient', () => {
  check('_xlfn.IMCOSH("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMSINH function reports an invalid complex coefficient', () => {
  check('_xlfn.IMSINH("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMSEC function reports an invalid complex coefficient', () => {
  check('_xlfn.IMSEC("bad")', error('#NUM!'), data, 0, regional);
});

test('The IMSECH function reports an invalid complex coefficient', () => {
  check('_xlfn.IMSECH("bad")', error('#NUM!'), data, 0, regional);
});
