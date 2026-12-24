/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.3.1.40 (CT_CellFormula).
import { test } from 'bun:test';
import { checkEntered } from './check-entered';
import { check } from './writer-functions';

test('the last empty iteration updates repeated captures before replacement', () => {
  check('REGEXREPLACE("ab","((a?)*)b","[$1][$2]")', '[a][]');
  check('REGEXREPLACE("aa","(a?)*a","[$1]")', '[]');
  check('REGEXREPLACE("ab","(a?){0,3}b","[$1]")', '[]');
  check('REGEXREPLACE("abaa","a(?:(b)?a)*","[$1]")', '[b]');
});

test('pattern calls preserve numeric text, captures and options through a second calculation', () => {
  for (const [input, result] of [
    ['REGEXTEST(Inputs!A2,"^a",1)', true],
    ['REGEXEXTRACT("Code 0042","[0-9]+")', '0042'],
    ['REGEXREPLACE("AB11","([A-Z]+)(\\d+)","$2$1",,0)', '11AB'],
  ] as const)
    checkEntered(input, '_xlfn.' + input, result);
  checkEntered(
    'TEXTJOIN("/",TRUE,REGEXEXTRACT("a11b23","[0-9]+",1))',
    '_xlfn.TEXTJOIN("/",TRUE,_xlfn.REGEXEXTRACT("a11b23","[0-9]+",1))',
    '11/23'
  );
  checkEntered(
    'COUNTA(REGEXEXTRACT("a11b23","[0-9]+",1))',
    'COUNTA(_xlfn.REGEXEXTRACT("a11b23","[0-9]+",1))',
    2
  );
});
