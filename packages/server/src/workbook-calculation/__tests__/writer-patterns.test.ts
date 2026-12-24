/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7 and 18.17.3.
// Each extension runs from a manual workbook, then from its saved x:f
// (CT_CellFormula, 18.3.1.40) and x:v (ST_Xstring, 18.3.1.96).
import { test } from 'bun:test';
import { check, refuse } from './writer-functions';
test('The REGEXTEST function requires the complete identifier between anchors', () => {
  check('REGEXTEST("A-123","^[A-Z]-\\d{3}$")', true);
});

test('The REGEXTEST function checks a second branch after the first fails', () => {
  check('REGEXTEST("zab","(ax|ab)$")', true);
});

test('The REGEXTEST function keeps the default case distinction', () => {
  check('REGEXTEST("Book","^book")', false);
});

test('The REGEXTEST function uses word boundaries and an explicit case option', () => {
  check('REGEXTEST("To tea.","\\bTEA\\b",1)', true);
});

test('The REGEXTEST function can match an empty input between the anchors', () => {
  check('REGEXTEST("","^$")', true);
});

test('The REGEXTEST function treats a supplementary character as one point', () => {
  check('REGEXTEST("a🌕b","^a.b$")', true);
});

test('The REGEXTEST function keeps a final line feed outside the dot', () => {
  check('REGEXTEST("a"&CHAR(10),"a.")', false);
});

test('The REGEXTEST function converts a numeric cell before checking its sign', () => {
  check('REGEXTEST(Inputs!B2,"^-\\d$")', true);
});

test('The REGEXTEST function keeps the stored prefix on a negated set', () => {
  check('_xlfn.REGEXTEST("08","[^0-9]")', false);
});

test('The REGEXTEST function reports an unmatched bracket', () => {
  check('REGEXTEST("a","[")', { kind: 'error', code: '#VALUE!' });
});

test('The REGEXTEST function passes an input error through', () => {
  check('REGEXTEST(NA(),"x")', { kind: 'error', code: '#N/A' });
});

test('The REGEXTEST function reports a backwards character range', () => {
  check('REGEXTEST("a","[z-a]")', { kind: 'error', code: '#VALUE!' });
});

test('The REGEXEXTRACT function extracts a run of digits as text', () => {
  check('REGEXEXTRACT("B007C49","\\d+")', '007');
});

test('The REGEXEXTRACT function prefers the first successful alternative', () => {
  check('REGEXEXTRACT("abc","ab|abc")', 'ab');
});

test('The REGEXEXTRACT function keeps the first start even when another start finishes earlier', () => {
  check('REGEXEXTRACT("abcde","a.*e|bc")', 'abcde');
});

test('The REGEXEXTRACT function defers the shortest repetition until the suffix matches', () => {
  check('REGEXEXTRACT("oabcc","a.*?c")', 'abc');
});

test('The REGEXEXTRACT function backs off the greedy prefix for its final token', () => {
  check('REGEXEXTRACT("t 1234","[0-9]{2,4}\\d")', '1234');
});

test('The REGEXEXTRACT function counts a noncapturing group as one repeated term', () => {
  check('REGEXEXTRACT("xxaBaBcd","(?:ab){2,3}",,1)', 'aBaB');
});

test('The REGEXEXTRACT function keeps an escaped literal and a backslash', () => {
  check('REGEXEXTRACT("x.\\y","\\.\\\\" )', '.\\');
});

test('The REGEXEXTRACT function returns each nonoverlapping match in order', () => {
  check('TEXTJOIN(";",TRUE,REGEXEXTRACT("ab4:005:76","\\d+",1))', '4;005;76');
});

test('The REGEXEXTRACT function gives one column per match', () => {
  check('COLUMNS(REGEXEXTRACT("ab4:005:76","\\d+",1))', 3);
});

test('The REGEXEXTRACT function gives one column per capture in the first match', () => {
  check('COLUMNS(REGEXEXTRACT("ab4 c7","([a-z]+)(\\d+)",2))', 2);
});

test('The REGEXEXTRACT function keeps the order of nested capture groups', () => {
  check('TEXTJOIN("|",TRUE,REGEXEXTRACT("ab4 c7","(([a-z]+)(\\d+))",2))', 'ab4|ab|4');
});

test('The REGEXEXTRACT function reads a text cell with a stored prefix', () => {
  check('_xlfn.REGEXEXTRACT(Inputs!A3,"^Al[a-z]+")', 'Alpha');
});

test('The REGEXEXTRACT function returns the missing value error for no match', () => {
  check('REGEXEXTRACT("END","\\d")', { kind: 'error', code: '#N/A' });
});

test('The REGEXEXTRACT function reports an invalid extraction mode', () => {
  check('REGEXEXTRACT("x",".",3)', { kind: 'error', code: '#VALUE!' });
});

test('The REGEXREPLACE function changes all nonoverlapping matches', () => {
  check('REGEXREPLACE("A01,B04","\\d+","#")', 'A#,B#');
});

test('The REGEXREPLACE function changes the requested match from the end', () => {
  check('REGEXREPLACE("abcbabc","b","B",-2)', 'abcBabc');
});

test('The REGEXREPLACE function changes only the second match', () => {
  check('REGEXREPLACE("aaa","a","B",2)', 'aBa');
});

test('The REGEXREPLACE function uses all matches when the occurrence argument is empty', () => {
  check('REGEXREPLACE("aAa","a","z",,1)', 'zzz');
});

test('The REGEXREPLACE function reorders captured groups on every match', () => {
  check('REGEXREPLACE("AB-12 CD-34","([A-Z]+)-(\\d+)","$2.$1")', '12.AB 34.CD');
});

test('The REGEXREPLACE function leaves the input unchanged beyond the match count', () => {
  check('REGEXREPLACE("abc",".","@",4)', 'abc');
});

test('The REGEXREPLACE function advances after matching a boundary without consuming text', () => {
  check('REGEXREPLACE("ab","^|$","/")', '/ab/');
});

test('The REGEXREPLACE function uses groups inside the stored extension', () => {
  check('_xlfn.REGEXREPLACE("AA/77","(\\w+)/(\\d+)","$2-$1")', '77-AA');
});

test('The REGEXREPLACE function passes an arithmetic error through', () => {
  check('REGEXREPLACE("A",1/0,"B")', { kind: 'error', code: '#DIV/0!' });
});

test('The REGEXREPLACE function rejects a reversed repetition interval', () => {
  check('REGEXREPLACE("A","A{3,1}","B")', { kind: 'error', code: '#VALUE!' });
});
test('Capture arrays need an explicit consumer and unsupported syntax keeps the stored cache', () => {
  for (const formula of [
    'REGEXEXTRACT("ab","(a)(b)",2)',
    'REGEXEXTRACT("1a2","\\d",1)',
    'REGEXTEST("aa","(a)\\1")',
    'REGEXREPLACE("a","(?=a)","z")',
    'REGEXTEST("a","a{999999999}")',
    'REGEXTEST("a","((a{128}){128}){128}")',
    'REGEXTEST("a",REPT("(",17)&"a"&REPT(")",17))',
    'REGEXTEST("a",REPT("a",513))',
    'REGEXREPLACE(REPT("a",40),"a",REPT("x",1000))',
  ])
    refuse(formula, 'function-not-calculated');
});
