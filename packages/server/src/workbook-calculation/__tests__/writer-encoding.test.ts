/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.7.187 and 18.17.3.
// Check the value of x:v (18.3.1.96, ST_Xstring) before and after a rebuild.
import { test } from 'bun:test';
import { check, refuse } from './writer-functions';
test('The DBCS function widens letters and punctuation while retaining spaces', () => {
  check('DBCS("aZ 09!~")', 'ａＺ ０９！～');
});

test('The DBCS function keeps full width and supplementary characters', () => {
  check('DBCS("Ａ©𝄞")', 'Ａ©𝄞');
});

test('The DBCS function combines a half width syllable with its voicing mark', () => {
  check('DBCS("ｶﾞｲﾄﾞ ﾊﾟﾝ")', 'ガイド パン');
});

test('The DBCS function keeps accents and unrelated compatibility characters', () => {
  check('_xlfn.DBCS("ﬁé②")', 'ﬁｅ́②');
});

test('The DBCS function widens a cell number after converting it to text', () => {
  check('DBCS(Inputs!B6)', '６');
});

test('The DBCS function keeps an input error', () => {
  check('DBCS(1/0)', { kind: 'error', code: '#DIV/0!' });
});

test('The ENCODEURL function encodes delimiters and spaces as uppercase octets', () => {
  check('ENCODEURL("a#b /c+%?=&")', 'a%23b%20%2Fc%2B%25%3F%3D%26');
});

test('The ENCODEURL function leaves unreserved characters intact', () => {
  check('ENCODEURL("k-K_z.5~")', 'k-K_z.5~');
});

test('The ENCODEURL function uses each byte of a supplementary character', () => {
  check('ENCODEURL("é水🕊")', '%C3%A9%E6%B0%B4%F0%9F%95%8A');
});

test('The ENCODEURL function encodes a percent sign exactly once per call', () => {
  check('_xlfn.ENCODEURL("%20")', '%2520');
});

test('The ENCODEURL function converts a negative number to text', () => {
  check('ENCODEURL(-42)', '-42');
});

test('The ENCODEURL function passes a missing value through', () => {
  check('ENCODEURL(NA())', { kind: 'error', code: '#N/A' });
});

test('The FILTERXML function selects one child value by attribute', () => {
  check("FILTERXML(\"<r><b id='x'>Tea</b><b id='y'>Ice</b></r>\",\"/r/b[@id='x']\")", 'Tea');
});

test('The FILTERXML function selects the final attribute', () => {
  check('FILTERXML("<r><b id=\'x\'>Tea</b><b id=\'y\'>Ice</b></r>","//b[last()]/@id")', 'y');
});

test('The FILTERXML function keeps the first sibling in each parent', () => {
  check(
    'TEXTJOIN("-",TRUE,FILTERXML("<r><a><b>q</b><b>r</b></a><a><b>s</b></a></r>","//b[1]"))',
    'q-s'
  );
});

test('The FILTERXML function decodes escaped leaf text once', () => {
  check('_xlfn.FILTERXML("<r><b>Red &amp; blue</b></r>","/r/*/text()")', 'Red & blue');
});

test('The FILTERXML function supplies all matches in document order', () => {
  check(
    'TEXTJOIN(", ",TRUE,FILTERXML("<r><b id=\'x\'>Tea</b><b id=\'y\'>Ice</b></r>","//b"))',
    'Tea, Ice'
  );
});

test('The FILTERXML function keeps nested matches in document order', () => {
  check('TEXTJOIN("",TRUE,FILTERXML("<r><r><v>x</v></r><v>y</v></r>","//r/v"))', 'xy');
});

test('The FILTERXML function does not allocate a missing sibling', () => {
  check('FILTERXML("<r><b id=\'x\'>Tea</b><b id=\'y\'>Ice</b></r>","//b[999999999]")', {
    kind: 'error',
    code: '#VALUE!',
  });
});

test('The FILTERXML function reports malformed XML', () => {
  check('FILTERXML("<r><b>x</r>","//b")', { kind: 'error', code: '#VALUE!' });
});

test('The FILTERXML function refuses entity declarations before selection', () => {
  check('FILTERXML("<!DOCTYPE r [<!ENTITY t \'a\'>]><r>&t;</r>","/r")', {
    kind: 'error',
    code: '#VALUE!',
  });
});

test('The FILTERXML function keeps an argument error', () => {
  check('FILTERXML(NA(),"/r")', { kind: 'error', code: '#N/A' });
});
test('A path that returns several leaves cannot silently keep the first cell', () => {
  refuse('FILTERXML("<r><b>A</b><b>B</b></r>","//b")', 'function-not-calculated');
});
test('Unmeasured selection modes preserve the imported cache', () => {
  for (const s of [
    'FILTERXML("<r xmlns=\'urn:test\'>A</r>","/r")',
    'FILTERXML("<r><b>x</b></r>","//b[contains(.,\'x\')]")',
    'FILTERXML("<r>T<b>n</b></r>","/r")',
    'FILTERXML("<r>"&REPT("<a/>",2050)&"</r>","//a")',
    'FILTERXML("<r/>",REPT("/a",257))',
    'ENCODEURL(REPT(" ",10923))',
  ])
    refuse(s, 'function-not-calculated');
});
