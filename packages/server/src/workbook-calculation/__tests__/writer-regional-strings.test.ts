/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, reject } from './regional-inputs';

test('The ARRAYTOTEXT function saves escaped punctuation in strict array notation with a supplied region', () => {
  check('_xlfn.ARRAYTOTEXT(Inputs!D1:E2,1)', '{"007","Ab&<";"-12","bC"}', { locale: 'point' });
});

test('The CONCAT function saves a two dimensional reference in row order', () => {
  check('_xlfn.CONCAT(Inputs!D1:E2)', '007Ab&<-12bC');
});

test('The NUMBERVALUE function saves a percentage using explicit separators', () => {
  check('_xlfn.NUMBERVALUE("1.250,5%",",",".")', 12.505);
});

test('The TEXTJOIN function retains a delimiter for each missing position', () => {
  check('_xlfn.TEXTJOIN("<",FALSE,Inputs!E1,Inputs!U1:U2,Inputs!E2)', 'Ab&<<<<bC');
});

test('The UNICHAR function saves a supplementary character', () => {
  check('_xlfn.UNICHAR(2^17)', '𠀀');
});

test('The UNICODE function saves one scalar from a surrogate pair and trailing text', () => {
  check('_xlfn.UNICODE(_xlfn.UNICHAR(131072)&Inputs!E1)', 131072);
});

test('The VALUETOTEXT function saves strict quotes around a digit string', () => {
  check('_xlfn.VALUETOTEXT(Inputs!D1,1)', '"007"');
});

test('The ARRAYTOTEXT function uses the configured concise separator by default with a supplied region', () => {
  check('_xlfn.ARRAYTOTEXT(Inputs!A1:B2)', '3, 4, 6, 8', { locale: 'point' });
});

test('The ARRAYTOTEXT function uses concise notation for a written empty format with a supplied region', () => {
  check('_xlfn.ARRAYTOTEXT(Inputs!E1:E2,)', 'Ab&<, bC', { locale: 'point' });
});

test('The VALUETOTEXT function preserves the original digit string by default', () => {
  check('_xlfn.VALUETOTEXT(Inputs!D1)', '007');
});

test('The VALUETOTEXT function uses concise text for an empty format', () => {
  check('_xlfn.VALUETOTEXT(Inputs!E1,)', 'Ab&<');
});

test('The NUMBERVALUE function uses the caller decimal and grouping symbols with a supplied region', () => {
  check('_xlfn.NUMBERVALUE(Inputs!N2)', 1234.5, { locale: 'comma' });
});

test('The NUMBERVALUE function uses the caller grouping symbol with an explicit decimal with a supplied region', () => {
  check('_xlfn.NUMBERVALUE(Inputs!N1,".")', 1234.5, { locale: 'point' });
});

test('The NUMBERVALUE function refuses an empty decimal argument', () => {
  reject('_xlfn.NUMBERVALUE(Inputs!N1,,",")', 'function-not-calculated');
});

test('The NUMBERVALUE function refuses an empty grouping argument', () => {
  reject('_xlfn.NUMBERVALUE(Inputs!N1,".",)', 'function-not-calculated');
});

test('The NUMBERVALUE function requires a decimal profile when separators are absent', () => {
  reject('_xlfn.NUMBERVALUE(Inputs!N1)', 'text-locale');
});

test('The NUMBERVALUE function rejects repeated separators in the profile', () => {
  reject('_xlfn.NUMBERVALUE(Inputs!N2,",",",")', 'function-not-calculated');
});

test('The NUMBERVALUE function applies two successive percent signs', () => {
  check('_xlfn.NUMBERVALUE("1250%%")', 0.125);
});

test('The UNICHAR function saves the first code point above the surrogate interval', () => {
  check('_xlfn.UNICHAR(57344)', '');
});

test('The UNICODE function uses the first code point of a decomposed string', () => {
  check('_xlfn.UNICODE("é")', 101);
});

test('The UNICHAR function rejects the first code point above the Unicode range', () => {
  check('_xlfn.UNICHAR(1114112)', error('#VALUE!'));
});

test('The UNICODE function rejects a referenced empty string', () => {
  check('_xlfn.UNICODE(Inputs!U2)', error('#VALUE!'));
});

test('The UNICHAR function refuses the first surrogate code point', () => {
  reject('_xlfn.UNICHAR(55296)', 'function-not-calculated');
});

test('The UNICHAR function refuses the last surrogate code point', () => {
  reject('_xlfn.UNICHAR(57343)', 'function-not-calculated');
});

test('The UNICHAR function converts a digit string before reading a code point', () => {
  check('_xlfn.UNICHAR("60")', '<');
});

test('The UNICODE function reads the first digit of an integer', () => {
  check('_xlfn.UNICODE(Inputs!A4)', 49);
});

test('The NUMBERVALUE function reads an integer without additional separator data', () => {
  check('_xlfn.NUMBERVALUE(Inputs!C1)', -5);
});

test('The CONCAT function converts an integer and omits the blank cell', () => {
  check('_xlfn.CONCAT(Inputs!A1,Inputs!U1,Inputs!L4)', '3XML');
});

test('The TEXTJOIN function treats a nonzero digit string as the ignore flag', () => {
  check('_xlfn.TEXTJOIN("/",Inputs!M1,Inputs!E1,Inputs!U1:U2,Inputs!E2)', 'Ab&</bC');
});

test('The CONCAT function keeps the first cell error when scanning a range', () => {
  check('_xlfn.CONCAT(Inputs!U3:U4)', error('#DIV/0!'));
});

test('The TEXTJOIN function returns the leftmost encountered error', () => {
  check('_xlfn.TEXTJOIN("/",TRUE,Inputs!U4,Inputs!U3)', error('#N/A'));
});

test('The TEXTJOIN function keeps row order across two adjacent columns', () => {
  check('_xlfn.TEXTJOIN("-",TRUE,Inputs!A1:B2)', '3-4-6-8');
});

test('The CONCAT function reads a string array in row order', () => {
  check('_xlfn.CONCAT({"a","b";"c","d"})', 'abcd');
});

test('The ARRAYTOTEXT function doubles embedded quotation marks in strict notation with a supplied region', () => {
  check('_xlfn.ARRAYTOTEXT({"a""b","x";2,4},1)', '{"a""b","x";2,4}', { locale: 'point' });
});

test('The VALUETOTEXT function refuses an unresolved value for a blank cell', () => {
  reject('_xlfn.VALUETOTEXT(Inputs!U1,1)', 'function-not-calculated');
});

test('The ARRAYTOTEXT function refuses a blank within a strict output array with a supplied region', () => {
  reject('_xlfn.ARRAYTOTEXT(Inputs!U1:U2,1)', 'function-not-calculated', { locale: 'point' });
});

test('The TEXTBEFORE function reads an alternate string when a delimiter is absent', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"?",1,0,0,Inputs!E1)', 'Ab&<');
});

test('The TEXTBEFORE function selects the first instance by default', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"|")', 'a');
});

test('The TEXTBEFORE function refuses a written empty match number', () => {
  reject('_xlfn.TEXTBEFORE(Inputs!E3,"|",)', 'function-not-calculated');
});

test('The TEXTBEFORE function uses case sensitive matching by default', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"|",-1)', 'a|b');
});

test('The TEXTBEFORE function accepts a written empty case flag', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"|",2,)', 'a|b');
});

test('The TEXTBEFORE function matches a lowercase delimiter in uppercase input', () => {
  check('_xlfn.TEXTBEFORE(Inputs!L4,"m",1,1)', 'X');
});

test('The TEXTBEFORE function accepts a written empty end mode', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"|",1,0,)', 'a');
});

test('The TEXTBEFORE function keeps a missing match error without fallback', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"?",1,0,0)', error('#N/A'));
});

test('The TEXTBEFORE function refuses a needed empty fallback', () => {
  reject('_xlfn.TEXTBEFORE(Inputs!E3,"?",1,0,0,)', 'function-not-calculated');
});

test('The TEXTBEFORE function skips an error in an unused fallback', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"|",1,0,0,Inputs!U3)', 'a');
});

test('The TEXTBEFORE function retains a needed fallback error', () => {
  check('_xlfn.TEXTBEFORE(Inputs!E3,"?",1,0,0,Inputs!U4)', error('#N/A'));
});

test('The TEXTBEFORE function refuses an unresolved overlapping delimiter', () => {
  reject('_xlfn.TEXTBEFORE("aaaaa","aa",2)', 'function-not-calculated');
});

test('The TEXTBEFORE function refuses an unreviewed end match mode', () => {
  reject('_xlfn.TEXTBEFORE(Inputs!E3,"|",1,0,1)', 'function-not-calculated');
});

test('The TEXTAFTER function reads an alternate string when a delimiter is absent', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"?",1,0,0,Inputs!E1)', 'Ab&<');
});

test('The TEXTAFTER function selects the first instance by default', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"|")', 'b|c');
});

test('The TEXTAFTER function refuses a written empty match number', () => {
  reject('_xlfn.TEXTAFTER(Inputs!E3,"|",)', 'function-not-calculated');
});

test('The TEXTAFTER function uses case sensitive matching by default', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"|",-1)', 'c');
});

test('The TEXTAFTER function accepts a written empty case flag', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"|",2,)', 'c');
});

test('The TEXTAFTER function matches a lowercase delimiter in uppercase input', () => {
  check('_xlfn.TEXTAFTER(Inputs!L4,"m",1,1)', 'L');
});

test('The TEXTAFTER function accepts a written empty end mode', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"|",1,0,)', 'b|c');
});

test('The TEXTAFTER function keeps a missing match error without fallback', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"?",1,0,0)', error('#N/A'));
});

test('The TEXTAFTER function refuses a needed empty fallback', () => {
  reject('_xlfn.TEXTAFTER(Inputs!E3,"?",1,0,0,)', 'function-not-calculated');
});

test('The TEXTAFTER function skips an error in an unused fallback', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"|",1,0,0,Inputs!U3)', 'b|c');
});

test('The TEXTAFTER function retains a needed fallback error', () => {
  check('_xlfn.TEXTAFTER(Inputs!E3,"?",1,0,0,Inputs!U4)', error('#N/A'));
});

test('The TEXTAFTER function refuses an unresolved overlapping delimiter', () => {
  reject('_xlfn.TEXTAFTER("aaaaa","aa",2)', 'function-not-calculated');
});

test('The TEXTAFTER function refuses an unreviewed end match mode', () => {
  reject('_xlfn.TEXTAFTER(Inputs!E3,"|",1,0,1)', 'function-not-calculated');
});

test('The TEXTSPLIT function saves the selected padding of a short second row', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a|b/c","|","/",0,0,Inputs!E1),2,2)', 'Ab&<');
});

test('The TEXTSPLIT function uses a single row without a row delimiter', () => {
  check('INDEX(_xlfn.TEXTSPLIT(Inputs!E3,"|"),1,2)', 'b');
});

test('The TEXTSPLIT function uses a single row with an empty row delimiter slot', () => {
  check('INDEX(_xlfn.TEXTSPLIT(Inputs!E3,"|",),1,3)', 'c');
});

test('The TEXTSPLIT function keeps an empty position when no skip flag is present', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a||b/c|d","|","/"),1,2)', '');
});

test('The TEXTSPLIT function keeps the empty text position for an empty skip flag', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a||b/c|d","|","/",),1,2)', '');
});

test('The TEXTSPLIT function drops an empty position before selecting a column', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a||b/c|d","|","/",TRUE),1,2)', 'b');
});

test('The TEXTSPLIT function keeps a case sensitive delimiter for an empty mode', () => {
  check('INDEX(_xlfn.TEXTSPLIT("aXb/cXd","X","/",0,),1,2)', 'b');
});

test('The TEXTSPLIT function uses the missing cell error without explicit padding', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a|b/c","|","/",0,0),2,2)', error('#N/A'));
});

test('The TEXTSPLIT function refuses empty padding when a short row needs it', () => {
  reject('INDEX(_xlfn.TEXTSPLIT("a|b/c","|","/",0,0,),2,2)', 'function-not-calculated');
});

test('The TEXTSPLIT function ignores a padding error when every row is complete', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a|b/c|d","|","/",0,0,Inputs!U3),2,2)', 'd');
});

test('The TEXTSPLIT function refuses a direct array at a scalar destination', () => {
  reject('_xlfn.TEXTSPLIT(Inputs!E3,"|")', 'function-not-calculated');
});
