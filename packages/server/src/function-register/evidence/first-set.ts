/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The evidence of the first set (workbook-formulas tasks 6.1 to 6.5; server-workbook-calculation
// task 4.1): the committed tests of the 26 handlers of `formula-engine/functions`. Each record names
// one test whose body checks that function for that case kind, and the digest of its file at
// review. A title that names a function without checking it in the body gives no record.
//
// No record names a signature: none is reviewed yet, so these records make the entries `partial`,
// never `verified`. No record covers a save, a route other than the isolated evaluator, or an
// optional argument. The check script fails when a file digest or a title no longer matches.
import type { CaseKind, EvidenceRecord } from '../types';

const TESTS = 'packages/server/src/formula-engine/__tests__';

/** The test files and their digests at review. */
const FILES = {
  functions: {
    file: `${TESTS}/functions.test.ts`,
    sha256: 'ca58323b9583dee611b17782d7d4eaf74210253209b12d8b806c28fcb01db629',
  },
  logical: {
    file: `${TESTS}/logical.test.ts`,
    sha256: '45edd72b26ababde0fe7f599f47163969d0b24287d2e9bffaeb1bbd58ee32168',
  },
  lookup: {
    file: `${TESTS}/lookup.test.ts`,
    sha256: 'ce636830ee1a8db4a0d623b35529a13cbc7b2c8745ab02e2c56d7f9c2402b450',
  },
  text: {
    file: `${TESTS}/text.test.ts`,
    sha256: 'a1b523d545850c97af312192eaf080a5af35d19b4e664ab1a692b392106011a2',
  },
  time: {
    file: `${TESTS}/time.test.ts`,
    sha256: 'a90e250bb77445d878797ab7f85c2a8b1f2da041b2bcabd6f98493230ab3ca17',
  },
} as const;

/** One passing record for each name: the test `title` of `file` checks it for `kind`. */
const cases = (
  file: keyof typeof FILES,
  title: string,
  kind: CaseKind,
  names: readonly string[]
): EvidenceRecord[] =>
  names.map((name) => ({
    name,
    signature: null,
    mode: null,
    kind,
    result: 'pass',
    test: { file: FILES[file].file, title, sha256: FILES[file].sha256 },
  }));

export const FIRST_SET_EVIDENCE: readonly EvidenceRecord[] = Object.freeze([
  // Aggregates and rounding (functions.test.ts).
  ...cases('functions', 'SUM, AVERAGE, MIN, MAX', 'ordinary', ['SUM', 'AVERAGE', 'MIN', 'MAX']),
  ...cases('functions', 'COUNT and COUNTA', 'ordinary', ['COUNT', 'COUNTA']),
  ...cases('functions', 'ROUND and ABS', 'ordinary', ['ROUND', 'ABS']),
  ...cases(
    'functions',
    'in an array or a reference only numbers count; in the list, the text of a number does',
    'array-or-reference',
    ['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA']
  ),
  ...cases('functions', 'text in the list converts by D3, or stops the call', 'coercion', [
    'SUM',
    'MAX',
    'COUNT',
    'COUNTA',
  ]),
  // The title names AVERAGE and MAX too, but the body checks SUM, MIN, COUNT and COUNTA only.
  ...cases(
    'functions',
    'errors: the first error stops SUM, AVERAGE, MIN and MAX; COUNT skips; COUNTA counts',
    'error',
    ['SUM', 'MIN', 'COUNT', 'COUNTA']
  ),
  ...cases('functions', 'no numbers: MIN and MAX give 0, AVERAGE divides by zero', 'boundary', [
    'MIN',
    'MAX',
    'AVERAGE',
    'COUNT',
  ]),
  ...cases(
    'functions',
    'SUM past the double range is #NUM!; MIN and MAX keep their number',
    'boundary',
    ['SUM']
  ),
  ...cases(
    'functions',
    'the decimal form at 15 significant digits, half away from zero',
    'boundary',
    ['ROUND']
  ),
  ...cases(
    'functions',
    'a digits argument with a fraction drops it toward zero (the measured record)',
    'coercion',
    ['ROUND']
  ),
  ...cases('functions', 'arguments: an unsupported one first, then the leftmost error', 'error', [
    'ROUND',
  ]),
  // Logical functions (logical.test.ts).
  ...cases('logical', 'IF (18.17.7.147)', 'ordinary', ['IF']),
  ...cases('logical', 'AND (18.17.7.9) and OR (18.17.7.246)', 'ordinary', ['AND', 'OR']),
  ...cases('logical', 'NOT (18.17.7.233) and IFERROR (18.17.7.148)', 'ordinary', [
    'NOT',
    'IFERROR',
  ]),
  ...cases(
    'logical',
    'a test in a logical context: a number, an empty value, text, an error',
    'coercion',
    ['IF', 'NOT']
  ),
  ...cases(
    'logical',
    'a test in a logical context: a number, an empty value, text, an error',
    'error',
    ['IF', 'NOT']
  ),
  ...cases(
    'logical',
    'AND and OR: text and empty cells inside are skipped, numbers count',
    'coercion',
    ['AND', 'OR']
  ),
  ...cases(
    'logical',
    'AND and OR: the first error stops, also after the result is known',
    'error',
    ['AND', 'OR']
  ),
  ...cases(
    'logical',
    'IFERROR: an empty value or fallback is 0 (the measured record)',
    'boundary',
    ['IFERROR']
  ),
  ...cases(
    'logical',
    'the value of IFERROR takes the implicit intersection, also inside SUM',
    'array-or-reference',
    ['IFERROR']
  ),
  ...cases(
    'logical',
    'an IF branch takes the kind of the argument that the call is in',
    'array-or-reference',
    ['IF']
  ),
  // Lookups (lookup.test.ts).
  ...cases('lookup', 'MATCH (18.17.7.204)', 'ordinary', ['MATCH']),
  ...cases('lookup', 'INDEX (18.17.7.166)', 'ordinary', ['INDEX']),
  ...cases('lookup', 'VLOOKUP (18.17.7.343)', 'ordinary', ['VLOOKUP']),
  ...cases('lookup', 'a position takes its integer part; out of bounds is #REF!', 'boundary', [
    'INDEX',
  ]),
  ...cases('lookup', 'the column number and the flag', 'error', ['VLOOKUP']),
  ...cases('lookup', 'a reference and an array give the same values', 'array-or-reference', [
    'VLOOKUP',
  ]),
  // Text (text.test.ts).
  ...cases('text', 'CONCATENATE and LEN', 'ordinary', ['CONCATENATE', 'LEN']),
  ...cases('text', 'LEFT, RIGHT, and MID', 'ordinary', ['LEFT', 'RIGHT', 'MID']),
  ...cases('text', 'UPPER, LOWER, and TRIM', 'ordinary', ['UPPER', 'LOWER', 'TRIM']),
  ...cases(
    'text',
    'a value to text: integers below 10^15, an empty value, and no other number',
    'coercion',
    ['LEN', 'UPPER']
  ),
  ...cases(
    'text',
    'a count or a position: its integer part, a negative count, a start below 1',
    'coercion',
    ['LEFT', 'MID']
  ),
  ...cases(
    'text',
    'a count or a position: its integer part, a negative count, a start below 1',
    'error',
    ['LEFT', 'RIGHT', 'MID']
  ),
  ...cases(
    'text',
    'a count or a position past the end takes the rest, with no work by its size',
    'boundary',
    ['LEFT', 'RIGHT', 'MID']
  ),
  ...cases('text', 'UPPER and LOWER change ASCII only; TRIM removes U+0020 only', 'boundary', [
    'UPPER',
    'LOWER',
    'TRIM',
  ]),
  // Time (time.test.ts).
  ...cases('time', 'NOW is the now of the run; TODAY is its day', 'ordinary', ['NOW', 'TODAY']),
]);
