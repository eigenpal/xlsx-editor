// Entry of a reference to the current row of a table. ECMA-376 Part 1, 18.17.2 does not define
// the bracketed items. The stored form is the one of the committed fixture `table-preview`
// (`x:calculatedColumnFormula`, CT_TableFormula, 18.5.1.1).
import { expect, test } from 'bun:test';
import { ITEMS_TOTAL_FORMULA } from '../../../../../../scripts/fixtures/table-cases.ts';
import { structuredItems } from '../../table-edit/structured-spec.ts';
import { currentRowText } from '../current-row-input.ts';
import { moveFormula, normalizeFormula, readFormulaInput } from '../format.ts';
import { MAX_FORMULA_LENGTH } from '../tokenizer.ts';

const entered = (text: string) => {
  const read = readFormulaInput(text);
  return read.ok ? read.text : read.problem;
};

test('entry stores the row item of the fixture, with the same columns', () => {
  expect(entered('Items[@Qty]*Items[@Price]')).toBe(ITEMS_TOTAL_FORMULA);
  for (const [text, stored] of [
    ['T[@Qty]', 'T[[#This Row],[Qty]]'],
    ['T[ @ Qty ]', 'T[[#This Row],[ Qty ]]'],
    ['T[@[Unit price]]', 'T[[#This Row],[Unit price]]'],
    ['T[@[A]:[B]]', 'T[[#This Row],[A]:[B]]'],
    ["T[@'#Data]", "T[[#This Row],['#Data]]"],
    ["T[@A'[1'] ''x'']", "T[[#This Row],[A'[1'] ''x'']]"],
    ['T[@]', 'T[#This Row]'],
  ] as const) {
    expect([text, entered(text)]).toEqual([text, stored]);
    expect(entered(stored)).toBe(stored);
    expect(structuredItems(stored.slice(1))).toEqual(structuredItems(text.slice(1)));
  }
});

test('entry changes no other reference and no text', () => {
  for (const text of [
    'T[Qty]',
    'T[]',
    "T['@ rate]",
    'T[a@b]',
    'T[[#Headers],[Qty]]',
    'T[[#This Row],[Qty]]',
    // No table name: the text does not give the table.
    '[@Qty]',
    '"T[@Qty]"&A1',
    "'T[@Qty]'!A1",
  ])
    expect([text, entered(text)]).toEqual([text, text]);
});

test('an @ form with no long form, or one that becomes too long, is refused', () => {
  expect(currentRowText('T[@#Data]')).toBeUndefined();
  expect(currentRowText('T[@a[b]]')).toBeUndefined();
  expect(entered('SUM(T[@#Data])')).toBe('unexpected-character');
  const text = 'T[@Qty]+' + '1'.repeat(MAX_FORMULA_LENGTH - 8);
  expect(entered(text)).toBe('too-long');
});

test('a read and a move keep the text of the file', () => {
  const text = 'T[@Qty]*A1';
  expect(normalizeFormula(text)).toEqual({ ok: true, text });
  expect(moveFormula(text, { rows: 1, cols: 0 })).toEqual({ ok: true, text: 'T[@Qty]*A2' });
});
