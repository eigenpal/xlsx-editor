// The characters of typed formula text (`formula/name-characters.ts`): a character that can only be
// in quoted text never reaches `x:f` (ECMA-376 Part 1, 18.3.1.40), and each name, sheet, table, text
// and error literal that the workbook can hold still does (18.17.2.1 to 18.17.2.5).

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readFormulaInput } from '../formula/format.ts';
import { formulaSymbolAt } from '../formula/name-characters.ts';
import { formulaScope, type FormulaScope } from '../formula/references.ts';
import { readXlsx, xmlPartOf } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const BRANCH =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Fallback><definedName name="Old£">Data!$A$1</definedName></mc:Fallback></mc:AlternateContent>';
const BOOK: FixtureWorkbook = {
  sheets: [
    { name: 'Data', rows: row(1, [c('A1', 1), c('B1', 7, { f: 'A1×2' })]) },
    { name: 'Q1€', rows: '' },
    { name: 'Q2€', rows: '' },
  ],
  definedNames:
    '<definedName name="Cost€">Data!$A$1</definedName>' +
    '<definedName name="Is.it?">Data!$A$1</definedName>' +
    '<definedName name="A\\B">Data!$A$1</definedName>' +
    BRANCH,
};

const open = () => {
  const read = readXlsx(buildXlsx(BOOK));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return new WorkbookDocumentStore(read.pkg);
};
const scope: FormulaScope = {
  ...formulaScope(open().package),
  externals: 1,
  tables: new Set(['COSTS€', 'SALES']),
};
const xml = (store: WorkbookDocumentStore) => serializeXmlPart(xmlPartOf(store.package, SHEET)!);
const write = (store: WorkbookDocumentStore, text: string) =>
  store.transact([
    { op: 'setCellValue', sheet: 'Data', ref: 'C1', value: { type: 'formula', text } },
  ]);

/** Each text, and the character that is refused. */
const REFUSED = [
  ['A1×B1', '×'],
  ['A1÷2', '÷'],
  ['$A1+£5', '£'],
  ['A1–B1', '–'],
  ['A1−B1', '−'],
  ['A1€', '€'],
  ['A1?2', '?'],
  ['A1\\2', '\\'],
  ['A1²', '²'],
  ['A1·B1', '·'],
  ['A1≤B1', '≤'],
  ['A1，B1', '，'],
  ['“Kitchen”', '“'],
  ['‘Data’!A1', '‘'],
  ['A1*2😀', '😀'],
  ['SUM(A1,\u00a0B1)', '\u00a0'],
  ['A1\u200b', '\u200b'],
  ['A1+\ufeffB1', '\ufeff'],
  ['A1×Data!B1', '×'],
  ['A1×(B1+1)', '×'],
  ['SUM(A1:B1)×2', '×'],
  ['2×B1', '×'],
  ['SUM(A1×B1', '×'],
  ['Cost€×2', '€'],
  ['Sales[Net]×2', '×'],
  ['Other€[Net]', '€'],
  ['IF(A1="×",“a”,1)', '“'],
  ['SUMIF(A1:A9,“Kitchen waste”,B1:B9)', '“'],
] as const;

/** Text that is not refused for its characters. */
const KEPT = [
  '"×÷ “quoted” £5 – ?"',
  '"say ""5×5"""&A1',
  'Cost€*2',
  'cOST€+Is.it?',
  'A\\B+\\Total',
  'Old£',
  'Größe+Été_2+Цена+価格+القيمة+मूल्य+ราคา',
  'データ・表+col·lecció',
  'می\u200cخواهم',
  "'Q1€'!A1+Q1€!A1",
  'SUM(Q1€:Q2€!A1)',
  "'It''s 5×5'!A1",
  'Costs€[Net €]+Sales[[#Totals],[Qty × price]]+[@[a×b]]',
  "Sales[a'[×']]",
  '[1]Q1×!A1+[1]Q1×:Q2×!A1',
  'IF(A1=#NAME?,#name?,#N/A)',
  '_xlfn.XLOOKUP(A1,A:A,B:B)',
  'SUM($A$1:B2)%^2<>-1',
];

describe('the characters of a typed formula', () => {
  for (const [text, character] of REFUSED)
    test(`${JSON.stringify(text)} is not stored`, () => {
      expect(String.fromCodePoint(text.codePointAt(formulaSymbolAt(text, scope))!)).toBe(character);
      expect(readFormulaInput(text, scope).ok).toBe(false);
      const store = open();
      const before = xml(store);
      const r = write(store, text);
      expect(r.ok ? null : r.rejection.code).toBe('unreadable-formula');
      expect([xml(store), store.canUndo]).toEqual([before, false]);
    });

  for (const text of KEPT)
    test(`${JSON.stringify(text)} has no wrong character`, () => {
      expect(formulaSymbolAt(text, scope)).toBe(-1);
    });

  test('names, sheets and text of the workbook are stored as typed', () => {
    for (const text of [
      '"5×5"',
      'Cost€*2',
      'Is.it?+A\\B',
      'Old£',
      'Größe+価格',
      "'Q1€'!A1",
      'Q1€!A1',
      'SUM(Q1€:Q2€!A1)',
      'IFERROR(A1,#NAME?)',
    ]) {
      const store = open();
      expect([text, write(store, text).ok]).toEqual([text, true]);
      expect(xml(store)).toContain(
        `<f>${text.replaceAll('"', '&quot;').replaceAll("'", '&apos;')}</f>`
      );
    }
  });

  test('a formula that the file already holds stays through another edit and a save', () => {
    const store = open();
    expect(write(store, 'A1*3').ok).toBe(true);
    const read = readXlsx(saveXlsx(store.package));
    if (!read.ok) throw new Error('reopen');
    const saved = serializeXmlPart(xmlPartOf(read.pkg, SHEET)!);
    expect(saved).toContain('<f>A1×2</f>');
    expect(saved).toContain('<f>A1*3</f>');
  });

  test('a name of only some readers is found in the workbook', () => {
    expect([...formulaScope(open().package).wrapped!]).toEqual(['OLD£']);
  });
});
