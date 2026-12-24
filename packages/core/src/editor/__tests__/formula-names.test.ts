// Completion of sheet names and defined names in a formula draft (`formula-names.ts`). A draft
// marks its caret with `|`.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureSheet,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  MAX_FORMULA_LENGTH,
  readFormulaInput,
  readXlsx,
  workbookIndex,
} from '../../store/index.ts';
import { formulaScope } from '../../store/formula/references.ts';
import { FormulaNames, MAX_NAME_CHOICES, type FormulaNameSource } from '../formula-names.ts';

type SheetSpec = string | Pick<FixtureSheet, 'name' | 'state'>;

/** A workbook with the sheets and the `x:definedName` elements, edited on the sheet `sheet`. */
function book(
  sheets: readonly SheetSpec[],
  definedNames = '',
  sheet = 0,
  extraParts: FixtureWorkbook['extraParts'] = []
): FormulaNameSource {
  const bytes = buildXlsx({
    sheets: sheets.map((s) => ({
      ...(typeof s === 'string' ? { name: s } : s),
      rows: row(1, [c('A1', 'cell text')]),
    })),
    ...(definedNames ? { definedNames } : {}),
    extraParts,
  });
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the fixture did not open');
  return { pkg: read.pkg, index: workbookIndex(read.pkg)!, sheet };
}

const defined = (name: string, text = 'Data!$B$2', attrs = ''): string =>
  `<definedName name="${name}"${attrs ? ` ${attrs}` : ''}>${text}</definedName>`;

function suggest(source: FormulaNameSource, draft: string, names = new FormulaNames()) {
  const caret = draft.indexOf('|');
  if (caret < 0) throw new Error(`no caret in ${draft}`);
  return names.suggest(draft.slice(0, caret) + draft.slice(caret + 1), caret, caret, source) ?? [];
}

/** The drafts after each choice, with `|` at the caret. */
const drafts = (source: FormulaNameSource, draft: string): string[] =>
  suggest(source, draft).map((s) => `${s.text.slice(0, s.caret)}|${s.text.slice(s.caret)}`);
const names = (source: FormulaNameSource, draft: string): string[] =>
  suggest(source, draft).map((s) => s.name);

const STAFF = book(
  [
    'Data',
    'Payroll',
    'Kitchen Wages',
    "Owner's Bonus",
    'R&D',
    { name: 'Payments', state: 'hidden' },
    { name: 'Paychecks', state: 'veryHidden' },
    'Q1 Sales',
    'Kit (2)',
  ],
  defined('TaxRate') +
    defined('TaxTable', "'Kitchen Wages'!$A$1:$C$9") +
    defined('Total', 'Data!A:A')
);

describe('sheet names', () => {
  test('completes a name with its prefix, and keeps the rest of the draft', () => {
    expect(suggest(STAFF, '=SUM(Payr|')).toEqual([
      {
        kind: 'sheet',
        name: 'Payroll',
        text: '=SUM(Payroll!',
        caret: 13,
        scope: 'workbook',
        exact: false,
      },
    ]);
    expect(drafts(STAFF, '=B1+SUM(1, pAYr|)*2')).toEqual(['=B1+SUM(1, Payroll!|)*2']);
    expect(drafts(STAFF, '=Pay|r+1')).toEqual(['=Payroll!|+1']);
    expect(suggest(STAFF, '=payroll|')[0]).toMatchObject({ text: '=Payroll!', exact: true });
  });

  test('quotes a name that needs it, and doubles its apostrophe', () => {
    expect(drafts(STAFF, "='Kitchen W|")).toEqual(["='Kitchen Wages'!|"]);
    expect(drafts(STAFF, '=Kitch|')).toEqual(["='Kitchen Wages'!|"]);
    expect(drafts(STAFF, "=SUM('kitchen w|)")).toEqual(["=SUM('Kitchen Wages'!|)"]);
    expect(drafts(STAFF, '=Own|')).toEqual(["='Owner''s Bonus'!|"]);
    expect(drafts(STAFF, "='Owner|")).toEqual(["='Owner''s Bonus'!|"]);
    expect(drafts(STAFF, "='Owner''|")).toEqual(["='Owner''s Bonus'!|"]);
    expect(drafts(STAFF, "='owner''s b|")).toEqual(["='Owner''s Bonus'!|"]);
    // Quotes that the name does not need go away.
    expect(drafts(STAFF, "='Payr|")).toEqual(['=Payroll!|']);
    expect(names(STAFF, "='|")).toEqual([
      'Data',
      'Payroll',
      'Kitchen Wages',
      "Owner's Bonus",
      'R&D',
      'Q1 Sales',
      'Kit (2)',
    ]);
  });

  test('replaces a name that has its apostrophe or its mark already', () => {
    expect(drafts(STAFF, "='Kitchen W|'")).toEqual(["='Kitchen Wages'!|"]);
    expect(drafts(STAFF, "=SUM('Kitchen W|'!B2)")).toEqual(["=SUM('Kitchen Wages'!|B2)"]);
    expect(drafts(STAFF, "='Kit|chen'!B2")).toEqual(["='Kitchen Wages'!|B2"]);
    expect(drafts(STAFF, '=Payr|!B2')).toEqual(['=Payroll!|B2']);
    expect(drafts(STAFF, "=SUM('Pay|,'Kitchen Wages'!B2)")).toEqual([
      "=SUM(Payroll!|,'Kitchen Wages'!B2)",
    ]);
    // A finished prefix.
    for (const draft of ['=Payr|oll!B2', "='Kitchen Wages|'!B2", "='Kitchen Wages'|!B2"])
      expect(names(STAFF, draft)).toEqual([]);
    expect(names(STAFF, "='Owner'|'s")).toEqual([]);
  });

  test('gives nothing when the text after the caret can be the rest of the name', () => {
    for (const draft of ["='Kitchen| Wages", "='R|&D", "='Kit (2|)", "='Kit|chen", '=R|&D'])
      expect(names(STAFF, draft).filter((n) => !n.startsWith('Kitchen'))).toEqual([]);
    expect(names(STAFF, "='Kitchen| Wages")).toEqual([]);
    expect(names(STAFF, "='Kit|chen")).toEqual([]);
  });

  test('never offers a sheet that is hidden or is not a worksheet', () => {
    expect(names(STAFF, '=Payment|')).toEqual([]);
    expect(names(STAFF, "='Paych|")).toEqual([]);
    const other: FormulaNameSource = {
      ...STAFF,
      index: {
        ...STAFF.index,
        sheets: STAFF.index.sheets.map((s) =>
          s.name === 'Payroll' ? { ...s, kind: 'other' as const } : s
        ),
      },
    };
    expect(names(other, '=Payr|')).toEqual([]);
  });

  test('leaves out names that match without case, also a hidden one, and unusable names', () => {
    const source = book([
      'Data',
      'Plan',
      { name: 'PLAN', state: 'hidden' },
      'Caf\u00e9',
      'Cafe\u0301',
      '[1]Remote',
      'Jan:Mar',
      'x_x0041_',
      "Ends'",
      'Planner',
    ]);
    expect(names(source, "='|")).toEqual(['Data', 'Planner']);
    expect(names(source, '=pla|')).toEqual(['Planner']);
  });

  test('writes a prefix that reads as that sheet', () => {
    const sheets = ['Data', 'A1', 'TRUE', 'RC', '2024', "a'b", 'x-y', 'Ünit', '$5', '-1', 'a b'];
    const source = book(sheets);
    const all = suggest(source, "='|").concat(suggest(source, "='a|"), suggest(source, "='-|"));
    expect(new Set(all.map((s) => s.name)).size).toBeGreaterThan(8);
    for (const { text, name } of all) {
      const read = readFormulaInput(`${text.slice(1)}B2`, formulaScope(source.pkg));
      expect([name, read.ok]).toEqual([name, true]);
    }
  });
});

describe('defined names', () => {
  test('completes a name for cells, and says its scope', () => {
    expect(suggest(STAFF, '=B1*taxR|+1')).toEqual([
      {
        kind: 'name',
        name: 'TaxRate',
        text: '=B1*TaxRate+1',
        caret: 11,
        scope: 'workbook',
        exact: false,
      },
    ]);
    expect(names(STAFF, '=SUM(Ta|')).toEqual(['TaxRate', 'TaxTable']);
    expect(names(STAFF, '=To|')).toEqual(['Total']);
    expect(suggest(STAFF, '=TAXRATE|')).toMatchObject([{ text: '=TaxRate', exact: true }]);
    // An apostrophe starts a sheet name.
    expect(names(STAFF, "='Tax|")).toEqual([]);
  });

  test('a name of the edited sheet wins over the workbook name', () => {
    const list =
      defined('Rate') +
      defined('RATE', 'Other!$A$1', 'localSheetId="1"') +
      defined('RateOther', 'Other!$A$1', 'localSheetId="1"') +
      // It hides the workbook name on that sheet, but it is a formula.
      defined('Rates') +
      defined('Rates', 'SUM(Other!$A$1)', 'localSheetId="1"');
    const scopes = (sheet: number) =>
      suggest(book(['Data', 'Other'], list, sheet), '=ra|').map((s) => `${s.name}:${s.scope}`);
    expect(scopes(0)).toEqual(['Rate:workbook', 'Rates:workbook']);
    expect(scopes(1)).toEqual(['RATE:sheet', 'RateOther:sheet']);
  });

  test('leaves out every name that is not for cells of one worksheet here', () => {
    const list = [
      defined('N_formula', 'SUM(Data!$A$1:$A$2)'),
      defined('N_constant', '0.2'),
      defined('N_text', '"secret"'),
      defined('N_external', '[1]Data!$A$1'),
      defined('N_path', "'C:\\books\\[Book.xlsx]Data'!$A$1"),
      defined('N_error', '#REF!'),
      defined('N_lost', 'Gone!$A$1'),
      defined('N_span', 'Data:Other!$A$1'),
      defined('N_two', 'Data!$A$1,Data!$B$1'),
      defined('N_bare', '$A$1'),
      defined('N_alias', 'N_good'),
      defined('N_table', 'Table1[Amount]'),
      defined('N_long', `Data!${' '.repeat(300)}$A$1`),
      defined('N_hidden', undefined, 'hidden="1"'),
      defined('N_function', undefined, 'function="1"'),
      defined('N_procedure', undefined, 'vbProcedure="true"'),
      defined('N_command', undefined, 'xlm="1"'),
      defined('N_twice') + defined('n_TWICE'),
      defined('N_scope', undefined, 'localSheetId="x"'),
      defined('_xlnm.Print_Area', undefined, 'localSheetId="0"'),
      defined('N_escape_x0041_'),
      defined('N good'),
      defined('N\u202egood'),
      defined('N_shown', undefined, 'hidden="0"'),
      defined('N_good'),
    ].join('');
    const source = book(['Data', 'Other'], list);
    expect(names(source, '=N|')).toEqual(['N_good', 'N_shown']);
    expect(names(source, '=_|')).toEqual([]);
  });

  test('leaves out a name that only some readers see, and the name of a table', () => {
    const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const source = book(
      ['Data'],
      defined('Rate') +
        defined('RateCard') +
        `<mc:AlternateContent xmlns:mc="${mc}"><mc:Fallback>${defined('rate')}</mc:Fallback></mc:AlternateContent>` +
        defined('RateTable'),
      0,
      [
        [
          'xl/tables/table1.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
          new TextEncoder().encode(
            '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="ratetable" displayName="ratetable" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns></table>'
          ),
        ],
      ]
    );
    expect([...formulaScope(source.pkg).tables]).toEqual(['RATETABLE']);
    expect(names(source, '=Rat|')).toEqual(['RateCard']);
    const list = new FormulaNames();
    expect(list.suggest('=Rate', 5, 5, source)).toBeNull();
    expect(list.suggest('=RateTable', 10, 10, source)).toBeNull();
  });

  test('has no text of a name or a cell in a choice', () => {
    const source = book(
      ['Data', { name: 'Lists', state: 'hidden' }],
      defined('Region', 'Lists!$A$1')
    );
    // The name itself is not hidden, so it is offered without the sheet that it is on.
    const [choice] = suggest(source, '=Reg|');
    expect(choice).toMatchObject({ name: 'Region', text: '=Region' });
    expect(JSON.stringify(choice)).not.toMatch(/Lists|\$A|cell text/);
  });
});

describe('where nothing is offered', () => {
  test('in text, addresses, brackets, arrays and calls', () => {
    const source = book(['Data', 'Tax 2024', 'Q1 Sales'], defined('TaxRate') + defined('TrueUp'));
    for (const draft of [
      'Ta|',
      '=|',
      '|=Ta',
      '=|Ta',
      '="Ta|',
      '="Ta|"',
      '="it\'s \'Ta|"',
      '=Q1|',
      '=$Q$1|',
      '=A1:Ta|',
      "=A1:'Ta|",
      '=Ta|:B2',
      '=1Ta|',
      '=2|',
      '=true|',
      '=#N/Ta|',
      '=Data!Ta|',
      "='Data'!Ta|",
      '=Book.xlsx!Ta|',
      '=[1]Da|',
      '=[Book.xlsx]Da|',
      "='[Book.xlsx]Da|",
      "='C:\\books\\[Book.xlsx]Da|",
      "='https://example.com/[Book.xlsx]Da|",
      '=Table1[Ta|',
      "=Table1['Ta|",
      '=Table1[[#Headers],[Ta|]]',
      '=Ta|[Amount]',
      '=[@Ta|',
      '={Ta|',
      '={1,Ta|}',
      "=SUM({1,'Ta|",
      '=Ta|(1)',
      '=Ta| (A1)',
      '=B2 Ta|',
      '=SUM(B2)Ta|',
      '=50%Ta|',
      '=B2,Ta|',
      '=SUM(B2))+Ta|',
    ])
      expect([draft, names(source, draft)]).toEqual([draft, []]);
    for (const draft of ['=SUM(B2,Ta|', '=-Ta|', '=B2<>Ta|', '=SUM( \n Ta|', '=(B2,Ta|', '=2^Ta|'])
      expect([draft, names(source, draft)]).toEqual([draft, ['TaxRate', 'Tax 2024']]);
  });

  test('a complete name before a parenthesis also stops the function suggestions', () => {
    const source = book(
      ['Data'],
      defined('Mi') + defined('Co', '2') + defined('Av', 'Data!$A$1', 'hidden="1"') + defined('Min')
    );
    const run = (text: string, caret: number) =>
      new FormulaNames().suggest(text, caret, caret, source);
    for (const name of ['Mi', 'mI', 'Co', 'Av']) expect(run(`=${name}(B2)`, 3)).toBeNull();
    expect(run('=1+Mi(B2)', 4)).toBeNull();
    // A predefined function is a call, and a part of a name can be the start of a function.
    for (const [text, caret] of [
      ['=Min(B2)', 4],
      ['=M(B2)', 2],
      ['=Data!Mi(B2)', 8],
    ] as const)
      expect(run(text, caret)).toEqual([]);
  });

  test('for a selection, a bad caret, and text over the limit', () => {
    const run = (text: string, start: number, end = start) =>
      new FormulaNames().suggest(text, start, end, STAFF);
    expect(run('=TaxR', 2, 5)).toEqual([]);
    for (const caret of [-1, 0, 1, 1.5, 6, NaN]) expect(run('=TaxR', caret)).toEqual([]);
    const fill = (length: number) => `="${'x'.repeat(length - 8)}"&TaxR`;
    const fits = fill(MAX_FORMULA_LENGTH - 2);
    expect(run(fits, fits.length)).toHaveLength(1);
    // The draft is short enough, but the choice is not.
    const full = fill(MAX_FORMULA_LENGTH);
    expect(run(full, full.length)).toEqual([]);
    const over = fill(MAX_FORMULA_LENGTH + 1);
    expect(run(over, over.length)).toEqual([]);
  });
});

describe('bounds', () => {
  const many = book(
    Array.from({ length: 20 }, (_, i) => `Rate sheet ${i}`),
    Array.from({ length: 20 }, (_, i) => defined(`Rate_${i + 10}`, "'Rate sheet 0'!$A$1")).join('')
  );

  test('gives at most eight choices, with room for both kinds', () => {
    const found = suggest(many, '=Ra|');
    expect(found).toHaveLength(MAX_NAME_CHOICES);
    expect(found.map((s) => s.kind).join(' ')).toBe('name name name name sheet sheet sheet sheet');
    expect(suggest(many, "='Rate|")).toHaveLength(MAX_NAME_CHOICES);
    expect(names(many, "='Rate sheet 1|").slice(0, 2)).toEqual(['Rate sheet 1', 'Rate sheet 10']);
  });

  test('reads the workbook once, not for each key, and again for another sheet or package', () => {
    let reads = 0;
    const more = (run: () => void): boolean => {
      const before = reads;
      run();
      return reads > before;
    };
    const index = Object.defineProperty({ ...many.index }, 'sheets', {
      get: () => ((reads += 1), many.index.sheets),
    });
    const source = { ...many, index };
    const held = new FormulaNames();
    const read = (draft: string, from: FormulaNameSource = source) =>
      more(() => suggest(from, draft, held));
    // Text that takes no name reads nothing.
    expect(read('="Ra|')).toBe(false);
    expect(read('=R|')).toBe(true);
    for (const draft of ['=Ra|', '=Rat|', "='Rate s|", '=SUM(Rate_1|', '=X|'])
      expect(read(draft)).toBe(false);
    const other = { ...source, sheet: 1 };
    expect([read('=Ra|', other), read('=Rat|', other)]).toEqual([true, false]);
    const edited = { ...other, pkg: { ...many.pkg } };
    expect([read('=Ra|', edited), read('=Rat|', edited)]).toEqual([true, false]);
    held.clear();
    expect(read('=Ra|', edited)).toBe(true);
  });

  test('a long draft and a long list stay fast, and too many names give none', () => {
    const list = (count: number) =>
      Array.from({ length: count }, (_, i) => defined(`Rate_${i}`, 'Data!$A$1:$XFD$1048576')).join(
        ''
      );
    const big = book(['Data', 'Rates'], list(10_000));
    const held = new FormulaNames();
    expect(suggest(big, '=Rate_9999|', held)).toMatchObject([{ name: 'Rate_9999' }]);
    const text = `=${"'".repeat(4000)}${' '.repeat(4000)}+Rate`;
    const start = performance.now();
    for (let i = 0; i < 50; i += 1) {
      held.suggest(text, text.length, text.length, big);
      held.suggest(`=${' '.repeat(8000)}Rate`, 8005, 8005, big);
    }
    expect(performance.now() - start).toBeLessThan(2000);
    expect(names(book(['Data', 'Rates'], list(10_001)), '=Rate|')).toEqual(['Rates']);
  });
});
