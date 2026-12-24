// The functions that a wrong name can stand for (`formula-corrections.ts`), and their rows in the
// list of an open formula. ECMA-376 Part 1, 18.17.2.4 and 18.17.7 give the names of the functions,
// and 18.17.2.5 says that another name can stand for a value. So the list asks, and only the user
// chooses.
import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { PREDEFINED_FUNCTIONS } from '../../store/formula/predefined-functions.generated.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import type { EditTarget } from '../editing-host.ts';
import { formulaChoices } from '../formula-choices.ts';
import { functionCorrections } from '../formula-corrections.ts';
import { FormulaNames } from '../formula-names.ts';
import { formulaCorrections, formulaSuggestions, unfinishedCallAt } from '../formula-suggest.ts';
import {
  D1,
  OTHER,
  SHEET,
  active,
  caret,
  chosen,
  content,
  destroyEditors,
  draft,
  key,
  open,
  options,
  type,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

describe('functionCorrections', () => {
  test('one slip gives the function', () => {
    for (const [typed, name] of [
      ['AVERGE', 'AVERAGE'],
      ['averagee', 'AVERAGE'],
      ['AVREAGE', 'AVERAGE'],
      ['VLOKUP', 'VLOOKUP'],
      ['SUMM', 'SUM'],
      ['smu', 'SUM'],
      ['usm', 'SUM'],
      ['mxa', 'MAX'],
      ['conut', 'COUNT'],
      ['COUNTTIF', 'COUNTIF'],
      ['ROUMD', 'ROUND'],
      ['SUMFI', 'SUMIF'],
    ] as const)
      expect([typed, functionCorrections(typed)]).toEqual([typed, [name]]);
    expect(functionCorrections('MODA')).toEqual(['MODE']);
  });

  test('only TOTAL and ADD are other words for a function', () => {
    expect(functionCorrections('total')).toEqual(['SUM']);
    expect(functionCorrections('Add')).toEqual(['SUM']);
    for (const typed of ['TOTALS', 'ADDS', 'ADDITION', 'AVG', 'MEAN', 'PLUS', 'SUBTRACT'])
      expect([typed, functionCorrections(typed)]).toEqual([typed, []]);
  });

  test('a function, another function and an unclear name give none', () => {
    for (const name of PREDEFINED_FUNCTIONS) expect(functionCorrections(name)).toEqual([]);
    for (const typed of [
      ...[
        'ACOT',
        'ACOTH',
        'COMBINA',
        'COTH',
        'DAYS',
        'IFNA',
        'IFS',
        'PDURATION',
        'SORT',
        'XLOOKUP',
      ],
      ...['XMATCH', 'LARGO', 'MEDIA', 'RATA', 'REST', 'SUMA', 'SUMME'],
      // Two slips, a short name, a digit or a full stop, and characters of no function name.
      ...[
        'AVRGE',
        'SUM',
        'MUS',
        'SU',
        'SIM',
        'S7U',
        'IG',
        'S',
        '',
        'LOG1',
        'LOG100',
        'STDEV.P',
        'SUM_M',
        '\u017Fumm',
        'SUMMÉ',
      ],
      ...['__proto__', 'constructor', 'S'.repeat(8000)],
    ])
      expect([typed, functionCorrections(typed)]).toEqual([typed, []]);
  });

  test('with more letters to come, the start of a function is no error', () => {
    for (const typed of ['TREN', 'COUN', 'AREA', 'DEVS'])
      expect([typed, functionCorrections(typed, true)]).toEqual([typed, []]);
    expect(functionCorrections('TREN')).toEqual(['TREND']);
    // `ADDRESS` starts with this word.
    expect(functionCorrections('ADD', true)).toEqual(['SUM']);
    // IMD starts IMDIV. Keep that match while the user types.
    expect(functionCorrections('IMD', true)).toEqual([]);
    expect(functionCorrections('IMD')).toEqual(['MID']);
  });

  test('the names stay few for each name of the catalog with one slip', () => {
    for (const name of PREDEFINED_FUNCTIONS)
      for (let i = 0; i <= name.length; i += 1)
        for (const typed of [
          name.slice(0, i) + name.slice(i + 1),
          `${name.slice(0, i)}E${name.slice(i)}`,
        ])
          expect(functionCorrections(typed).length).toBeLessThanOrEqual(8);
  });
});

describe('formulaCorrections', () => {
  /** The drafts after each choice for the caret `|`, with `|` at the new caret. */
  const after = (text: string): string[] => {
    const at = text.indexOf('|');
    const draft = text.slice(0, at) + text.slice(at + 1);
    return formulaCorrections(draft, at, at).map(
      (choice) => `${choice.text.slice(0, choice.caret)}|${choice.text.slice(choice.caret)}`
    );
  };

  test('a choice replaces the name, and no other text', () => {
    for (const [text, result] of [
      ['=AVERGE|', '=AVERAGE(|'],
      ['=aver|ge', '=AVERAGE(|'],
      ['=IF(B2>0,VLOKUP|', '=IF(B2>0,VLOOKUP(|'],
      ['=ROUND(total|,2)', '=ROUND(SUM(|,2)'],
      ['=-add|*2', '=-SUM(|*2'],
      ['=SUMM|(B1:B3)+Rate', '=SUM(|B1:B3)+Rate'],
      ['=smu|(E5:E14)', '=SUM(|E5:E14)'],
      ["='My, sheet'!A1+conut|", "='My, sheet'!A1+COUNT(|"],
    ] as const)
      expect([text, after(text)]).toEqual([text, [result]]);
  });

  test('text, addresses, sheets and arrays have none', () => {
    for (const text of [
      '="SUMM|',
      '="a"&"total|"',
      'SUMM|',
      "='SUMM|",
      '=SUMM|!A1',
      '=Other!SUMM|',
      '=SUMM|[Amount]',
      '=Table1[total|]',
      '=A1:SUMM|',
      '=SUMM|:B2',
      '=SUMM| (B1)',
      '={SUMM|}',
      '=SUMM1|',
      '=SUMM1|(1)',
      '=1SUMM|',
      '=SUMM(B1|',
      '=SUMM(|',
    ])
      expect([text, after(text)]).toEqual([text, []]);
    expect(formulaCorrections('=SUMM', 1, 5)).toEqual([]);
    expect(after(`=${'1+'.repeat(4093)}VLOKUP|`)).toEqual([]);
  });

  test('a name with a correction is not the start of a function', () => {
    for (const text of ['=AVERGE', '=SUMM', '=total', '=add']) {
      expect(formulaSuggestions(text, text.length, text.length)).toEqual([]);
      expect(unfinishedCallAt(text, text.length)).toBeNull();
    }
  });
});

for (const where of ['cell', 'bar'] as const) {
  const commits = (m: Mounted & { field: HTMLTextAreaElement }, accept: string) => {
    const event = key(m.field, accept);
    if (where === 'bar') {
      // The adapter commits with a key that the list leaves alone.
      expect(event.defaultPrevented).toBe(false);
      expect(m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down').ok).toBe(true);
    }
    expect(m.editor.snapshot().editing).toBe(false);
  };
  const names = (m: Mounted) =>
    options(m).map((row) => row.querySelector('.xlsx-formula-menu-name')?.textContent);

  describe(`a correction in the ${where}`, () => {
    for (const accept of ['Tab', 'Enter'])
      for (const [typed, name] of [
        ['=AVERGE', 'AVERAGE'],
        ['=B2+total', 'SUM'],
        ['=smu', 'SUM'],
      ] as const) {
        test(`${accept} commits ${typed} as typed, with no choice`, async () => {
          const m = await open(where, typed);
          expect([names(m), chosen(m)]).toEqual([[name], undefined]);
          expect(m.field.hasAttribute('aria-activedescendant')).toBe(false);
          commits(m, accept);
          expect(content(m, 'D1')).toBe(typed);
        });

        test(`Down and ${accept} take ${name} for ${typed}, and one undo brings it back`, async () => {
          const m = await open(where, typed);
          expect(key(m.field, 'ArrowDown').defaultPrevented).toBe(true);
          expect(chosen(m)).toBe(name);
          expect(draft(m)).toBe(typed);
          expect(key(m.field, accept).defaultPrevented).toBe(true);
          const call = `${typed.replace(/[A-Za-z]+$/, '')}${name}(`;
          expect([draft(m), caret(m.field)]).toEqual([call, [call.length, call.length]]);
          key(m.field, 'z', { ctrlKey: true });
          expect(draft(m)).toBe(typed);
          key(m.field, 'z', { ctrlKey: true, shiftKey: true });
          type(m.field, 'B1:B3)');
          commits(m, accept);
          expect(content(m, 'D1')).toBe(`${call}B1:B3)`);
        });
      }

    test('a defined name with letters in another order gets no correction', async () => {
      const m = await open(where, '=smu', {
        definedNames: '<definedName name="SmU" hidden="1">Costs!$B$2</definedName>',
      });
      expect([names(m), draft(m)]).toEqual([[], '=smu']);
      commits(m, 'Enter');
      expect(content(m, 'D1')).toBe('=smu');
    });

    test('a nested name keeps the call around it', async () => {
      const m = await open(where, '=IF(B2>0,VLOKUP');
      expect(names(m)).toEqual(['VLOOKUP']);
      key(m.field, 'ArrowUp');
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=IF(B2>0,VLOOKUP(');
      expect(active(m)).toEqual(D1);
    });

    test('Escape closes the rows and keeps the text, and a letter ends a move to a row', async () => {
      const m = await open(where, '=conut');
      key(m.field, 'ArrowDown');
      key(m.field, 'Escape');
      expect([names(m), draft(m)]).toEqual([[], '=conut']);
      const next = await open(where, '=B1+SUMM');
      key(next.field, 'ArrowDown');
      expect(chosen(next)).toBe('SUM');
      type(next.field, 'a');
      expect(names(next)).toEqual([]);
      next.field.setSelectionRange(8, 9);
      type(next.field, '(');
      expect(names(next)).toEqual([]);
    });

    test('a sheet that the name starts stays first, and a whole sheet name stands alone', async () => {
      const sheets = [SHEET, { ...OTHER, name: 'Totals' }, { ...OTHER, name: 'Summary' }];
      const m = await open(where, '=total', { sheets });
      expect([names(m), chosen(m)]).toEqual([['Totals', 'SUM'], 'Totals']);
      key(m.field, 'ArrowDown');
      expect(chosen(m)).toBe('SUM');
      type(m.field, 's');
      expect([names(m), chosen(m)]).toEqual([['Totals'], 'Totals']);
      expect(names(await open(where, '=summ', { sheets }))).toEqual(['Summary', 'SUM']);
      const whole = await open(where, '=total', { sheets: [SHEET, { ...OTHER, name: 'Total' }] });
      expect(names(whole)).toEqual(['Total']);
    });

    test('a name of the workbook in any scope is no error', async () => {
      const name = (attrs: string, text = 'Costs!$B$2') =>
        `<definedName name="Total"${attrs}>${text}</definedName>`;
      for (const [definedNames, rows] of [
        [name(''), []],
        [name(' localSheetId="0"'), []],
        [name(' localSheetId="1"'), []],
        [name(' hidden="1"'), []],
        [name('', '94.15'), []],
        ['<definedName name="TotalCost">Costs!$B$2</definedName>', ['TotalCost', 'SUM']],
      ] as const) {
        const m = await open(where, '=total', { definedNames });
        expect([definedNames, names(m).filter((row) => row !== 'Total')]).toEqual([
          definedNames,
          [...rows],
        ]);
        m.editor.cancelEdit();
      }
      // Tab takes the listed name, never the function.
      const m = await open(where, '=total', { definedNames: name('') });
      commits(m, 'Enter');
      expect(content(m, 'D1')?.toLowerCase()).toBe('=total');
    });
  });
}

test('a press takes a correction, and a refused call names it', async () => {
  const bar = await open('bar', '=B1*add');
  const row = options(bar)[0]!;
  row.dispatchEvent(
    new (bar.doc.defaultView as unknown as typeof globalThis).MouseEvent('click', {
      bubbles: true,
      cancelable: true,
    })
  );
  expect(draft(bar)).toBe('=B1*SUM(');
  for (const [text, name] of [
    ['=AVERGE(B1:B2)', 'AVERAGE'],
    ['=SMU(B1:B2)', 'SUM'],
    ['=IF(B1>0,VLOKUP(B1,B1:C6,2),0)', 'VLOOKUP'],
    ['=total(B1:B3)', 'SUM'],
    ['=ADD(B1,B2)', 'SUM'],
  ] as const) {
    const m = await open('cell', text);
    const result = m.editor.commitEdit();
    expect([draft(m), result.ok]).toEqual([text, false]);
    if (!result.ok) expect(result.refusal).toMatchObject({ suggestedFunction: name });
  }
});

test('the name of a table is no error', () => {
  const table =
    '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Total" ' +
    'displayName="Total" ref="B1:B2"><tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns></table>';
  const kind = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
  const rows = (part: string) => {
    const opened = readXlsx(
      buildXlsx({
        sheets: [SHEET],
        extraParts: [['xl/tables/table1.xml', kind, new TextEncoder().encode(part)]],
      })
    );
    if (!opened.ok) throw new Error('The workbook did not open');
    const { pkg } = opened;
    const target = { pkg, index: workbookIndex(pkg)!, sheet: 0 } as EditTarget;
    const at = { text: '=total', start: 6, end: 6 };
    return formulaChoices(new FormulaNames(), at, { target, home: null }).map(({ name }) => name);
  };
  expect(rows(table)).toEqual([]);
  expect(rows(table.replaceAll('"Total"', '"Costs"'))).toEqual(['SUM']);
});
