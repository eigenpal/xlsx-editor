// The copied text of a date: a shown date with a four-digit year first copies as shown; any
// other date copies its ISO 8601 edit text, so a plain-text paste into any cell of any workbook
// stores the same day (`copiedDateText`).

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { strFromU8, unzipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { exportCellText } from '../clipboard.ts';
import { readCellEntry } from '../cell-input.ts';
import { copiedDateText } from '../typed-forms.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';
import { EN_US, formatValue, type NumberLocale } from '../../cascade/index.ts';

const DE: NumberLocale = { decimal: ',', group: '.', builtins: { 14: 'dd.mm.yyyy' } };

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

/** A day-first locale with `/`. */
const GB: NumberLocale = { ...EN_US, builtins: { 14: 'dd/mm/yyyy' } };

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function mount(bytes: Uint8Array, locale?: NumberLocale) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(bytes);
  if (locale) viewer.setNumberLocale(locale);
  flushEditor(viewer);
  return viewer;
}

/** A1 holds 1; A2 holds serial 49461 (2035-06-01) with format 14. */
const book = () =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows: row(1, [c('A1', 1)]) + '<row r="2"><c r="A2" s="1"><v>49461</v></c></row>',
      },
    ],
    styles: {
      cellXfs: [
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
  });

/** The saved `x:v` of `ref`, or undefined for a cell with no number. */
function savedValue(bytes: Uint8Array, ref: string): string | undefined {
  const sheet = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
  const cell = new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(sheet)?.[0] ?? '';
  return cell.includes('t="s"') ? undefined : /<v>([^<]*)<\/v>/.exec(cell)?.[1];
}

/** Type `entry` in B1, copy it, and paste the plain text into B1 of another workbook. */
async function roundTrip(entry: string, locale?: NumberLocale) {
  const from = await mount(book(), locale);
  from.select({ row: 0, col: 1 });
  expect(from.enterValue(entry)).toEqual({ ok: true });
  const out = from.copy();
  if (!out.ok) throw new Error(out.refusal.code);
  const to = await mount(book(), locale);
  to.select({ row: 0, col: 1 });
  expect(to.paste({ text: out.content.text }).ok).toBe(true);
  return {
    text: out.content.text,
    stored: savedValue(from.save()!, 'B1'),
    pasted: savedValue(to.save()!, 'B1'),
  };
}

describe('copied date text', () => {
  test('a date copies as ISO 8601, and a time as shown', async () => {
    const out = await roundTrip('2026-11-12');
    expect(out.text).toBe('2026-11-12');
    expect(out.pasted).toBe(out.stored);
    expect((await roundTrip('13:45')).text).toBe('13:45');
    expect((await roundTrip('36:00')).text).toBe('36:00');
  });

  test('a day and a month with no year copies its ISO 8601 date', async () => {
    for (const locale of [undefined, GB]) {
      const out = await roundTrip(locale ? '2/1' : '1/2', locale);
      expect(out.text).toMatch(/^\d{4}-01-02$/);
      expect(out.stored).toBeDefined();
      expect(out.pasted).toBe(out.stored);
    }
  });

  test('a two-digit year outside 1930 to 2029 copies its ISO 8601 date', async () => {
    for (const [entry, text] of [
      ['2035-06-01', '2035-06-01'],
      ['1925-06-01', '1925-06-01'],
      ['2045-01-01 9:00', '2045-01-01 9:00'],
    ] as const) {
      const out = await roundTrip(entry);
      expect(out.text).toBe(text);
      expect(out.pasted).toBe(out.stored);
    }
  });

  test('a date that the workbook holds copies the same way', async () => {
    const from = await mount(book());
    from.select({ row: 1, col: 0 });
    const out = from.copy();
    if (!out.ok) throw new Error(out.refusal.code);
    expect(out.content.text).toBe('2035-06-01');
  });

  test('copiedDateText keeps a shown date only when no locale or cell reads another day', () => {
    const copy = (shown: string, code: string, locale = EN_US, value = 46361) =>
      copiedDateText(shown, value, code, locale, false);
    for (const locale of [EN_US, GB]) {
      expect(copy('12-05-26', 'mm-dd-yy', locale)).toBe('2026-12-05');
      expect(copy('05/12/2026', 'dd/mm/yyyy', locale)).toBe('2026-12-05');
      expect(copy('26/12/05', 'yy/mm/dd', locale)).toBe('2026-12-05');
      expect(copy('2026/05/12', 'yyyy/dd/mm', locale)).toBe('2026-12-05');
      expect(copy('05/12', 'dd/mm', locale)).toBe('2026-12-05');
      expect(copy('2026-12-05', 'yyyy-mm-dd', locale)).toBe('2026-12-05');
      expect(copy('2026/12/5', 'yyyy/m/d', locale)).toBe('2026/12/5');
      // The day and the month are equal, but a column copies in one form.
      expect(copy('05/05/2026', 'dd/mm/yyyy', locale, 46147)).toBe('2026-05-05');
      expect(copy('05/12/2026 6:00 PM', 'dd/mm/yyyy h:mm AM/PM', locale, 46361.75)).toBe(
        '2026-12-05 18:00'
      );
    }
    expect(copiedDateText('05/12/2026', 46361 - 1462, 'dd/mm/yyyy', EN_US, true)).toBe(
      '2026-12-05'
    );
  });

  test('copiedDateText reads the section that shows the value', () => {
    const copy = (shown: string, value: number, code: string) =>
      copiedDateText(shown, value, code, EN_US, false);
    for (const code of [
      '[=0]"-";mm/dd/yyyy',
      '[=0]"";mm/dd/yyyy',
      '[<1]hh:mm;mm/dd/yyyy',
      '[>=1]mm/dd/yyyy;hh:mm',
      '[<100]0;[<1000]0.0;mm/dd/yyyy',
      'mm/dd/yyyy;;',
      'mm/dd/yyyy;-0;"-";@',
      '[Red][=0]"-";[$-409]mm/dd/yyyy',
    ])
      expect([code, copy('12/05/2026', 46361, code)]).toEqual([code, '2026-12-05']);
    // The section shows no date, so the shown text stays.
    expect(copy('-', 0, '[=0]"-";mm/dd/yyyy')).toBe('-');
    expect(copy('', 0, 'mm/dd/yyyy;;')).toBe('');
    expect(copy('12:00', 0.5, '[<1]hh:mm;mm/dd/yyyy')).toBe('12:00');
    expect(copy('12:00', 0.5, '[>=1]mm/dd/yyyy;hh:mm')).toBe('12:00');
    expect(copy('36:00', 1.5, '[<2][h]:mm;mm/dd/yyyy')).toBe('36:00');
    expect(copy('5', 5, '[<100]0;mm/dd/yyyy')).toBe('5');
    expect(copy('-5', -5, 'mm/dd/yyyy;-0')).toBe('-5');
  });

  /** The text that a cell shows, and the text that it copies. */
  const shownAndCopied = (value: number, code: string, locale = EN_US, date1904 = false) => {
    const { text } = formatValue(value, code, { locale, date1904 });
    return [text, copiedDateText(text, value, code, locale, date1904)];
  };

  test('a negative number in a date format keeps its sign', () => {
    for (const date1904 of [false, true]) {
      const pair = (value: number, code: string, locale = EN_US) =>
        shownAndCopied(value, code, locale, date1904);
      for (const code of ['m/d/yyyy;@', 'hh:mm;@', '[h]:mm;@', 'dd/mm/yyyy;0', '[<0]0;dd/mm/yyyy'])
        expect([code, ...pair(-5, code)]).toEqual([code, '5', '-5']);
      expect(pair(-5.25, 'dd/mm/yyyy;"x"@')).toEqual(['x5.25', '-5.25']);
      expect(pair(-5.25, 'm/d/yyyy;@', DE)).toEqual(['5,25', '-5,25']);
      // A date or time section cannot show it (`####`), or shows the date of the number 5.
      for (const code of ['dd/mm/yyyy', 'hh:mm', '[h]:mm', '[=0]"-";mm/dd/yyyy'])
        expect([code, ...pair(-5, code)]).toEqual([code, '', '-5']);
      expect(pair(-5, 'dd/mm/yyyy;dd/mm/yyyy')[1]).toBe('-5');
      // The shown text has the sign.
      expect(pair(-5, 'dd/mm/yyyy;-0')).toEqual(['-5', '-5']);
      expect(pair(-5, 'dd/mm/yyyy;(0.0)')).toEqual(['(5.0)', '(5.0)']);
      expect(pair(-1234.5, '[<1000]#,##0.00;dd/mm/yyyy')).toEqual(['-1,234.50', '-1,234.50']);
    }
  });

  test('a negative date or time gives its value, also when the format shows its sign', () => {
    const shown: Record<string, string> = {
      '[h]:mm;-[h]:mm': '-27:00',
      '[h]:mm;[Red]-[h]:mm': '-27:00',
      '[h]:mm;([h]:mm)': '(27:00)',
      'hh:mm;-hh:mm': '-03:00',
      '[<0]-hh:mm;hh:mm': '-03:00',
      'hh:mm;"-"hh:mm;"-"': '-03:00',
    };
    for (const date1904 of [false, true]) {
      for (const [code, text] of Object.entries(shown)) {
        expect([code, ...shownAndCopied(-1.125, code, EN_US, date1904)]).toEqual([
          code,
          text,
          '-1125E-3',
        ]);
        expect(shownAndCopied(-0.4, code, EN_US, date1904)[1]).toBe('-0.4');
        expect(shownAndCopied(-0.4, code, DE, date1904)[1]).toBe('-0,4');
      }
      const day = shownAndCopied(-5, 'dd/mm/yyyy;-dd/mm/yyyy', EN_US, date1904);
      expect(day).toEqual([date1904 ? '-06/01/1904' : '-05/01/1900', '-5']);
      // A time of zero or more keeps its shown text.
      expect(shownAndCopied(0.125, '[h]:mm;-[h]:mm', EN_US, date1904)).toEqual(['3:00', '3:00']);
      expect(shownAndCopied(0, 'hh:mm;-hh:mm', EN_US, date1904)).toEqual(['00:00', '00:00']);
      // An empty section still hides the number.
      expect(shownAndCopied(-0.125, '[h]:mm;;', EN_US, date1904)).toEqual(['', '']);
    }
  });

  test('a shown negative number stays only when it reads as the same number', () => {
    for (const [value, section, shown] of [
      [-5, '-0', '-5'],
      [-5, '\\-0', '-5'],
      [-5, '-@', '-5'],
      [-5, '(0.0)', '(5.0)'],
      [-5.25, '-$#,##0.00', '-$5.25'],
      [-1234.5, '"-$"#,##0.00', '-$1,234.50'],
      [-0.05, '-0%', '-5%'],
    ] as const)
      expect([section, ...shownAndCopied(value, `dd/mm/yyyy;${section}`)]).toEqual([
        section,
        shown,
        shown,
      ]);
    for (const [value, section, shown, copied] of [
      // The text is rounded.
      [-1.125, '-0', '-1', '-1125E-3'],
      [-0.125, '-0', '-0', '-125E-3'],
      [-5.255, '-$0.00', '-$5.26', '-5255E-3'],
      // Another number locale reads the text as another number.
      [-1125, '-#,##0', '-1,125', '-1125'],
      [-1.125, '-0.000', '-1.125', '-1125E-3'],
      // No entry form reads the text.
      [-1.125, '$-0.00" Shortage"', '$-1.13 Shortage', '-1125E-3'],
      [-5.25, '[$€-407] -#,##0.00', '€ -5.25', '-5.25'],
      [-5, '[$USD] -0', 'USD -5', '-5'],
      [-5, '-0" days"', '-5 days', '-5'],
      [-5, '0-', '5-', '-5'],
      [-5, '\u22120', '\u22125', '-5'],
      [-5, '_($* (#,##0.00)', ' $(5.00)', '-5'],
      // A hyphen or a parenthesis in a label is not a sign.
      [-5, '"non-date "0', 'non-date 5', '-5'],
      [-5, '\\n\\o\\-\\ 0', 'no- 5', '-5'],
      [-5, '"(est) "0', '(est) 5', '-5'],
      [-5, '0"-day"', '5-day', '-5'],
      [-5, '000-0000', '000-0005', '-5'],
      [-5, '_-0', ' 5', '-5'],
    ] as const)
      expect([section, ...shownAndCopied(value, `dd/mm/yyyy;${section}`)]).toEqual([
        section,
        shown,
        copied,
      ]);
    expect(shownAndCopied(-1234.5, 'dd/mm/yyyy;-#,##0.00', DE)).toEqual(['-1.234,50', '-1.234,50']);
    // A format with no date section copies as it shows.
    expect(shownAndCopied(-1.125, '0;-0')).toEqual(['-1', '-1']);
    expect(shownAndCopied(-1.125, '0;$-0.00" Shortage"')[1]).toBe('$-1.13 Shortage');
  });

  test('a shown number of a date format stays only when it reads as the same number', () => {
    for (const [value, code, shown, copied] of [
      [5, '[<100]0;dd/mm/yyyy', '5', '5'],
      [5, '[<100]0.00;dd/mm/yyyy', '5.00', '5.00'],
      [1234.5, '[<40000]#,##0.00;dd/mm/yyyy', '1,234.50', '1,234.50'],
      [5.25, '[<100]$0.00;dd/mm/yyyy', '$5.25', '$5.25'],
      [0, '[=0]0.0;dd/mm/yyyy', '0.0', '0.0'],
      [0.125, '[<1]0.00;dd/mm/yyyy', '0.13', '125E-3'],
      [0.125, '[<1]0%;dd/mm/yyyy', '13%', '125E-3'],
      [1125, '[>=40000]dd/mm/yyyy;#,##0', '1,125', '1125'],
      [1.125, '[<100]0.000;dd/mm/yyyy', '1.125', '1125E-3'],
      [5.25, '[<100]0.00" kg";dd/mm/yyyy', '5.25 kg', '5.25'],
      [5, '[<1]0;[<2]dd/mm/yyyy', '', '5'],
      // A format with no date section copies as it shows.
      [0.125, '0.00', '0.13', '0.13'],
      [1125, '#,##0', '1,125', '1,125'],
    ] as const)
      expect([code, ...shownAndCopied(value, code)]).toEqual([code, shown, copied]);
    expect(shownAndCopied(5.25, '[<100]0.00;dd/mm/yyyy', DE)).toEqual(['5,25', '5,25']);
    expect(shownAndCopied(1125, '[<40000]#,##0;dd/mm/yyyy', DE)).toEqual(['1.125', '1125']);
  });

  test('a time keeps its shown text only when it reads as the same time', () => {
    const M = 1 / 1440;
    for (const [value, code, shown, copied] of [
      [0.5, 'hh:mm', '12:00', '12:00'],
      [0.75, 'h:mm AM/PM', '6:00 PM', '6:00 PM'],
      [1.5, '[h]:mm', '36:00', '36:00'],
      [330 / 86400, 'h:mm:ss', '0:05:30', '0:05:30'],
      [0, 'mm:ss', '00:00', '00:00'],
      // Minutes and seconds would read as hours and minutes.
      [330 / 86400, 'mm:ss', '05:30', '0:05:30'],
      [3630 / 86400, 'mm:ss', '00:30', '1:00:30'],
      [90.5 * M, '[mm]:ss', '90:30', '1:30:30'],
      [12 * M, '[mm]:ss', '12:00', '0:12'],
      [90 / 86400, '[ss]', '90', '0:01:30'],
      [0.25, 'h', '6', '6:00'],
      [330 * M, '[h]', '5', '5:30'],
      [330 * M, 'h" h "mm', '5 h 30', '5:30'],
      [0.5, 'h:mm a/p', '12:00 p', '12:00'],
      // Seconds, a next day, or a date that the cell does not show.
      [0.5 + 30 / 86400, 'hh:mm', '12:00', '12:00:30'],
      [0.9999999, 'hh:mm', '00:00', '24:00'],
      [46361.75, 'hh:mm', '18:00', '2026-12-05 18:00'],
      [46361.75, 'mmm', 'Dec', '2026-12-05 18:00'],
      // No entry form has a fraction of a second or more than 9999 hours.
      [330.5 / 86400, 'mm:ss.0', '05:30.5', String(330.5 / 86400)],
      [1.001, 'mm:ss.0', '01:26.4', '1001E-3'],
      [46361, '[h]:mm', '1112664:00', '46361'],
    ] as const)
      expect([code, ...shownAndCopied(value, code)]).toEqual([code, shown, copied]);
    // The 1904 date system: a value under 1 is a time, and a day is a date of that system.
    expect(shownAndCopied(330 / 86400, 'mm:ss', EN_US, true)).toEqual(['05:30', '0:05:30']);
    expect(shownAndCopied(44899.75, 'hh:mm', EN_US, true)).toEqual(['18:00', '2026-12-05 18:00']);
    // A clock with no date, from one day to 10,000 hours: hours, in each date system.
    for (const date1904 of [false, true]) {
      for (const [value, code, shown, copied] of [
        [1.25, 'h:mm', '6:00', '30:00'],
        [1.25, 'hh:mm', '06:00', '30:00'],
        [1.25, 'h:mm AM/PM', '6:00 AM', '30:00'],
        [1 + 330 / 86400, 'mm:ss', '05:30', '24:05:30'],
        [1, 'hh:mm', '00:00', '24:00'],
        [1.25, '[<2]h:mm;dd/mm/yyyy', '6:00', '30:00'],
        [1.25, '[h]:mm', '30:00', '30:00'],
        [416.25, 'hh:mm', '06:00', '9990:00'],
        [9999.5 / 24, 'hh:mm', '15:30', '9999:30'],
        [35999999 / 86400, 'hh:mm:ss', '15:59:59', '9999:59:59'],
        // No typed form has 10,000 hours: an elapsed time gives the number.
        [500.25, '[h]:mm', '12006:00', '500.25'],
        [500.125, '[h]:mm', '12003:00', '500125E-3'],
      ] as const)
        expect([code, ...shownAndCopied(value, code, EN_US, date1904)]).toEqual([
          code,
          shown,
          copied,
        ]);
      // From 10,000 hours, and in a format that shows a day, a month, or a year, the date stays.
      const first = date1904 ? '1904-01-02' : '1900-01-01';
      for (const code of ['dd/mm/yyyy', 'dd/mm/yyyy h:mm', 'mmm', 'yyyy', 'ddd h:mm'])
        expect([code, shownAndCopied(1.25, code, EN_US, date1904)[1]]).toEqual([
          code,
          `${first} 6:00`,
        ]);
      expect(shownAndCopied(10000 / 24, 'hh:mm', EN_US, date1904)[1]).toBe(
        `${date1904 ? '1905-02-20' : '1901-02-19'} 16:00`
      );
      expect(shownAndCopied(3e6, 'hh:mm', EN_US, date1904)).toEqual(['', '3000000']);
    }
    // The section that shows the value decides.
    expect(shownAndCopied(330 / 86400, '[<1]mm:ss;dd/mm/yyyy')[1]).toBe('0:05:30');
    expect(shownAndCopied(0, 'mm:ss;;"-"')).toEqual(['-', '-']);
  });

  test('a negative number with three decimals has no separator, and each copy reads back', () => {
    const SPACED: NumberLocale = { ...DE, group: '\u202f' };
    const locales = [EN_US, GB, DE, SPACED];
    const text = (value: number, locale: NumberLocale) =>
      exportCellText(shownAndCopied(value, 'hh:mm', locale)[1]!, true);
    for (const [value, copied] of [
      [-1.125, '-1125E-3'],
      [-0.125, '-125E-3'],
      [-0.001, '-1E-3'],
      [-999.999, '-999999E-3'],
      [-1234567.125, '-1234567125E-3'],
      [-1.125e-7, '-1125E-10'],
      [-1.125e21, '-1125E18'],
      // More digits than a number holds exactly as an integer.
      [-12345678901234.125, '-12345678901234125E-3'],
      [-9012205025977.543, '-9012205025977543E-3'],
    ] as const)
      for (const from of locales) {
        expect(text(value, from)).toBe(copied);
        for (const to of locales)
          expect(readCellEntry(copied, to)).toEqual({ value: { type: 'number', value } });
      }
    // Any other number keeps the separator and all its digits. In another locale it is the same
    // number or text, never another number.
    for (const value of [-5, -1125, -1.5, -5.25, -1.1255, -1 / 3, -0.1 - 0.2, -1e-7, -1.5e-7]) {
      for (const from of locales) {
        const copied = text(value, from);
        expect(copied).toBe(String(value).replace('.', from.decimal));
        expect(readCellEntry(copied, from).value).toEqual({ type: 'number', value });
        for (const to of locales) {
          const read = readCellEntry(copied, to).value;
          expect(read).toEqual(
            read.type === 'number' ? { type: 'number', value } : { type: 'string', value: copied }
          );
        }
      }
    }
  });

  test('a value that its format hides copies as it shows', () => {
    for (const date1904 of [false, true])
      for (const [value, code, shown] of [
        [0, 'dd/mm/yyyy;;', ''],
        [0, 'dd/mm/yyyy;;;', ''],
        [0, '[=0]"";dd/mm/yyyy', ''],
        [0, 'dd/mm/yyyy;;"-";@', '-'],
        [0, 'dd/mm/yyyy;;"none"', 'none'],
        [-5, 'dd/mm/yyyy;;', ''],
        [-5, 'dd/mm/yyyy;"none"', 'none'],
        // A number format acts the same way.
        [0, '0;;', ''],
        [-5, '0;;', ''],
        // With no date section, the copy is the shown text, also with no sign.
        [-5, '0;0', '5'],
      ] as const)
        expect([code, ...shownAndCopied(value, code, EN_US, date1904)]).toEqual([
          code,
          shown,
          shown,
        ]);
    // A zero that the format does not hide has a value in the text.
    expect(shownAndCopied(0, 'dd/mm/yyyy;@')).toEqual(['00/01/1900', '0:00']);
    expect(shownAndCopied(0, 'dd/mm/yyyy;@', EN_US, true)).toEqual(['01/01/1904', '1904-01-01']);
  });

  test('a value with no ISO 8601 form copies as a plain number', () => {
    expect(shownAndCopied(60, 'dd/mm/yyyy')).toEqual(['29/02/1900', '60']);
    const half = 46361 + 0.5 / 86400;
    const code = 'dd/mm/yyyy hh:mm:ss.0';
    expect(shownAndCopied(half, code)[1]).toBe(String(half));
    expect(shownAndCopied(half, code, DE)[1]).toBe(String(half).replace('.', ','));
  });

  test('copiedDateText gives a time that the cell does not show, in every date format', () => {
    for (const [shown, code] of [
      ['12-05-26', 'mm-dd-yy'],
      ['05/12/2026', 'dd/mm/yyyy'],
      ['2026-12-05', 'yyyy-mm-dd'],
      ['2026/12/5', 'yyyy/m/d'],
      ['12/05/2026', '[=0]"-";mm/dd/yyyy'],
    ] as const)
      expect([code, copiedDateText(shown, 46361.75, code, EN_US, false)]).toEqual([
        code,
        '2026-12-05 18:00',
      ]);
    // The shown text has the whole value.
    expect(copiedDateText('2026/12/05 18:00', 46361.75, 'yyyy/mm/dd hh:mm', EN_US, false)).toBe(
      '2026/12/05 18:00'
    );
  });

  test('copiedDateText keeps text that is not a date format', () => {
    expect(copiedDateText('1.5', 1.5, '0.0', EN_US, false)).toBe('1.5');
    expect(copiedDateText('12%', 0.12, '0%', EN_US, false)).toBe('12%');
    expect(copiedDateText('2-Jan', 46024, 'd-mmm', EN_US, false)).toBe('2026-01-02');
  });
});
