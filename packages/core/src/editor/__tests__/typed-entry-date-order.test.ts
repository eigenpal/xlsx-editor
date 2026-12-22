// The day and month order of a typed or pasted date: the number format code of the cell
// (`x:numFmt/@formatCode`, `CT_NumFmt`, ECMA-376 Part 1, 18.8.30), then the short date of the
// number locale. The value is a serial in the date system of the workbook (18.17.4.1).

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { strFromU8, unzipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { readCellEntry } from '../cell-input.ts';
import { numberEditText } from '../typed-forms.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';
import { dateToSerial, EN_US, formatValue, type NumberLocale } from '../../cascade/index.ts';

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

const GB: NumberLocale = { ...EN_US, builtins: { 14: 'dd/mm/yyyy' } };
const DE: NumberLocale = { decimal: ',', group: '.', builtins: { 14: 'dd.mm.yyyy' } };
const NO_ORDER: NumberLocale = { ...EN_US, builtins: { 14: 'General' } };

/** The ISO 8601 date that `text` reads as in a cell with `formatCode`, or the text it stays. */
function read(text: string, formatCode?: string, locale = EN_US, date1904 = false): string {
  const { value } = readCellEntry(text, locale, { formatCode, date1904, year: 2026 });
  if (value.type === 'string') return `text ${value.value}`;
  if (value.type !== 'number') return value.type;
  for (const iso of ISO) if (dateToSerial(iso, date1904) === value.value) return iso;
  return String(value.value);
}
const ISO = ['2026-12-05', '2026-05-12', '2026-12-30', '2012-05-26', '2005-12-26', '2024-02-29'];

describe('the order of a typed date in a cell with a date format', () => {
  test('the format of the cell comes before the locale', () => {
    for (const locale of [EN_US, GB, DE, NO_ORDER]) {
      for (const t of ['05/12/2026', '5/12/2026', '05-12-2026', '05/12/26', '5/12']) {
        expect(read(t, 'dd/mm/yyyy', locale)).toBe('2026-12-05');
        expect(read(t, 'mm/dd/yyyy', locale)).toBe('2026-05-12');
      }
      expect(read('30/12/2026', 'dd/mm/yyyy;@', locale)).toBe('2026-12-30');
    }
  });

  test('ISO 8601 reads the same in every format and locale', () => {
    for (const locale of [EN_US, GB, DE, NO_ORDER])
      for (const code of [undefined, 'dd/mm/yyyy', 'mm/dd/yyyy', 'yyyy/dd/mm', 'dd.mm.yy'])
        for (const t of ['2026-12-05', '2026/12/05', '2026-12-5'])
          expect(read(t, code, locale)).toBe('2026-12-05');
  });

  test('a format with no year orders a date, also with text around it', () => {
    for (const code of ['dd/mm', '"Due "dd/mm', 'dd/mm "at" hh:mm', 'dd" of "mm']) {
      expect(read('05/12/2026', code)).toBe('2026-12-05');
      expect(read('5/12', code)).toBe('2026-12-05');
    }
    // The bare `e` is the year of another calendar.
    expect(read('05/12/2026', 'e/m/d')).toBe('2026-05-12');
    // A letter outside quotes in a format with no year leaves the order to the locale.
    expect(read('05/12', 'd日m月')).toBe('2026-05-12');
    expect(read('05/12', 'd日m月', GB)).toBe('2026-12-05');
    expect(read('05/12', 'd"日"m"月"')).toBe('2026-12-05');
  });

  test('a format that states no order leaves the order to the locale', () => {
    for (const code of [undefined, 'General', '0.00', 'd-mmm-yy', 'mm/yyyy', 'hh:mm']) {
      expect(read('05/12/2026', code)).toBe('2026-05-12');
      expect(read('05/12/2026', code, GB)).toBe('2026-12-05');
      expect(read('05/12/2026', code, NO_ORDER)).toBe('text 05/12/2026');
    }
  });

  test('a format with the year first orders only an entry with the year first', () => {
    expect(read('05/12/2026', 'yyyy-mm-dd')).toBe('2026-05-12');
    expect(read('05/12/2026', 'yyyy-mm-dd', GB)).toBe('2026-12-05');
    expect(read('5/12', 'yyyy-mm-dd', GB)).toBe('2026-12-05');
    // A format that shows `yyyy` does not say that `05` is a year. A format with `yy` does.
    expect(read('05/12/26', 'yyyy-mm-dd')).toBe('2026-05-12');
    expect(read('05/12/26', 'yy-mm-dd')).toBe('2005-12-26');
    expect(read('26/12/05', 'yy/mm/dd')).toBe('2026-12-05');
  });

  test('a `.` reads through the format or the locale that uses it', () => {
    expect(read('05.12.2026', 'dd.mm.yyyy')).toBe('2026-12-05');
    expect(read('2026.12.05', 'yyyy.mm.dd')).toBe('2026-12-05');
    expect(read('05/12/2026', 'dd.mm.yyyy')).toBe('2026-12-05');
    expect(read('05.12.2026', 'mm/dd/yyyy', DE)).toBe('2026-12-05');
    expect(read('05.12.2026', 'dd/mm/yyyy')).toBe('text 05.12.2026');
    expect(read('5.12', 'dd.mm.yyyy')).toBe('5.12');
  });

  test('a date that is not valid in the order stays text, and no other order is tried', () => {
    expect(read('12/30/2026', 'dd/mm/yyyy')).toBe('text 12/30/2026');
    expect(read('30/12/2026', 'mm/dd/yyyy', GB)).toBe('text 30/12/2026');
    expect(read('29/02/2024', 'dd/mm/yyyy')).toBe('2024-02-29');
    for (const t of ['29/02/2026', '31/11/2026', '00/12/2026', '05/00/2026', '05/12/026'])
      expect(read(t, 'dd/mm/yyyy')).toBe(`text ${t}`);
    // The 1900 system counts 1900-02-29, but it is no date of the calendar.
    expect(read('29/02/1900', 'dd/mm/yyyy')).toBe('text 29/02/1900');
  });

  test('other forms keep their reading in a cell with a date format', () => {
    for (const [t, value] of [
      ['46361', 46361],
      ['12%', 0.12],
      ['1,234.5', 1234.5],
      ['1 1/2', 1.5],
      ['12:00', 0.5],
      ['05/12/2026 18:00', dateToSerial('2026-12-05', false)! + 0.75],
      ['05/12/2026 6:00 PM', dateToSerial('2026-12-05', false)! + 0.75],
    ] as const)
      expect(readCellEntry(t, EN_US, { formatCode: 'dd/mm/yyyy hh:mm' }).value).toEqual({
        type: 'number',
        value,
      });
    for (const t of ['5 Dec 2026', '05/12/2026x', '05/12-2026', ' 05/12/2026'])
      expect(read(t, 'dd/mm/yyyy')).toBe(`text ${t}`);
  });

  test('a serial counts in the date system of the workbook', () => {
    const serial = (t: string, date1904: boolean) =>
      readCellEntry(t, EN_US, { formatCode: 'dd/mm/yyyy', date1904 }).value;
    expect(serial('05/12/2026', false)).toEqual({ type: 'number', value: 46361 });
    expect(serial('05/12/2026', true)).toEqual({ type: 'number', value: 46361 - 1462 });
    expect(serial('02/01/1904', true)).toEqual({ type: 'number', value: 1 });
    expect(serial('31/12/1903', true)).toEqual({ type: 'string', value: '31/12/1903' });
    expect(serial('31/12/1903', false)).toEqual({ type: 'number', value: 1461 });
  });
});

// ------------------------------------------------------------------ through the editor

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function mount(bytes: Uint8Array, numberLocale?: NumberLocale) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({
    fonts: FONTS,
    translate: (k) => k,
    ...(numberLocale ? { numberLocale } : {}),
  });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(bytes);
  flushEditor(viewer);
  return viewer;
}

const xf = (id: number) =>
  `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`;

/**
 * Column A: `dd/mm/yyyy`, also for its cells with no `x:c`. B1: built-in 14. C1: the Text
 * format. D1: built-in 22. E1: General. A5 holds the text `30/12/2026`.
 */
const book = (date1904 = false) =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        cols: '<cols><col min="1" max="1" width="14" style="1" customWidth="1"/></cols>',
        rows:
          row(1, [
            '<c r="A1" s="1"/>',
            '<c r="B1" s="2"/>',
            '<c r="C1" s="3"/>',
            '<c r="D1" s="4"/>',
          ]) + row(5, [c('A5', '30/12/2026', { s: 1 })]),
      },
    ],
    styles: {
      numFmts: ['<numFmt numFmtId="164" formatCode="dd/mm/yyyy"/>'],
      cellXfs: [xf(164), xf(14), xf(49), xf(22)],
    },
    date1904,
  });

/** The saved value of a cell: its number, or `text` for a string. */
function stored(viewer: XlsxEditorInstance, ref: string): number | 'text' | undefined {
  const sheet = strFromU8(unzipSync(viewer.save()!)['xl/worksheets/sheet1.xml']!);
  const cell = new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(sheet)?.[0] ?? '';
  if (/t="(?:s|inlineStr)"/.test(cell)) return 'text';
  const v = /<v>([^<]*)<\/v>/.exec(cell)?.[1];
  return v === undefined ? undefined : Number(v);
}

const DEC_5 = 46361;
const DEC_30 = 46386;
const MAY_12 = 46154;

describe('a copied date pasted as plain text into a cell with another order', () => {
  /** One column for each format: a source row with a value, and an empty target row. */
  const FORMATS = [
    'id 14',
    'dd/mm/yyyy',
    'mm/dd/yyyy',
    'yy-mm-dd',
    'yyyy-mm-dd',
    'dd/mm/yyyy hh:mm',
    // The section that shows the date is not the first one (ECMA-376 Part 1, 18.8.31).
    '[=0]"-";mm/dd/yyyy',
    '[=0]"";dd/mm/yyyy',
    '[<1]hh:mm;mm/dd/yyyy',
    'dd/mm/yyyy;;"-";@',
  ] as const;
  const REFS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'];
  const formats = (serial: number, date1904: boolean) =>
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: [1, 2]
            .map((r) =>
              row(
                r,
                REFS.map((col, i) =>
                  r === 1 ? c(`${col}1`, serial, { s: i + 1 }) : `<c r="${col}2" s="${i + 1}"/>`
                )
              )
            )
            .join(''),
        },
      ],
      styles: {
        numFmts: FORMATS.slice(1).map(
          (code, i) =>
            `<numFmt numFmtId="${164 + i}" formatCode="${code.replaceAll('"', '&quot;').replaceAll('<', '&lt;')}"/>`
        ),
        cellXfs: FORMATS.map((_code, i) => xf(i === 0 ? 14 : 163 + i)),
      },
      date1904,
    });

  /** Copy each source cell and paste its text into each target cell of `to`. */
  function pasteAll(from: XlsxEditorInstance, to: XlsxEditorInstance, serial: number) {
    for (const s of FORMATS.keys()) {
      from.select({ row: 0, col: s });
      const out = from.copy();
      if (!out.ok) throw new Error(out.refusal.code);
      for (const t of FORMATS.keys()) {
        to.select({ row: 1, col: t });
        expect(to.enterValue('note').ok).toBe(true);
        expect(to.paste({ text: out.content.text }).ok).toBe(true);
        expect([FORMATS[s], FORMATS[t], stored(to, `${REFS[t]}2`)]).toEqual([
          FORMATS[s],
          FORMATS[t],
          serial,
        ]);
      }
    }
  }

  test.each([
    ['5 December', DEC_5, false],
    ['30 December', DEC_30, false],
    ['5 December in the 1904 date system', DEC_5 - 1462, true],
    ['5 December at 18:00, a time that most formats do not show,', DEC_5 + 0.75, false],
  ] as const)('%s keeps its value', async (_name, serial, date1904) => {
    const bytes = formats(serial, date1904);
    for (const [fromLocale, toLocale] of [
      [EN_US, EN_US],
      [GB, GB],
      [EN_US, GB],
      [GB, EN_US],
      [DE, EN_US],
      [EN_US, NO_ORDER],
    ] as const) {
      // Two editors, each with its own locale.
      const from = await mount(bytes, fromLocale);
      pasteAll(from, await mount(bytes, toLocale), serial);
    }
  });

  test('a paste after another edit, and after another workbook opens, keeps the day', async () => {
    const bytes = formats(DEC_5, false);
    const viewer = await mount(bytes);
    // The private token of the copy is not used, so each paste reads the plain text.
    pasteAll(viewer, viewer, DEC_5);
    viewer.select({ row: 0, col: 0 });
    const out = viewer.copy();
    if (!out.ok) throw new Error(out.refusal.code);
    await viewer.load(bytes);
    flushEditor(viewer);
    viewer.select({ row: 1, col: 1 });
    expect(viewer.paste(out.content).ok).toBe(true);
    expect(stored(viewer, 'B2')).toBe(DEC_5);
  });

  test('a date in a later section shows as a date in the formula bar, and a commit writes nothing', async () => {
    const viewer = await mount(formats(DEC_5, false));
    for (const col of FORMATS.keys()) {
      viewer.select({ row: 0, col });
      expect([FORMATS[col], viewer.snapshot().activeCell?.content]).toEqual([
        FORMATS[col],
        '2026-12-05',
      ]);
      expect(viewer.enterValue('2026-12-05').ok).toBe(true);
    }
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  const source = (value: number, code: string, date1904 = false, id = 164) =>
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', value, { s: 1 }), c('B1', 7)]) + row(2, ['<c r="A2" s="1"/>']),
        },
      ],
      styles: { numFmts: [`<numFmt numFmtId="164" formatCode="${code}"/>`], cellXfs: [xf(id)] },
      date1904,
    });

  test('a negative number keeps its sign, and a hidden zero copies no text', async () => {
    for (const [value, code, text, pasted] of [
      [-5, 'm/d/yyyy;@', '-5', -5],
      [-0.25, 'hh:mm', '-0.25', -0.25],
      [0, 'dd/mm/yyyy;;', '', 7],
      [0, 'dd/mm/yyyy;@', '0:00', 0],
    ] as const) {
      const viewer = await mount(source(value, code));
      viewer.select({ row: 0, col: 0 });
      const out = viewer.copy();
      if (!out.ok) throw new Error(out.refusal.code);
      expect([code, out.content.text]).toEqual([code, text]);
      viewer.select({ row: 0, col: 1 });
      expect(viewer.paste({ text: out.content.text }).ok).toBe(true);
      expect([code, stored(viewer, 'B1')]).toEqual([code, pasted]);
      // A paste of the copied cells in the workbook keeps the value, also a hidden one.
      viewer.select({ row: 0, col: 0 });
      const again = viewer.copy();
      if (!again.ok) throw new Error(again.refusal.code);
      viewer.select({ row: 0, col: 2 });
      expect(viewer.paste(again.content).ok).toBe(true);
      expect([code, stored(viewer, 'C1')]).toEqual([code, value]);
    }
  });

  test('the clipboard text has the export apostrophe for a literal `-`, not for a number', async () => {
    const quoted = (code: string) => code.replaceAll('"', '&quot;');
    for (const [value, code, text, pasted] of [
      // The shown text `-` is no number, so the apostrophe marks it as text.
      [0, '[=0]"-";mm/dd/yyyy', "'-", 'text'],
      [-1.125, 'hh:mm', '-1125E-3', -1.125],
      [-1.125, 'dd/mm/yyyy;"non-date "0', '-1125E-3', -1.125],
      [-1.125, '[h]:mm;-[h]:mm', '-1125E-3', -1.125],
      [-0.125, 'hh:mm;-hh:mm', '-125E-3', -0.125],
      [-5, 'dd/mm/yyyy;(0.0)', '(5.0)', -5],
    ] as const)
      for (const [fromLocale, toLocale, date1904] of [
        [EN_US, EN_US, false],
        [EN_US, DE, false],
        [DE, EN_US, false],
        [DE, EN_US, true],
      ] as const) {
        const bytes = source(value, quoted(code), date1904);
        const from = await mount(bytes, fromLocale);
        from.select({ row: 0, col: 0 });
        const out = from.copy();
        if (!out.ok) throw new Error(out.refusal.code);
        // A number that its format shows keeps the separator of its editor.
        const shown = value === -5 && fromLocale === DE ? '(5,0)' : text;
        expect([code, out.content.text]).toEqual([code, shown]);
        if (value === -5 && fromLocale !== toLocale) continue;
        const to = await mount(bytes, toLocale);
        to.select({ row: 0, col: 1 });
        expect(to.paste({ text: out.content.text }).ok).toBe(true);
        expect([code, stored(to, 'B1')]).toEqual([code, pasted]);
      }
  });

  test('a time and a negative amount keep their value through paste, undo, redo, save, and reopen', async () => {
    for (const [value, id, code, shown, text] of [
      [330 / 86400, 45, 'mm:ss', '05:30', '0:05:30'],
      [5430 / 86400, 164, '[mm]:ss', '90:30', '1:30:30'],
      [DEC_5 + 0.75, 164, 'hh:mm', '18:00', '2026-12-05 18:00'],
      [-1.125, 164, 'dd/mm/yyyy;$-0.00" Shortage"', '$-1.13 Shortage', '-1125E-3'],
    ] as const)
      for (const date1904 of [false, true])
        for (const [fromLocale, toLocale] of [
          [EN_US, DE],
          [DE, EN_US],
        ] as const) {
          const serial = date1904 && value > 1 ? value - 1462 : value;
          const bytes = source(serial, code.replaceAll('"', '&quot;'), date1904, id);
          const from = await mount(bytes, fromLocale);
          from.select({ row: 0, col: 0 });
          const out = from.copy();
          if (!out.ok) throw new Error(out.refusal.code);
          expect([code, out.content.text]).toEqual([code, text]);
          if (fromLocale === EN_US)
            expect(formatValue(serial, code, { locale: EN_US, date1904 }).text).toBe(shown);

          const to = await mount(bytes, toLocale);
          // A2 has the same format as A1, and B1 has the General format.
          for (const [at, ref, before] of [
            [{ row: 1, col: 0 }, 'A2', undefined],
            [{ row: 0, col: 1 }, 'B1', 7],
          ] as const) {
            to.select(at);
            expect(to.paste({ text: out.content.text }).ok).toBe(true);
            const pasted = stored(to, ref);
            expect([code, ref, pasted]).toEqual([code, ref, serial]);
            expect(to.undo().ok).toBe(true);
            expect(stored(to, ref)).toBe(before);
            expect(to.redo().ok).toBe(true);
            expect(stored(to, ref)).toBe(serial);
          }
          const saved = to.save()!;
          const again = await mount(saved, toLocale);
          expect([stored(again, 'A1'), stored(again, 'A2'), stored(again, 'B1')]).toEqual([
            serial,
            serial,
            serial,
          ]);
          // The pasted cell copies as the source cell does.
          again.select({ row: 1, col: 0 });
          const copy = again.copy();
          if (!copy.ok) throw new Error(copy.refusal.code);
          expect(copy.content.text).toBe(out.content.text);
        }
  });

  test('a duration of a day or more keeps its value between the two date systems', async () => {
    for (const [value, code, text] of [
      [1.25, 'h:mm', '30:00'],
      [1.25, '[h]:mm', '30:00'],
      [9999.5 / 24, 'hh:mm', '9999:30'],
      [500.25, '[h]:mm', '500.25'],
      [-1.25, 'h:mm', '-1.25'],
    ] as const)
      for (const date1904 of [false, true]) {
        const from = await mount(source(value, code, date1904));
        from.select({ row: 0, col: 0 });
        const out = from.copy();
        if (!out.ok) throw new Error(out.refusal.code);
        expect([code, out.content.text]).toEqual([code, text]);
        const to = await mount(source(value, code, !date1904));
        to.select({ row: 1, col: 0 });
        expect(to.paste({ text: out.content.text }).ok).toBe(true);
        expect([code, stored(to, 'A2')]).toEqual([code, value]);
        expect(to.undo().ok).toBe(true);
        expect(stored(to, 'A2')).toBeUndefined();
        expect(to.redo().ok).toBe(true);
        const again = await mount(to.save()!);
        expect(stored(again, 'A2')).toBe(value);
      }
    // A date keeps its day, so its serial number differs by 1462.
    const from = await mount(source(DEC_5 + 0.75 - 1462, 'hh:mm', true));
    from.select({ row: 0, col: 0 });
    const out = from.copy();
    if (!out.ok) throw new Error(out.refusal.code);
    expect(out.content.text).toBe('2026-12-05 18:00');
    const to = await mount(source(0, 'hh:mm'));
    to.select({ row: 1, col: 0 });
    expect(to.paste({ text: out.content.text }).ok).toBe(true);
    expect(stored(to, 'A2')).toBe(DEC_5 + 0.75);
  });

  test('a hidden zero empties its target only in a range of cells', async () => {
    const viewer = await mount(source(0, 'dd/mm/yyyy;;'));
    viewer.select({ row: 0, col: 0 }, { row: 0, col: 1 });
    const range = viewer.copy();
    if (!range.ok) throw new Error(range.refusal.code);
    expect(range.content.text).toBe('\t7');
    viewer.select({ row: 0, col: 1 });
    // One empty text has no cell to write, so the paste changes nothing.
    expect(viewer.paste({ text: '' }).ok).toBe(true);
    expect(stored(viewer, 'B1')).toBe(7);
    expect(viewer.paste({ text: range.content.text }).ok).toBe(true);
    expect([stored(viewer, 'B1'), stored(viewer, 'C1')]).toEqual([undefined, 7]);
    expect(stored(viewer, 'A1')).toBe(0);
  });

  test('text from another program still reads in the order of the cell', async () => {
    const viewer = await mount(formats(DEC_5, false));
    viewer.select({ row: 1, col: 1 });
    expect(viewer.paste({ text: '12-05-26\t12-05-26' }).ok).toBe(true);
    expect([stored(viewer, 'B2'), stored(viewer, 'C2')]).toEqual([MAY_12, DEC_5]);
  });
});

describe('the edit text of a date', () => {
  test('a date or a time follows the section that shows the value', () => {
    const edit = (value: number, code: string) => numberEditText(value, code, EN_US, false);
    expect(edit(46361, '[=0]"-";dd/mm/yyyy')).toBe('2026-12-05');
    expect(edit(46361.75, '[=0]"";dd/mm/yyyy')).toBe('2026-12-05 18:00');
    expect(edit(46361, '[<1]hh:mm;dd/mm/yyyy')).toBe('2026-12-05');
    expect(edit(0.5, '[<1]hh:mm;dd/mm/yyyy')).toBe('12:00');
    expect(edit(1.5, '[<2][h]:mm;dd/mm/yyyy')).toBe('36:00');
    expect(edit(5, '[<100]0;dd/mm/yyyy')).toBe('5');
    expect(edit(0, '[=0]"-";dd/mm/yyyy')).toBe('0');
    expect(edit(-5, 'dd/mm/yyyy;-0')).toBe('-5');
    // The section shows no value: the first section gives the form.
    expect(numberEditText(0, 'dd/mm/yyyy;;', EN_US, true)).toBe('1904-01-01');
    // The fraction of a second counts only in the section that shows the value.
    expect(edit(46361.5 + 0.25 / 86400, '[<1]mm:ss.00;dd/mm/yyyy')).toBe('2026-12-05 12:00');
  });
});

describe('the order of a date in the editor', () => {
  test('a typed date stores the day that the cell shows, and one undo restores the cell', async () => {
    const viewer = await mount(book());
    viewer.select({ row: 0, col: 0 });
    expect(viewer.enterValue('05/12/2026').ok).toBe(true);
    expect(stored(viewer, 'A1')).toBe(DEC_5);
    expect(viewer.snapshot().activeCell?.content).toBe('2026-12-05');
    const copied = viewer.copy();
    if (!copied.ok) throw new Error(copied.refusal.code);
    expect(copied.content.text).toBe('2026-12-05');
    expect(viewer.undo().ok).toBe(true);
    expect(stored(viewer, 'A1')).toBeUndefined();
  });

  test('a paste reads each cell in its own order, also a cell that only its column formats', async () => {
    const viewer = await mount(book());
    viewer.select({ row: 0, col: 0 });
    const line = '05/12/2026\t05/12/2026';
    expect(viewer.paste({ text: `${line}\n30/12/2026\t30/12/2026\n2026-12-05` }).ok).toBe(true);
    expect(stored(viewer, 'A1')).toBe(DEC_5);
    expect(stored(viewer, 'A2')).toBe(DEC_30);
    expect(stored(viewer, 'A3')).toBe(DEC_5);
    // B1 has built-in 14 and B2 has General: both take the order of the locale.
    expect(stored(viewer, 'B1')).toBe(MAY_12);
    expect(stored(viewer, 'B2')).toBe('text');
  });

  test('a built-in date format takes the order of the number locale', async () => {
    for (const [locale, serial] of [
      [undefined, MAY_12],
      [GB, DEC_5],
      [DE, DEC_5],
    ] as const) {
      const viewer = await mount(book(), locale);
      for (const [col, ref] of [
        [1, 'B1'],
        [3, 'D1'],
        [4, 'E1'],
      ] as const) {
        viewer.select({ row: 0, col });
        expect(viewer.enterValue('05/12/2026').ok).toBe(true);
        expect(stored(viewer, ref)).toBe(serial);
      }
      // The custom code of column A keeps its order in every locale.
      viewer.select({ row: 0, col: 0 });
      expect(viewer.enterValue('05/12/2026').ok).toBe(true);
      expect(stored(viewer, 'A1')).toBe(DEC_5);
    }
  });

  test('a new number locale changes the order of a built-in date format only', async () => {
    const viewer = await mount(book());
    viewer.setNumberLocale(GB);
    viewer.select({ row: 0, col: 0 });
    expect(viewer.paste({ text: '05/12/2026\t05/12/2026' }).ok).toBe(true);
    expect([stored(viewer, 'A1'), stored(viewer, 'B1')]).toEqual([DEC_5, DEC_5]);
    viewer.setNumberLocale({ ...EN_US, builtins: { 14: 'mm/dd/yyyy' } });
    expect(viewer.paste({ text: '05/12/2026\t05/12/2026' }).ok).toBe(true);
    expect([stored(viewer, 'A1'), stored(viewer, 'B1')]).toEqual([DEC_5, MAY_12]);
  });

  test('the date system of the workbook sets the serial', async () => {
    const viewer = await mount(book(true));
    viewer.select({ row: 0, col: 0 });
    expect(viewer.paste({ text: '05/12/2026' }).ok).toBe(true);
    expect(stored(viewer, 'A1')).toBe(DEC_5 - 1462);
    expect(viewer.snapshot().activeCell?.content).toBe('2026-12-05');
  });

  test('explicit text stays text', async () => {
    const viewer = await mount(book());
    viewer.select({ row: 0, col: 0 });
    expect(viewer.enterValue("'05/12/2026").ok).toBe(true);
    expect(stored(viewer, 'A1')).toBe('text');
    expect(viewer.snapshot().activeCell?.content).toBe("'05/12/2026");
    viewer.select({ row: 0, col: 2 });
    for (const write of [
      () => viewer.enterValue('05/12/2026'),
      () => viewer.paste({ text: '05/12/2026' }),
    ]) {
      expect(write().ok).toBe(true);
      expect(stored(viewer, 'C1')).toBe('text');
    }
  });

  test('stored text that reads as a date in the cell shows an apostrophe and stays text', async () => {
    const viewer = await mount(book());
    viewer.select({ row: 4, col: 0 });
    expect(viewer.snapshot().activeCell?.content).toBe("'30/12/2026");
    // Enter on the unchanged text writes nothing.
    expect(viewer.beginEdit().ok).toBe(true);
    expect(viewer.commitEdit().ok).toBe(true);
    expect(viewer.snapshot().canUndo).toBe(false);
    expect(stored(viewer, 'A5')).toBe('text');
    // The same text typed again is a date.
    viewer.select({ row: 4, col: 0 });
    expect(viewer.enterValue('30/12/2026').ok).toBe(true);
    expect(stored(viewer, 'A5')).toBe(DEC_30);
  });
});
