// Typed and pasted text that looks like a number or a date and stays text: what counts, that the
// stored value never changes, and when the notice starts and ends. The cell keeps a string type
// (`x:c/@t`, `ST_CellType`, ECMA-376 Part 1, 18.18.11), and its number format (`x:numFmt`,
// 18.8.30) says what the field holds.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { EN_US, type NumberLocale } from '../../cascade/index.ts';
import { cellValue } from '../../cascade/index.ts';
import { historyTestRecorder } from '../../store/store/history-record.ts';
import { cellKey, readXlsx, sheetIndex, workbookIndex, xmlPartOf } from '../../store/index.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import type { XlsxEditorInstance } from '../index.ts';
import { formatField, MAX_NOTED, shapeOf } from '../text-entries.ts';
import { mountConnected } from './connected-mount.ts';
import { at, book } from './text-entry-book.ts';

const DE: NumberLocale = { decimal: ',', group: '.', builtins: { 14: 'dd.mm.yyyy' } };

describe('shapeOf', () => {
  test('a number in the separators of another locale is a number', () => {
    for (const text of [
      '1,2',
      '1.166,67',
      '-1.166,67',
      '€1.166,67',
      '1.166,67 €',
      '1.166,67€',
      'EUR 1.166,67',
      '1.166,67 EUR',
      '1 166,67 zł',
      '1\u00a0166,67',
      "1'166.67",
      '1’166.67',
      '(1.166,67)',
      '1.166,67-',
      '\u22121,5',
      '12,5 %',
      '1,23,456.50',
      ' 12.5 ',
      '12.5\u00a0',
      '₹1,5',
    ])
      expect([text, shapeOf(text, 'number')]).toEqual([text, 'number']);
  });

  test('a day, a month, and a year of four digits is a date in each field', () => {
    for (const text of [
      '2026-02-31',
      '30/12/2026',
      '31.02.2026',
      '30. 12. 2026',
      '30-12-2026',
      '2026-11-30T10:00',
      '2026-11-30T10:00:00.000Z',
      '30/12/2026 18:00',
      '31/12/2026 6:00 PM',
    ])
      for (const field of ['number', 'date'] as const)
        expect([text, shapeOf(text, field)]).toEqual([text, 'date']);
  });

  test('a month name, or a form that can be a label, is a date only in a field of dates', () => {
    for (const text of [
      '30 Nov 2026',
      '30-Nov-2026',
      'Nov 30, 2026',
      'November 30th, 2026',
      '30 Sept 26',
      'Mon, 30 Nov 2026',
      'Nov 2026',
      '30 Nov',
      '30 listopada 2026',
      '30 de noviembre de 2026',
      '30. März 2026',
      '2026. november 30.',
      '13/25',
      '30/13/26',
    ]) {
      expect([text, shapeOf(text, 'date')]).toEqual([text, 'date']);
      expect([text, shapeOf(text, 'number')]).toEqual([text, null]);
    }
  });

  test('in a field of times, each shape of a time, a number, or a date stands for a time', () => {
    for (const text of [
      '18.30',
      '18,30',
      '6.15',
      '18h30',
      '18 h 30',
      '18.30.15',
      '12:75',
      '6 pm',
      '6.15 p.m.',
      '7h',
      '0600h',
      '18:30h',
      '18.30 Uhr',
      '6 hrs',
      '8 hours',
      '1 hour',
      '1,5 hours',
      '1h 30m',
      '1h30m',
      '8 hrs 15 min',
      '1 hour 30 minutes',
      '1,5',
      '30.11.2026',
      '2026-02-31 18:00',
    ]) {
      expect([text, shapeOf(text, 'time')]).toEqual([text, 'time']);
      expect([text, shapeOf(text, 'minutes')]).toEqual([text, 'minutes']);
    }
    for (const text of [
      'N/A',
      '18 h late',
      '8 hours late',
      '24 hour gate',
      '2 hours 30 bags',
      '1h 30m 2',
      '5 m',
      '8-16',
      '12 kg',
      'Shift 2',
      '6 to 8',
      '18:30 gate 2',
      'May 2026',
      '-',
    ])
      expect([text, shapeOf(text, 'time')]).toEqual([text, null]);
  });

  test('a number in a field of dates stands for a date', () => {
    for (const text of ['1,5', '1.166,67', '\u20ac7,45'])
      expect([text, shapeOf(text, 'date')]).toEqual([text, 'date']);
  });

  test('a label is neither', () => {
    for (const text of [
      'N/A',
      'n/a',
      'TBC',
      'INV-1008',
      'Room 12',
      '12 kg',
      '3 boxes',
      '1.2.3',
      '1.2.3.4',
      '10-20-30',
      'Week 12 2026',
      'Q4 2026',
      '4 x 100',
      '1,2,3',
      '1,,2',
      '12:75',
      '5551-234',
      '=1,2',
      '30/12/2026/1',
      '2026-2027',
      '1,2 / 3,4',
      'Batch 7, 2 bags',
      '1.166,67 or 1.200,00',
      '€',
      '%',
      '-',
      '()',
      '',
      ' ',
      `1,${'2'.repeat(80)}`,
    ])
      expect([text, shapeOf(text, 'number')]).toEqual([text, null]);
    for (const text of ['N/A', 'Room 12', 'Week 12 2026', 'Q4 2026', 'INV-1008', 'May', 'net 30'])
      expect([text, shapeOf(text, 'date')]).toEqual([text, null]);
  });
});

test('formatField reads a code past its quoted text, escapes, colors, and spacing', () => {
  for (const [code, field] of [
    ['0.00', 'number'],
    ['#,##0.00;[Red]\\(#,##0.00\\)', 'number'],
    ['"€"#,##0.00', 'number'],
    ['0%', 'percent'],
    ['0.0%;[Red]-0.0%', 'percent'],
    ['0"%"', 'number'],
    ['# ?/?', 'number'],
    ['dd/mm/yyyy', 'date'],
    ['yyyy\\-mm\\-dd', 'date'],
    ['d-mmm', 'date'],
    ['mmm', 'date'],
    ['m/d/yy h:mm', 'date'],
    ['h:mm', 'time'],
    ['h:mm:ss AM/PM', 'time'],
    ['[h]:mm', 'time'],
    ['mm:ss', 'minutes'],
    ['mm:ss.0', 'minutes'],
    ['[mm]:ss', 'minutes'],
    ['General', 'general'],
    ['[Red]General', 'general'],
    ['@', null],
    ['"No. 0"', null],
    ['"Item "@', null],
    [';;;', null],
    ['['.repeat(5000), null],
  ] as const)
    expect([code, formatField(code)]).toEqual([code, field]);
});

// ------------------------------------------------------------------ in the editor

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

async function open(locale: NumberLocale = EN_US) {
  const { viewer, input, win } = await mountConnected(viewers, book());
  viewer.setNumberLocale(locale);
  const type = (ref: string, text: string) =>
    expect(viewer.enterValue(text, at(ref))).toEqual({ ok: true });
  const paste = (ref: string, text: string) => {
    viewer.select(at(ref));
    expect(viewer.paste({ text })).toEqual({ ok: true });
  };
  const notice = () => viewer.snapshot().textEntry ?? null;
  return { viewer, input, win, type, paste, notice };
}

/** The stored values of cells after a save, as the file gives them. */
async function saved(viewer: XlsxEditorInstance, refs: readonly string[]) {
  const file = await viewer.save();
  if (!file) throw new Error('save');
  const r = readXlsx(file instanceof Uint8Array ? file : new Uint8Array(file as ArrayBuffer));
  if (!r.ok) throw new Error('read');
  const index = workbookIndex(r.pkg)!;
  const { cells } = sheetIndex(xmlPartOf(r.pkg, index.sheets[0]!.partName)!);
  return refs.map((ref) => {
    const el = cells.get(cellKey(at(ref).row, at(ref).col))?.el;
    const v = el && cellValue(r.pkg, index, el, false).value;
    return v?.kind === 'number' ? v.value : v?.kind === 'string' ? v.text : null;
  });
}

const strip = (viewer: XlsxEditorInstance) => {
  const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices.find((n) => n.id === 'textEntry')!;
};

describe('the notice in the editor', () => {
  test('names a typed amount that stays text, with the number form of the locale', async () => {
    const { viewer, type, notice } = await open();
    type('B3', '1.166,67');
    expect(notice()).toMatchObject({ ref: 'B3', kind: 'number', others: 0 });
    expect(strip(viewer)).toMatchObject({
      on: true,
      short: false,
      brief: 'B3 holds text, not a number.',
    });
    expect(strip(viewer).text.trim()).toBe(
      'B3 holds text, not a number, so totals can leave it out. Enter a number like 1,234.56, or start with an apostrophe to keep text.'
    );
    expect(await saved(viewer, ['B3'])).toEqual(['1.166,67']);
  });

  test('the same amount is a number in its own locale, and the other form gives the notice', async () => {
    const { viewer, type, notice } = await open(DE);
    type('B3', '1.166,67');
    expect(notice()).toBeNull();
    type('B4', '1,166.67');
    expect(notice()).toMatchObject({ ref: 'B4', kind: 'number' });
    expect(strip(viewer).text).toContain('Enter a number like 1.234,56,');
    expect(await saved(viewer, ['B3', 'B4'])).toEqual([1166.67, '1,166.67']);
  });

  test('names an impossible date and a month name, with an ISO 8601 example', async () => {
    const { viewer, type, notice } = await open();
    type('A3', '2026-02-31');
    expect(notice()).toMatchObject({ ref: 'A3', kind: 'date', others: 0 });
    expect(strip(viewer).text).toContain('Enter a valid date like 2026-12-31');
    type('A4', '30 Nov 2026');
    expect(notice()).toMatchObject({ ref: 'A4', kind: 'date', others: 1 });
    expect(strip(viewer).text).toContain('1 other cell needs a check.');
    expect(await saved(viewer, ['A3', 'A4'])).toEqual(['2026-02-31', '30 Nov 2026']);
  });

  test('a date that is not valid in the order of its cell stays text and gives the notice', async () => {
    // Column A shows `dd/mm/yyyy`, and the short date of the locale has the month first.
    const { viewer, type, paste, notice } = await open();
    type('A3', '30/12/2026');
    expect(notice()).toBeNull();
    type('A3', '12/30/2026');
    expect(notice()).toMatchObject({ ref: 'A3', kind: 'date', others: 0 });
    expect(await saved(viewer, ['A3'])).toEqual(['12/30/2026']);
    paste('A3', '30/12/2026\n12/31/2026');
    expect(notice()).toMatchObject({ ref: 'A4', kind: 'date', others: 0 });
    type('A4', '31/12/2026');
    expect(notice()).toBeNull();
    viewer.undo();
    expect(notice()).toMatchObject({ ref: 'A4', kind: 'date', others: 0 });
  });

  test('a commit with Enter keeps the notice when the selection moves', async () => {
    const { viewer, input, win, notice } = await open();
    viewer.select(at('B3'));
    viewer.setEditText('1,2');
    input.dispatchEvent(
      new win.KeyboardEvent('keydown', { key: 'Enter', bubbles: true }) as unknown as Event
    );
    expect(viewer.snapshot().selectionRef).toBe('B4');
    expect(notice()).toMatchObject({ ref: 'B3', kind: 'number' });
    // A valid entry in another cell does not hide the open problem.
    viewer.enterValue('12.5', at('B4'));
    expect(notice()).toMatchObject({ ref: 'B3', others: 0 });
  });

  test('a label, apostrophe text, a Text cell, and valid data give no notice', async () => {
    const { viewer, type, notice } = await open();
    for (const [ref, text] of [
      ['B3', 'N/A'],
      ['B3', "'1,2"],
      ['A3', "'2026-02-31"],
      ['C3', '1,2'],
      ['C3', '2026-02-31'],
      ['E3', '1,2'],
      ['E3', '30/12/2026'],
      ['B3', '1,166.67'],
      ['A3', '2026-11-30'],
      ['B3', ''],
    ] as const) {
      type(ref, text);
      expect([ref, text, notice()]).toEqual([ref, text, null]);
    }
    type('B3', "'1,2");
    expect(await saved(viewer, ['B3', 'C3', 'E3', 'A3'])).toEqual([
      '1,2',
      '2026-02-31',
      '30/12/2026',
      46356,
    ]);
  });

  test('a General cell takes the field of the number above it', async () => {
    const { type, notice } = await open();
    type('D3', '1,2');
    expect(notice()).toMatchObject({ ref: 'D3', kind: 'number', others: 0 });
    // The cell above now holds noted text, so the field goes on.
    type('D4', '0,4');
    expect(notice()).toMatchObject({ ref: 'D4', others: 1 });
    type('D5', 'spilled');
    type('D6', '7,5');
    expect(notice()).toMatchObject({ ref: 'D4', others: 1 });
  });

  test('ends with a correction, a clear, or the same text after an apostrophe', async () => {
    const { viewer, type, notice } = await open();
    const steps = [() => type('B3', '1.2'), () => type('B3', "'1,2"), () => type('B3', '')];
    for (const end of steps) {
      type('B3', '1,2');
      expect(notice()?.ref).toBe('B3');
      end();
      expect(notice()).toBeNull();
      expect(strip(viewer)).toMatchObject({ on: false, text: '' });
      type('B3', '');
    }
  });

  test('follows undo and redo, and shows only on its sheet', async () => {
    const { viewer, type, notice } = await open();
    type('B3', '1,2');
    viewer.undo();
    expect(notice()).toBeNull();
    viewer.redo();
    expect(notice()?.ref).toBe('B3');
    viewer.setActiveSheet(1);
    expect(notice()).toBeNull();
    viewer.setActiveSheet(0);
    expect(notice()?.ref).toBe('B3');
    await viewer.load(book());
    expect(notice()).toBeNull();
  });

  test('a repeated entry changes the live text, so it is announced again', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    const first = strip(viewer).text;
    type('B3', '1,3');
    expect(strip(viewer).text).not.toBe(first);
    expect(strip(viewer).text.trim()).toBe(first.trim());
  });

  test('a refused edit gives no notice', async () => {
    const { viewer, notice } = await open();
    viewer.setMode('view');
    expect(viewer.enterValue('1,2', at('B3')).ok).toBe(false);
    expect(notice()).toBeNull();
  });
});

describe('the advice of the notice', () => {
  const HOURS = 1;
  const ELAPSED = 2;
  const MINUTES = 3;
  const DAYS = 4;
  /** Rows 2 to 4 of a shift list: a time (A), an elapsed time (B), minutes (C), a date (D). */
  const shifts = () =>
    buildXlsx({
      sheets: [
        {
          name: 'Shifts',
          rows:
            row(1, [c('A1', 'Pickup'), c('B1', 'Hours'), c('C1', 'Load'), c('D1', 'Day')]) +
            [2, 3, 4]
              .map((r) =>
                row(
                  r,
                  [HOURS, ELAPSED, MINUTES, DAYS].map((s, i) =>
                    c(`${'ABCD'[i]}${r}`, r === 2 ? 0.5 : undefined, { s })
                  )
                )
              )
              .join(''),
        },
      ],
      styles: {
        numFmts: ['<numFmt numFmtId="164" formatCode="[h]:mm"/>'],
        // Built-in ids 20 (`h:mm`), 45 (`mm:ss`), and 14 (a short date), 18.8.30.
        cellXfs: [20, 164, 45, 14].map(
          (id) =>
            `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
        ),
      },
    });
  const openShifts = async (locale: NumberLocale) => {
    const e = await open(locale);
    await e.viewer.load(shifts());
    return e;
  };

  test.each([
    ['a decimal comma', DE, '18.30'],
    ['US English', EN_US, '18,30'],
  ] as const)('asks for a time in a cell of times, with %s', async (_, locale, text) => {
    for (const [ref, example, value] of [
      ['A3', '18:30', 18.5 / 24],
      ['B3', '18:30', 18.5 / 24],
      ['C3', '0:18:30', 18.5 / 1440],
    ] as const) {
      const { viewer, type, notice } = await openShifts(locale);
      type(ref, text);
      expect(notice()).toMatchObject({ ref, others: 0 });
      expect(strip(viewer)).toMatchObject({
        text: `${ref} holds text, not a time, so totals can leave it out. Enter a time like ${example}, or start with an apostrophe to keep text.`,
        brief: `${ref} holds text, not a time.`,
      });
      expect(await saved(viewer, [ref])).toEqual([text]);
      // The advice gives the value that the user means, and it ends the notice.
      type(ref, example);
      expect(notice()).toBeNull();
      expect((await saved(viewer, [ref]))[0]).toBeCloseTo(value, 10);
    }
  });

  test('asks for a date in a cell of dates, also for text in the form of a number', async () => {
    const { viewer, type } = await openShifts(EN_US);
    type('D3', '1,2');
    expect(strip(viewer).text).toContain('D3 holds text, not a date');
    type('D3', '2026-12-31');
    expect(await saved(viewer, ['D3'])).toEqual([46387]);
  });

  test.each([
    [EN_US, '12,5 %', '12.5%'],
    [DE, '12.5%', '12,5%'],
  ] as const)('asks for a percent in a percent cell', async (locale, text, example) => {
    const { viewer, type, notice } = await open(locale);
    viewer.select(at('B3'));
    expect(viewer.applyFormat({ numberFormat: { id: 10 } })).toEqual({ ok: true });
    type('B3', text);
    expect(strip(viewer)).toMatchObject({ brief: 'B3 holds text, not a number.' });
    expect(strip(viewer).text).toContain(`Enter a number like ${example},`);
    type('B3', example);
    expect(notice()).toBeNull();
    expect(await saved(viewer, ['B3'])).toEqual([0.125]);
  });

  test('a General cell under a time takes the advice of a time', async () => {
    const { viewer, type } = await open(DE);
    type('D3', '6:15');
    type('D4', '18.30');
    expect(strip(viewer).text).toContain('D4 holds text, not a time');
  });

  test('follows a later change of the number format', async () => {
    const { viewer, type } = await open(DE);
    type('B3', '18.30');
    expect(strip(viewer).text).toContain('Enter a number like 1.234,56,');
    viewer.select(at('B3'));
    expect(viewer.applyFormat({ numberFormat: { id: 20 } })).toEqual({ ok: true });
    expect(strip(viewer).text).toContain('Enter a time like 18:30,');
    viewer.undo();
    expect(strip(viewer).text).toContain('Enter a number like 1.234,56,');
  });
});

describe('the Text format over noted text', () => {
  const asText = (v: XlsxEditorInstance, ref: string, end = ref) => {
    v.select(at(ref));
    if (end !== ref) v.select(at(ref), at(end));
    expect(v.applyFormat({ numberFormat: { code: '@' } })).toEqual({ ok: true });
  };

  test('hides the notice, and an undo of the format gives it back', async () => {
    const { viewer, paste, notice } = await open();
    paste('B3', '1,2\n3,4');
    expect(notice()).toMatchObject({ ref: 'B3', others: 1 });
    asText(viewer, 'B3');
    expect(notice()).toMatchObject({ ref: 'B4', others: 0 });
    asText(viewer, 'B4');
    expect(notice()).toBeNull();
    expect(await saved(viewer, ['B3', 'B4'])).toEqual(['1,2', '3,4']);
    viewer.undo();
    expect(notice()).toMatchObject({ ref: 'B4', others: 0 });
    viewer.undo();
    expect(notice()).toMatchObject({ ref: 'B3', others: 1 });
    viewer.redo();
    viewer.redo();
    expect(notice()).toBeNull();
  });

  test('gives no advice that a Text cell cannot follow, and a number format shows it again', async () => {
    const { viewer, type, notice } = await open();
    type('B3', '1,2');
    asText(viewer, 'B3');
    // The Text cell stores the form of the advice as text, so no notice may ask for it.
    expect(strip(viewer)).toMatchObject({ on: false, text: '', brief: '' });
    viewer.select(at('B3'));
    expect(viewer.applyFormat({ numberFormat: { code: '0.00' } })).toEqual({ ok: true });
    expect(notice()).toMatchObject({ ref: 'B3', kind: 'number' });
    type('B3', '1.2');
    expect(notice()).toBeNull();
    expect(await saved(viewer, ['B3'])).toEqual([1.2]);
  });

  test('a General cell under it is no field of numbers', async () => {
    const { viewer, type, notice } = await open();
    type('D3', '1,2');
    asText(viewer, 'D3');
    type('D4', '0,4');
    expect(notice()).toBeNull();
  });
});

describe('the notice of a paste', () => {
  test('a mixed paste stores each cell and counts only the text that looks like a value', async () => {
    const { viewer, paste, notice } = await open();
    paste(
      'A3',
      '2026-12-22\t1,2\tA-2\t2.5\t30/12/2026\r\n2026-02-31\t€7.45\t007\t0,4\tsee note\r\nTBC\tN/A\tA-3\t1.5\t'
    );
    // Row 3: B3. Row 4: A4 and D4 (General, under the number of D2). E3 is under text.
    expect(notice()).toMatchObject({ ref: 'B3', kind: 'number', others: 2 });
    const refs = ['A3', 'B3', 'C3', 'D3', 'E3', 'A4', 'B4', 'C4', 'D4', 'E4', 'A5', 'B5', 'D5'];
    expect(await saved(viewer, refs)).toEqual([
      46378,
      '1,2',
      'A-2',
      2.5,
      '30/12/2026',
      '2026-02-31',
      7.45,
      7,
      '0,4',
      'see note',
      'TBC',
      'N/A',
      1.5,
    ]);
    viewer.undo();
    expect(notice()).toBeNull();
  });

  test('records below the list count by the cell above the pasted block', async () => {
    const { paste, notice } = await open();
    paste('A3', '2026-12-22\t1.5\t\t3');
    paste('D4', '1,2\n0,4\nspill\n7,5');
    expect(notice()).toMatchObject({ ref: 'D4', others: 2 });
  });

  test('a block takes the field above its first row, also when that row stays as it is', async () => {
    const { paste, notice, type } = await open();
    type('D3', 'spilled');
    paste('D3', 'spilled\n1,2');
    expect(notice()).toMatchObject({ ref: 'D4', others: 0 });
  });

  test('a paste past the cap keeps its first cells and says that the count is a lower limit', async () => {
    const { viewer, paste, notice } = await open();
    paste('D3', Array.from({ length: MAX_NOTED + 5 }, () => '1,2').join('\n'));
    expect(notice()).toMatchObject({ ref: 'D3', others: MAX_NOTED - 1, atLeast: true });
    expect(strip(viewer).text).toContain('At least 999 other cells need a check.');
    // The undo removes the cells past the cap too, and a new edit drops their redo: an exact count.
    viewer.undo();
    paste('B3', '1,2\n3,4');
    expect(notice()).toMatchObject({ ref: 'B3', others: 1, atLeast: false });
  });
});

describe('the notice over undo and redo', () => {
  /** The cell of the notice and the count of the others, or null. */
  const named = (v: XlsxEditorInstance) => {
    const n = v.snapshot().textEntry;
    return n ? `${n.ref} +${n.others}` : null;
  };
  const step = (v: XlsxEditorInstance, which: 'undo' | 'redo') => {
    expect(v[which]()).toEqual({ ok: true });
    return named(v);
  };

  test('an undo of each correction gives its notice back, and a redo ends it again', async () => {
    const { viewer, paste } = await open();
    const bar = (ref: string, text: string) => {
      viewer.select(at(ref));
      viewer.setEditText(text);
      expect(viewer.commitEdit('down')).toEqual({ ok: true });
    };
    paste('A3', '30/11/x\t1.234,50\t39.80\n2026-11-30\t17,50\t55.25');
    expect(named(viewer)).toBe('B3 +1');
    bar('B3', '1234.50');
    expect(named(viewer)).toBe('B4 +0');
    bar('B4', '17.50');
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'undo')).toBe('B4 +0');
    expect(strip(viewer).text.trim()).toContain('B4 holds text, not a number');
    expect(await saved(viewer, ['B3', 'B4'])).toEqual([1234.5, '17,50']);
    expect(step(viewer, 'undo')).toBe('B3 +1');
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'redo')).toBe('B3 +1');
    expect(step(viewer, 'redo')).toBe('B4 +0');
    expect(step(viewer, 'redo')).toBeNull();
    expect(await saved(viewer, ['B3', 'B4'])).toEqual([1234.5, 17.5]);
  });

  test('a format, a clear, a pasted value, and an inserted row keep the note for their undo', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    const changes: [() => unknown, string | null][] = [
      [() => viewer.toggleFormat('bold'), 'B3 +0'],
      [() => viewer.clearValues(), null],
      [() => viewer.paste({ text: '7' }), null],
      [() => viewer.insertRows(), null],
    ];
    for (const [change, after] of changes) {
      viewer.select(at('B3'));
      expect(change()).toEqual({ ok: true });
      expect(named(viewer)).toBe(after);
      expect(step(viewer, 'undo')).toBe('B3 +0');
      expect(step(viewer, 'redo')).toBe(after);
      expect(step(viewer, 'undo')).toBe('B3 +0');
    }
  });

  test('text that the user kept with an apostrophe never gets the notice of a rejected entry', async () => {
    const { viewer, type } = await open();
    // Rejected, corrected, then the same text on purpose.
    type('B3', '1,2');
    type('B3', '1.2');
    type('B3', "'1,2");
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'undo')).toBe('B3 +0');
    expect(step(viewer, 'redo')).toBeNull();
    expect(step(viewer, 'redo')).toBeNull();
    // On purpose first, then rejected.
    type('B4', "'3,4");
    type('B4', '3.4');
    type('B4', '3,4');
    expect(named(viewer)).toBe('B4 +0');
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'undo')).toBeNull();
  });

  test('an apostrophe before the text that the cell holds ends the note at that step', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    viewer.select(at('B3'));
    viewer.toggleFormat('bold');
    viewer.undo();
    // The cell keeps its content, so the history and its redo step stay.
    type('B3', "'1,2");
    expect(viewer.snapshot().canRedo).toBe(true);
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'redo')).toBeNull();
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'redo')).toBeNull();
  });

  test('text kept with an apostrophe stays kept over the undo of another edit', async () => {
    const { viewer, type } = await open();
    type('B4', '3,4');
    type('B3', '1,2');
    type('E5', 'late');
    type('E6', 'later');
    // The cell keeps its content, so the decision has no step of its own.
    type('B3', "'1,2");
    expect(named(viewer)).toBe('B4 +0');
    for (const which of ['undo', 'undo', 'redo', 'redo', 'undo'] as const)
      expect(step(viewer, which)).toBe('B4 +0');
    type('E6', 'new');
    expect(named(viewer)).toBe('B4 +0');
    expect(await saved(viewer, ['B3', 'B4'])).toEqual(['1,2', '3,4']);
    // The entry itself can go and come back, and the text stays the one that the user keeps.
    for (const which of ['undo', 'undo', 'undo', 'redo'] as const) viewer[which]();
    expect(named(viewer)).toBe('B4 +0');
    // A new entry of such text is a new decision.
    type('B3', '1,3');
    expect(named(viewer)).toBe('B3 +1');
  });

  test('a paste that keeps one text and changes another cell gives both back with its undo', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    viewer.select(at('B3'));
    expect(viewer.paste({ text: "'1,2\n5" })).toEqual({ ok: true });
    expect(named(viewer)).toBeNull();
    type('E5', 'late');
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'undo')).toBe('B3 +0');
    expect(step(viewer, 'redo')).toBeNull();
  });

  test('text of the opened file gives no notice after an undo of entries over it', async () => {
    const { viewer, input } = await mountConnected(
      viewers,
      buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 5)]) + row(2, [c('A2', '1,2')]) }] })
    );
    expect(input).toBeDefined();
    viewer.select(at('A2'));
    viewer.clearValues();
    viewer.enterValue('1,2', at('A2'));
    expect(named(viewer)).toBe('A2 +0');
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'undo')).toBeNull();
    expect(viewer.snapshot().activeCell?.content).toBe('1,2');
  });

  test('a new edit after an undo drops the notes of the redo steps', async () => {
    const { viewer, type } = await open();
    type('B3', '1.5');
    type('B3', '1,2');
    viewer.undo();
    type('B4', '9');
    expect(named(viewer)).toBeNull();
    expect(viewer.redo().ok).toBe(false);
    type('B3', "'1,2");
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'redo')).toBeNull();
  });

  test('a correction before a new branch keeps the note of the step under it', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    type('B3', '1.2');
    expect(step(viewer, 'undo')).toBe('B3 +0');
    // The note was closed on the dropped branch. It goes on over the new edit.
    type('E3', 'late');
    expect(named(viewer)).toBe('B3 +0');
    type('B3', '1.3');
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'undo')).toBe('B3 +0');
  });

  test('a refused edit keeps the notice, and an undo after it finds the right step', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    expect(viewer.enterValue('x'.repeat(32_768), at('B3')).ok).toBe(false);
    expect(named(viewer)).toBe('B3 +0');
    type('B3', '1.2');
    expect(viewer.enterValue('x'.repeat(32_768), at('B3')).ok).toBe(false);
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'undo')).toBe('B3 +0');
    expect(step(viewer, 'undo')).toBeNull();
    // Nothing is left to undo, and the redo steps stay.
    expect(viewer.undo().ok).toBe(false);
    expect(step(viewer, 'redo')).toBe('B3 +0');
  });

  test('notes follow their steps when the history drops its oldest steps', async () => {
    const { viewer, type } = await open();
    const others = (count: number, tag: string) => {
      for (let i = 0; i < count; i += 1) type('E3', `${tag} ${i}`);
    };
    others(5, 'before');
    type('B3', '1,2');
    type('B3', '1.2');
    others(198, 'after');
    for (let i = 0; i < 198; i += 1) viewer.undo();
    expect(named(viewer)).toBeNull();
    expect(step(viewer, 'undo')).toBe('B3 +0');
    expect(step(viewer, 'redo')).toBeNull();
    // Both steps of the entry leave the history: no undo reaches its text or its note.
    others(200, 'more');
    while (viewer.snapshot().canUndo) expect(step(viewer, 'undo')).toBeNull();
    expect(await saved(viewer, ['B3'])).toEqual([1.2]);
  }, 60_000);

  test('a redo that drops the oldest steps keeps each note at its step', async () => {
    const limit = 100_000;
    const recorder = historyTestRecorder();
    try {
      recorder.limit(limit);
      const { viewer, type } = await open();
      type('B3', '1,2');
      type('B3', '1.2');
      type('B4', '3,4');
      expect(step(viewer, 'undo')).toBeNull();
      // The redone entry fills the limit nearly alone, so the store drops older entries.
      recorder.grow(limit - 1000);
      expect(step(viewer, 'redo')).toBe('B4 +0');
      recorder.grow(0);
      // The steps under it are gone, so no undo reaches the first text of B3.
      expect(step(viewer, 'undo')).toBeNull();
      expect(viewer.snapshot().canUndo).toBe(false);
    } finally {
      recorder.grow(0);
      recorder.limit(undefined);
    }
  });

  test('a cell that only an undo shows leaves before a cell with its notice', async () => {
    const { viewer, type } = await open();
    const block = (text: string) => Array.from({ length: 600 }, () => text).join('\n');
    type('C9', '1');
    type('E9', '1');
    type('B3', '1,2');
    viewer.select(at('C10'));
    viewer.paste({ text: block('3,4') });
    expect(named(viewer)).toBe('C10 +600');
    viewer.select(at('C10'));
    viewer.paste({ text: block('3.4') });
    expect(named(viewer)).toBe('B3 +0');
    viewer.select(at('E10'));
    viewer.paste({ text: block('5,6') });
    const after = viewer.snapshot().textEntry;
    const found = await saved(viewer, ['B3', 'E10']);
    expect(found).toEqual(['1,2', '5,6']);
    expect([after?.ref, after?.others, after?.atLeast]).toEqual(['E10', 600, false]);
    // The undo reaches cells whose notes the editor dropped, so its count is a lower limit.
    viewer.undo();
    expect(viewer.snapshot().textEntry?.atLeast).toBe(false);
    viewer.undo();
    expect(viewer.snapshot().textEntry?.atLeast).toBe(true);
  });

  test('a new file keeps no note, also after the same steps', async () => {
    const { viewer, type } = await open();
    type('B3', '1,2');
    type('B3', '1.2');
    await viewer.load(book());
    type('B3', '4');
    expect(step(viewer, 'undo')).toBeNull();
    expect(step(viewer, 'redo')).toBeNull();
  });
});
