// Data validation lists of dates at entry (`x:dataValidation`, `CT_DataValidation`, ECMA-376 Part 1,
// 18.3.1.32) in a happy-dom window: the day that a cell reads for a list date, and the messages
// that show it, for a typed value and for the target and the source cell of a paste.

import { afterEach, describe, expect, test } from 'bun:test';
import { mountConnected } from './connected-mount.ts';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { refusalText, type EditResult, type XlsxEditorInstance } from '../index.ts';
import { englishText } from '../english.ts';
import { validationRefusal } from '../entry-validation.ts';
import { clearManyOps } from '../shown-cells.ts';
import { EN_US } from '../../cascade/index.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import { workbookIndex } from '../../store/workbook/workbook-index.ts';
import { readXlsx, type WorkbookOp } from '../../store/index.ts';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const SHIFT =
  '<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Shift" error="Use Early, Late or Night." sqref="B2:B9"><formula1>"Early,Late,Night"</formula1></dataValidation>';

const mount = (bytes: Uint8Array) => mountConnected(viewers, bytes);
const cell = (ref: string) => ({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
const content = (v: XlsxEditorInstance, ref: string) => {
  v.select(cell(ref));
  return v.snapshot().activeCell?.content;
};
const said = (r: EditResult) => (r.ok ? null : refusalText(r.refusal, englishText));

// The cell formats state a date order in their own code (`x:numFmt/@formatCode`, `CT_NumFmt`,
// ECMA-376 Part 1, 18.8.30), and the items have none (`x:formula1`, 18.3.1.44).
describe('a list of dates', () => {
  const [DAY_FIRST, MONTH_FIRST, YEAR_FIRST, TEXT] = [1, 2, 3, 4];
  const DAY_FIRST_LOCALE = { decimal: '.', group: ',', builtins: { 14: 'dd/mm/yyyy' } };
  const REFUSED = 'refused';

  /** Column B with a list of `items`, and the cell format of each of its rows from row 2. */
  const dates = (
    formats: readonly number[],
    items = '01/09/2026,15/09/2026',
    hidden?: number,
    beside?: string,
    error = ' error="Use Early, Late or Night."',
    date1904 = false,
    agency?: string
  ) => {
    const xf = (id: number) =>
      `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`;
    return buildXlsx({
      sheets: [
        {
          name: 'Log',
          rows: formats
            .map((s, i) =>
              row(
                i + 2,
                [c(`B${i + 2}`, 1, { s }), ...(i === 0 && beside ? [beside] : [])],
                i + 2 === hidden ? 'hidden="1"' : ''
              )
            )
            .join(''),
          afterMerges: `<dataValidations count="1">${SHIFT.replace('Early,Late,Night', items).replace(/ error="[^"]*"/, error)}</dataValidations>`,
        },
        ...(agency === undefined ? [] : [{ name: 'Agency', rows: agency }]),
      ],
      date1904,
      styles: {
        numFmts: [
          '<numFmt numFmtId="164" formatCode="dd/mm/yyyy"/>',
          '<numFmt numFmtId="165" formatCode="mm/dd/yyyy"/>',
          '<numFmt numFmtId="166" formatCode="yyyy-mm-dd"/>',
        ],
        cellXfs: [xf(164), xf(165), xf(166), xf(49)],
      },
    });
  };
  /** The content of the cell after the entry: a date as ISO 8601 text. */
  const enter = (v: XlsxEditorInstance, ref: string, text: string) => {
    const r = v.enterValue(text, cell(ref));
    if (r.ok) return content(v, ref);
    expect(r.refusal).toMatchObject({ code: 'data-validation', subject: `Log!${ref}` });
    return REFUSED;
  };

  test('typed: a day-first cell reads the items day first', async () => {
    const { viewer } = await mount(dates([DAY_FIRST]));
    expect(enter(viewer, 'B2', '01/09/2026')).toBe('2026-09-01');
    expect(enter(viewer, 'B2', '15/09/2026')).toBe('2026-09-15');
    expect(enter(viewer, 'B2', '2026-09-01')).toBe('2026-09-01');
    for (const text of ['09/01/2026', '2026-01-09'])
      expect(enter(viewer, 'B2', text)).toBe(REFUSED);
    expect(content(viewer, 'B2')).toBe('2026-09-01');
  });

  test('typed: a date that one order allows is that day in each cell, and only that day', async () => {
    const items = '15/09/2026,10/16/2026,17.09.2026,31/02/2026,18/09/26,06.12.2026';
    for (const format of [0, DAY_FIRST, MONTH_FIRST, YEAR_FIRST]) {
      const { viewer } = await mount(dates([format], items));
      for (const day of ['2026-09-15', '2026-10-16', '2026-09-17'])
        expect(enter(viewer, 'B2', day)).toBe(day);
      // 6 December or 12 June, no day at all, and the number before the date.
      for (const day of ['2026-12-06', '2026-06-12', '2026-03-03', '2026-09-14'])
        expect(enter(viewer, 'B2', day)).toBe(REFUSED);
    }
  });

  test('typed: a month-first cell reads the items month first, in a day-first locale too', async () => {
    const { viewer } = await mount(dates([MONTH_FIRST], '01/09/2026,09/15/2026'));
    for (const locale of [undefined, DAY_FIRST_LOCALE]) {
      if (locale) viewer.setNumberLocale(locale);
      expect(enter(viewer, 'B2', '01/09/2026')).toBe('2026-01-09');
      expect(enter(viewer, 'B2', '09/15/2026')).toBe('2026-09-15');
      for (const text of ['09/01/2026', '2026-09-01'])
        expect(enter(viewer, 'B2', text)).toBe(REFUSED);
    }
  });

  test('pasted: one date outside the list refuses the block, and the corrected block applies', async () => {
    const { viewer } = await mount(dates([DAY_FIRST, DAY_FIRST]));
    viewer.select(cell('B2'));
    expect(viewer.paste({ text: '15/09/2026\n09/01/2026' })).toMatchObject({
      ok: false,
      refusal: { code: 'data-validation', subject: 'Log!B3' },
    });
    expect(viewer.snapshot().canUndo).toBe(false);
    viewer.select(cell('B2'));
    expect(viewer.paste({ text: '15/09/2026\n01/09/2026' }).ok).toBe(true);
    expect([content(viewer, 'B2'), content(viewer, 'B3')]).toEqual(['2026-09-15', '2026-09-01']);
  });

  test('pasted over a hidden row: each shown cell keeps its own order', async () => {
    const { viewer } = await mount(dates([DAY_FIRST, MONTH_FIRST, DAY_FIRST], undefined, 3));
    const old = content(viewer, 'B3');
    viewer.select(cell('B2'));
    expect(viewer.paste({ text: '15/09/2026\n09/01/2026' })).toMatchObject({
      ok: false,
      refusal: { code: 'data-validation', subject: 'Log!B4' },
    });
    viewer.select(cell('B2'));
    expect(viewer.paste({ text: '15/09/2026\n01/09/2026' }).ok).toBe(true);
    expect(['B2', 'B3', 'B4'].map((ref) => content(viewer, ref))).toEqual([
      '2026-09-15',
      old,
      '2026-09-01',
    ]);
  });

  test.each([
    ['day first', [DAY_FIRST, MONTH_FIRST, DAY_FIRST, MONTH_FIRST]],
    ['month first', [MONTH_FIRST, DAY_FIRST, MONTH_FIRST, DAY_FIRST]],
  ])('cells with both orders share one list, %s', async (_name, formats) => {
    const { viewer } = await mount(dates(formats));
    // The same item is 1 September or 9 January, in one paste and in one entry after another.
    const good = formats.map((f) => (f === DAY_FIRST ? '2026-09-01' : '2026-01-09'));
    const bad = formats.map((f) => (f === DAY_FIRST ? '2026-01-09' : '2026-09-01'));
    viewer.select(cell('B2'));
    expect(viewer.paste({ text: good.join('\n') }).ok).toBe(true);
    for (const [i, text] of bad.entries()) expect(enter(viewer, `B${i + 2}`, text)).toBe(REFUSED);
    for (const [i, text] of good.entries()) {
      expect(viewer.enterValue('', cell(`B${i + 2}`)).ok).toBe(true);
      expect(enter(viewer, `B${i + 2}`, '01/09/2026')).toBe(text);
    }
  });

  // 1 September, 15 September, and 9 January 2026 as serials of the 1900 date system.
  const [SEP_1, SEP_15, JAN_9] = [46266, 46280, 46031];
  test.each([
    ['1 September, day first, to General', SEP_1, DAY_FIRST, 0, true],
    ['15 September, day first, to month first', SEP_15, DAY_FIRST, MONTH_FIRST, true],
    ['1 September, day first, to day first', SEP_1, DAY_FIRST, DAY_FIRST, true],
    ['9 January, month first, to day first', JAN_9, MONTH_FIRST, DAY_FIRST, true],
    ['15 September, month first, to day first', SEP_15, MONTH_FIRST, DAY_FIRST, true],
    ['15 September, General, to General', SEP_15, 0, 0, true],
    ['9 January, day first, to General', JAN_9, DAY_FIRST, 0, false],
    ['9 January, day first, to month first', JAN_9, DAY_FIRST, MONTH_FIRST, false],
    ['1 September, month first, to day first', SEP_1, MONTH_FIRST, DAY_FIRST, false],
    ['1 September, General, to day first', SEP_1, 0, DAY_FIRST, false],
  ])('copied: %s', async (_name, value, from, to, accepted) => {
    // D2 has no rule. B2 takes the value and the cell format of D2.
    const source = c('D2', value, { s: from });
    const { viewer } = await mount(dates([to], undefined, undefined, source));
    viewer.select(cell('D2'));
    const copy = viewer.copy();
    if (!copy.ok) throw new Error('copy');
    viewer.select(cell('B2'));
    const r = viewer.paste({ token: copy.content.token });
    if (!accepted) {
      expect(r).toMatchObject({ refusal: { code: 'data-validation', subject: 'Log!B2' } });
      expect([content(viewer, 'B2') === content(viewer, 'D2'), viewer.snapshot().canUndo]).toEqual([
        false,
        false,
      ]);
      return;
    }
    expect(r).toMatchObject({ ok: true });
    // The pasted cell gives one answer: a typed date reads in the same order.
    const shown = content(viewer, 'B2');
    expect(shown).toBe(content(viewer, 'D2'));
    expect(viewer.enterValue('', cell('B2')).ok).toBe(true);
    expect(enter(viewer, 'B2', shown!)).toBe(shown!);
  });

  test('the last value and the last format of a cell decide, and a clear hides no entry', () => {
    const read = readXlsx(dates([0, 0]));
    if (!read.ok) throw new Error('read');
    const store = new WorkbookDocumentStore(read.pkg);
    const target = { pkg: store.package, index: workbookIndex(store.package)!, store };
    const set = (value: number): WorkbookOp => ({
      op: 'setCellValue',
      sheet: 'Log',
      ref: 'B2',
      value: { type: 'number', value },
    });
    const as = (index: number): WorkbookOp => ({
      op: 'setCellFormatIndex',
      sheet: 'Log',
      ref: 'B2',
      index,
    });
    const check = (...ops: WorkbookOp[]) =>
      validationRefusal(target, ops, EN_US)?.code ?? 'accepted';
    expect(check(set(SEP_1), as(MONTH_FIRST), as(DAY_FIRST))).toBe('accepted');
    expect(check(set(SEP_1), as(DAY_FIRST), as(MONTH_FIRST))).toBe('data-validation');
    expect(check(as(DAY_FIRST), set(JAN_9), set(SEP_1))).toBe('accepted');
    expect(check(as(DAY_FIRST), set(SEP_1), set(JAN_9))).toBe('data-validation');
    // A format that does not exist is refused by the store, never read as another format here.
    expect(check(set(SEP_1), as(99))).toBe('bad-format');

    const part = { name: 'Log', partName: '/xl/worksheets/sheet1.xml' };
    const at = { rows: [{ first: 1, last: 1 }], cols: [{ first: 1, last: 1 }], anchors: [] };
    const clear = clearManyOps({ pkg: store.package, entry: part }, [at], 'contents');
    if ('refusal' in clear) throw new Error('clear');
    expect(clear.ops).toEqual([
      { op: 'setCellValue', sheet: 'Log', ref: 'B2', value: { type: 'empty' } },
    ]);
    expect(check(...clear.ops)).toBe('accepted');
    expect(check(...clear.ops, set(SEP_15 + 1))).toBe('data-validation');
    expect(check(set(SEP_15 + 1), ...clear.ops)).toBe('data-validation');
    expect(store.revision).toBe(0);
  });

  test('a paste over many date orders does not read very long lists for each order', async () => {
    // 32 lists of 1,900 dates: one order reads them all, and each further order reads them again.
    const long = (k: number) => `${k + 1}/1,1/1,${Array(1_900).fill('2/3').join(',')}`;
    const list = (k: number) => SHIFT.replace('Early,Late,Night', long(k));
    const orders = [
      'dd/mm/yyyy',
      'mm/dd/yyyy',
      'yyyy/mm/dd',
      'yyyy/dd/mm',
      'dd.mm.yyyy',
      'mm.dd.yyyy',
    ];
    const book = (lists: number) =>
      buildXlsx({
        sheets: [
          {
            name: 'Log',
            rows: orders.map((_, i) => row(i + 2, [c(`B${i + 2}`, 1, { s: i + 1 })])).join(''),
            afterMerges: `<dataValidations>${Array.from({ length: lists }, (_, k) => list(k)).join('')}</dataValidations>`,
          },
        ],
        styles: {
          numFmts: orders.map((o, i) => `<numFmt numFmtId="${164 + i}" formatCode="${o}"/>`),
          cellXfs: orders.map(
            (_, i) =>
              `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
          ),
        },
      });
    const text = orders.map(() => '1/1').join('\n');
    const { viewer } = await mount(book(32));
    viewer.select(cell('B2'));
    expect(said(viewer.paste({ text }))).toEndWith('Paste fewer cells.');
    // One value has one order, so the limit never refuses it.
    for (const i of orders.keys())
      expect(viewer.enterValue('1/1', cell(`B${i + 2}`)).ok).toBe(true);
    const few = await mount(book(2));
    few.viewer.select(cell('B2'));
    expect(few.viewer.paste({ text }).ok).toBe(true);
  });

  test('a cell whose format states no order reads the items in US English and in the locale', async () => {
    const { viewer } = await mount(dates([0]));
    expect(enter(viewer, 'B2', '2026-09-01')).toBe(REFUSED);
    viewer.setNumberLocale(DAY_FIRST_LOCALE);
    expect(viewer.enterValue('01/09/2026', cell('B2')).ok).toBe(true);
    expect(viewer.enterValue('2026-01-09', cell('B2')).ok).toBe(true);
    expect(enter(viewer, 'B2', '2026-01-15')).toBe(REFUSED);
  });

  // ECMA-376 gives a list item no order (`x:formula1`, Part 1, 18.3.1.44). A refusal that shows only
  // `06/12/2026` leads a user who means 6 December to save 12 June.
  describe('the message of a list with a date that can be two days', () => {
    const NO_TEXT = '';
    const DELIVERY = '05/12/2026,06/12/2026,15/12/2026';
    const book = (format: number, items = DELIVERY, error = NO_TEXT) =>
      dates([format], items, undefined, undefined, error);
    const listed = (items: string) =>
      `The edit was not applied: Log!B2 accepts only a value of this list. If a date has a form in parentheses, enter that form: ${items}. To cancel an open cell edit, press Escape.`;
    const plain = (items: string) =>
      `The edit was not applied: Log!B2 accepts only a value of this list: ${items}. To cancel an open cell edit, press Escape.`;
    const MONTHS = '05/12/2026 (2026-05-12), 06/12/2026 (2026-06-12), 15/12/2026 (2026-12-15)';
    const DAYS = '05/12/2026 (2026-12-05), 06/12/2026 (2026-12-06), 15/12/2026 (2026-12-15)';

    test.each([
      ['General', 0, '2026-12-06', MONTHS],
      ['month first', MONTH_FIRST, '2026-12-06', MONTHS],
      ['year first', YEAR_FIRST, '2026-12-06', MONTHS],
      ['day first', DAY_FIRST, '2026-06-12', DAYS],
    ])(
      'typed, %s: each form saves its day, and so does a list text that the cell reads as a date',
      async (_n, format, day, items) => {
        const { viewer } = await mount(book(format));
        const old = content(viewer, 'B2');
        expect(said(viewer.enterValue(day, cell('B2')))).toBe(listed(items));
        expect([content(viewer, 'B2'), viewer.snapshot().canUndo]).toEqual([old, false]);
        let shown = 0;
        for (const [, text, iso] of items.matchAll(/([\d/]+) \(([\d-]+)\)/g)) {
          shown += 1;
          expect(enter(viewer, 'B2', iso!)).toBe(iso!);
          // With the month first, 15/12/2026 is no date, so the cell saves its text.
          const saved = format !== DAY_FIRST && text === '15/12/2026' ? text : iso!;
          expect(enter(viewer, 'B2', text!)).toBe(saved);
        }
        expect(shown).toBe(3);
      }
    );

    test('the locale orders the days of a cell whose format has no order', async () => {
      const { viewer } = await mount(book(0));
      viewer.setNumberLocale(DAY_FIRST_LOCALE);
      expect(said(viewer.enterValue('2026-12-25', cell('B2')))).toBe(listed(DAYS));
      expect(enter(viewer, 'B2', '06/12/2026')).toBe('2026-12-06');
    });

    test('the 1904 date system, a time, and dates with a short year or none', async () => {
      const { viewer } = await mount(
        dates(
          [0],
          '06/12/2026 14:30,5/6/26,7.8.2026,1/2,2.5,10%',
          undefined,
          undefined,
          NO_TEXT,
          true
        )
      );
      const year = new Date().getFullYear();
      expect(said(viewer.enterValue('2026-12-06', cell('B2')))).toBe(
        listed(
          `06/12/2026 14:30 (2026-06-12 14:30), 5/6/26 (2026-05-06), 7.8.2026, 1/2 (${year}-01-02), 2.5, 10%`
        )
      );
      expect(enter(viewer, 'B2', '5/6/26')).toBe('2026-05-06');
    });

    test('a save and the own text of the rule show the days too', async () => {
      const { viewer } = await mount(book(0, '06/12/2026', ' error="Choose a delivery day."'));
      viewer.select(cell('B2'));
      viewer.beginEdit('2026-12-06', 'enter');
      expect(said(viewer.commitEdit())).toBe(
        'The edit was not applied: Log!B2 does not accept this value. Message in the workbook: “Choose a delivery day.” If a list date has a form in parentheses, enter that form: 06/12/2026 (2026-06-12). To cancel an open cell edit, press Escape.'
      );
      expect(viewer.save()).toBeNull();
      expect(refusalText(viewer.snapshot().refusal!, englishText)).toBe(
        'The workbook was not saved: Log!B2 does not accept the value of the cell edit. Message in the workbook: “Choose a delivery day.” If a list date has a form in parentheses, enter that form: 06/12/2026 (2026-06-12). Correct the value, or press Escape to cancel the edit, then save.'
      );
      const own = await mount(book(0, '06/12/2026'));
      own.viewer.select(cell('B2'));
      own.viewer.beginEdit('2026-12-06', 'enter');
      expect(own.viewer.save()).toBeNull();
      expect(refusalText(own.viewer.snapshot().refusal!, englishText)).toBe(
        'The workbook was not saved: Log!B2 accepts only a value of this list. If a date has a form in parentheses, enter that form: 06/12/2026 (2026-06-12). Correct the value, or press Escape to cancel the edit, then save.'
      );
    });

    /** Copy or cut D2, which has no rule, and paste it at B2. */
    const move = (v: XlsxEditorInstance, how: 'copy' | 'cut') => {
      v.select(cell('D2'));
      const taken = v[how]();
      if (!taken.ok) throw new Error(how);
      v.select(cell('B2'));
      return v.paste({ token: taken.content.token });
    };
    const notPasted = 'The cells were not pasted: Log!B2 accepts only a value of this list';
    const ENTER =
      'If a date has a form in parentheses, enter the form of the cell where you type. Then copy or cut Log!D2 again if you corrected it.';
    const FORM = 'If a date has a form in parentheses, enter that form';
    const twoWays = (items: string, source: string) =>
      `${notPasted}: ${items}. The source cell Log!D2 reads these dates in another way: ${source}. ${ENTER}`;
    const LIST = '05/12/2026,06/12/2026';
    const [MAY, DEC] = [
      '05/12/2026 (2026-05-12), 06/12/2026 (2026-06-12)',
      '05/12/2026 (2026-12-05), 06/12/2026 (2026-12-06)',
    ];
    const PLAIN = '05/12/2026, 06/12/2026';
    // The source holds 24 December, which no reading of the list has.
    const moved = (from: number, to: number, items = LIST, error = NO_TEXT) =>
      dates([to], items, undefined, c('D2', 46380, { s: from }), error);

    test.each([
      ['month first to day first', MONTH_FIRST, DAY_FIRST, twoWays(DEC, MAY)],
      ['year first to day first', YEAR_FIRST, DAY_FIRST, twoWays(DEC, MAY)],
      ['General to day first', 0, DAY_FIRST, twoWays(DEC, MAY)],
      ['day first to month first', DAY_FIRST, MONTH_FIRST, twoWays(MAY, DEC)],
      ['day first to General', DAY_FIRST, 0, twoWays(MAY, DEC)],
      ['Text to day first', TEXT, DAY_FIRST, twoWays(DEC, PLAIN)],
      ['month first to Text', MONTH_FIRST, TEXT, twoWays(PLAIN, MAY)],
      ['month first to General', MONTH_FIRST, 0, `${notPasted}. ${FORM}: ${MAY}.`],
      ['day first to day first', DAY_FIRST, DAY_FIRST, `${notPasted}. ${FORM}: ${DEC}.`],
      ['Text to Text', TEXT, TEXT, `${notPasted}: ${PLAIN}.`],
    ])(
      'a refused paste, %s: a corrected source saves the shown day',
      async (_n, from, to, text) => {
        for (const how of ['copy', 'cut'] as const) {
          const { viewer } = await mount(moved(from, to));
          const refused = move(viewer, how);
          expect(said(refused)).toBe(text);
          const params = (refused.ok ? undefined : refused.refusal.validation?.params)!;
          const forms = (list: string) =>
            list.split(', ').map((i) => /^(\S+)(?: \((\S+)\))?$/.exec(i)!.slice(1));
          for (const [item, form] of forms(params.items!)) {
            expect(enter(viewer, 'B2', item!)).toBe(form ?? item!);
            if (form) expect(enter(viewer, 'B2', form)).toBe(form);
            expect(viewer.enterValue('', cell('B2')).ok).toBe(true);
          }
          for (const [item, form] of forms(params.sourceItems ?? params.items!))
            for (const typed of form ? [item!, form] : [item!]) {
              const again = await mount(moved(from, to));
              expect(move(again.viewer, how).ok).toBe(false);
              expect(again.viewer.enterValue(typed, cell('D2')).ok).toBe(true);
              expect(move(again.viewer, how).ok).toBe(true);
              const saved = await mount(again.viewer.save()!);
              expect(content(saved.viewer, 'B2')).toBe(form ?? item!);
            }
        }
      }
    );

    test('a refused paste with the own text of the rule, and one of plain text', async () => {
      const own = ' error="Choose a delivery day."';
      const { viewer } = await mount(moved(MONTH_FIRST, DAY_FIRST, '06/12/2026', own));
      const start =
        'The cells were not pasted: Log!B2 does not accept this value. Message in the workbook: “Choose a delivery day.”';
      expect(said(move(viewer, 'copy'))).toBe(
        `${start} List for Log!B2: 06/12/2026 (2026-12-06). The source cell Log!D2 reads these dates in another way: 06/12/2026 (2026-06-12). ${ENTER}`
      );
      viewer.select(cell('B2'));
      expect(said(viewer.paste({ text: '2026-06-12' }))).toBe(
        `${start} If a list date has a form in parentheses, enter that form: 06/12/2026 (2026-12-06).`
      );
    });

    /** The parameters of a refusal. */
    const paramsOf = (r: EditResult) => (r.ok ? undefined : r.refusal.validation?.params)!;

    test('two long lists of a refused paste share the space of one', async () => {
      const items = Array.from({ length: 12 }, (_, i) => `${i + 1}/11/2026`).join(',');
      const { viewer } = await mount(moved(MONTH_FIRST, DAY_FIRST, items));
      const params = paramsOf(move(viewer, 'copy'));
      const names = (list: string) => list.split(', ').map((i) => i.split(' ')[0]);
      for (const list of [params.items!, params.sourceItems!]) {
        expect(list).toEndWith('), …');
        expect(list.length).toBeLessThanOrEqual(127);
      }
      // 11/11/2026 is one day in both orders, and each shown date has both readings.
      expect(names(params.items!)).toEqual(names(params.sourceItems!));
      expect(names(params.items!)).not.toContain('11/11/2026');
    });

    // Collections on each Monday and Thursday. Only the dates of January can be two days.
    const WEEKLY =
      '14/12/2026,17/12/2026,21/12/2026,24/12/2026,28/12/2026,31/12/2026,04/01/2027,07/01/2027';

    test('a refused paste shows first the dates that the source cell reads in another way', async () => {
      for (const how of ['copy', 'cut'] as const) {
        const { viewer } = await mount(moved(MONTH_FIRST, DAY_FIRST, WEEKLY));
        expect(enter(viewer, 'D2', '2026-12-25')).toBe('2026-12-25');
        const refused = move(viewer, how);
        const text = twoWays(
          '04/01/2027 (2027-01-04), 07/01/2027 (2027-01-07), 14/12/2026 (2026-12-14), 17/12/2026 (2026-12-17), 21/12/2026 (2026-12-21), …',
          '04/01/2027 (2027-04-01), 07/01/2027 (2027-07-01)'
        );
        expect(said(refused)).toBe(text);
        // The source cell takes its own form only, and the same refusal says why.
        expect(enter(viewer, 'D2', '2027-01-04')).toBe('2027-01-04');
        expect(said(move(viewer, how))).toBe(text);
        expect(enter(viewer, 'D2', '04/01/2027')).toBe('2027-04-01');
        expect(move(viewer, how).ok).toBe(true);
        const { viewer: saved } = await mount(viewer.save()!);
        expect(content(saved, 'B2')).toBe('2027-04-01');
        // The pasted cell has the format of the source now, and reads its next entry by it.
        expect(enter(saved, 'B2', '04/01/2027')).toBe('2027-04-01');
      }
    });

    test('one different date at the end of a long list shows, after a save too', async () => {
      const days = Array.from({ length: 60 }, (_, i) => `${13 + (i % 16)}/${1 + (i % 12)}/2026`);
      const items = ['Closed', ...days, ...days, '06/12/2026', '06/12/2026'].join(',');
      const { viewer } = await mount(moved(MONTH_FIRST, DAY_FIRST, items));
      expect(enter(viewer, 'D2', '2025-12-24')).toBe('2025-12-24');
      const check = (v: XlsxEditorInstance) => {
        const { items: shown, sourceItems } = paramsOf(move(v, 'copy'));
        expect(shown).toStartWith('06/12/2026 (2026-12-06), 13/1/2026 (2026-01-13), ');
        expect(shown).toEndWith('), …');
        expect(sourceItems).toBe('06/12/2026 (2026-06-12)');
        expect(shown!.length + sourceItems!.length).toBeLessThanOrEqual(255);
      };
      check(viewer);
      check((await mount(viewer.save()!)).viewer);
      // A typed entry has one reading: the date that can be two days still comes first, also in a
      // cell that saves the other dates as text.
      for (const [format, start] of [
        [DAY_FIRST, '06/12/2026 (2026-12-06), Closed, 13/1/2026 (2026-01-13), '],
        [MONTH_FIRST, '06/12/2026 (2026-06-12), 13/1/2026 (2026-01-13), '],
        [0, '06/12/2026 (2026-06-12), 13/1/2026 (2026-01-13), '],
      ] as const) {
        const own = await mount(book(format, items));
        const { items: typed } = paramsOf(own.viewer.enterValue('2025-12-24', cell('B2')));
        expect(typed).toStartWith(start);
        expect(typed).toEndWith('), …');
        expect(typed!.length).toBeLessThanOrEqual(255);
      }
    });

    test('a list that fits keeps its order, and shows a repeated item once', async () => {
      const { viewer } = await mount(book(DAY_FIRST, 'Late,15/12/2026,06/12/2026,late,15/12/2026'));
      expect(said(viewer.enterValue('2026-06-12', cell('B2')))).toBe(
        listed('Late, 15/12/2026 (2026-12-15), 06/12/2026 (2026-12-06)')
      );
      const words = await mount(book(0, 'Late,Early,Late'));
      expect(said(words.viewer.enterValue('Lunch', cell('B2')))).toBe(plain('Late, Early'));
    });

    describe('the source cell of a refused paste on another sheet', () => {
      /** Month-first dates in C2 and C4 of the sheet `Agency`, with the hidden row 3 between them. */
      const agency = () => {
        const at = (ref: string, day: number) => c(ref, day, { s: MONTH_FIRST });
        const rows =
          row(2, [at('C2', 46185)]) +
          row(3, [at('C3', 46185)], 'hidden="1"') +
          row(4, [at('C4', 46380)]);
        return dates([DAY_FIRST, DAY_FIRST], LIST, undefined, undefined, NO_TEXT, false, rows);
      };
      /** An editor after a copy of C2:C4, and its paste at B2 of the first sheet. */
      const copied = async (bytes = agency()) => {
        const { viewer } = await mount(bytes);
        viewer.setActiveSheet(1);
        viewer.select(cell('C2'), cell('C4'));
        const taken = viewer.copy();
        if (!taken.ok) throw new Error('copy');
        const paste = () => {
          viewer.setActiveSheet(0);
          viewer.select(cell('B2'));
          return viewer.paste({ token: taken.content.token });
        };
        return { viewer, paste };
      };
      const copy = `The cells were not pasted: Log!B3 accepts only a value of this list. The copy reads some list dates in another way. Type the date in Log!B3. ${FORM}: ${DEC}.`;

      test('has its name past a hidden row, after a rename, and after a save', async () => {
        const { viewer, paste } = await copied();
        expect(paramsOf(paste())).toEqual({
          subject: 'Log!B3',
          items: DEC,
          source: 'Agency!C4',
          sourceItems: MAY,
        });
        expect(viewer.renameSheet(1, 'Depot').ok).toBe(true);
        expect(paramsOf(paste()).source).toBe('Depot!C4');
        const again = await copied(viewer.save()!);
        expect(paramsOf(again.paste()).source).toBe('Depot!C4');
      });

      test('has no name after an insert of rows, which can move it', async () => {
        const { viewer, paste } = await copied();
        viewer.setActiveSheet(1);
        viewer.select(cell('A1'));
        expect(viewer.insertRows().ok).toBe(true);
        expect(said(paste())).toBe(copy);
      });

      test('gives no advice by the copied format when it has another format now', async () => {
        const { viewer, paste } = await copied();
        viewer.setActiveSheet(1);
        viewer.select(cell('C4'));
        expect(viewer.applyFormat({ numberFormat: { code: 'dd/mm/yyyy' } }).ok).toBe(true);
        expect(said(paste())).toBe(copy);
        // A new copy brings the new format, so both cells read the list in one way.
        viewer.setActiveSheet(1);
        viewer.select(cell('C4'));
        expect(enter(viewer, 'C4', '06/12/2026')).toBe('2026-12-06');
        const taken = viewer.copy();
        viewer.setActiveSheet(0);
        viewer.select(cell('B3'));
        expect(viewer.paste({ token: taken.ok ? taken.content.token : '' }).ok).toBe(true);
        expect(content(viewer, 'B3')).toBe('2026-12-06');
      });

      test('shows the own text of the rule with the advice for the cell', async () => {
        const bytes = dates(
          [DAY_FIRST],
          LIST,
          undefined,
          undefined,
          ' error="Choose a delivery day."',
          false,
          row(2, [c('C2', 46380, { s: MONTH_FIRST })])
        );
        const { viewer, paste } = await copied(bytes);
        viewer.setActiveSheet(1);
        viewer.select(cell('A1'));
        expect(viewer.insertRows().ok).toBe(true);
        expect(said(paste())).toBe(
          `The cells were not pasted: Log!B2 does not accept this value. Message in the workbook: “Choose a delivery day.” The copy reads some list dates in another way. Type the date in Log!B2. ${FORM}: ${DEC}.`
        );
      });
    });

    test('a list with only dates that the cell saves as text shows the form to enter', async () => {
      const { viewer } = await mount(book(0, '15/12/2026,7.8.2026'));
      expect(said(viewer.enterValue('2026-12-14', cell('B2')))).toBe(
        listed('15/12/2026 (2026-12-15), 7.8.2026')
      );
      expect(enter(viewer, 'B2', '2026-12-15')).toBe('2026-12-15');
    });

    test.each([
      ['dates with the year first', 0, '2026-12-05,2026/12/06'],
      ['dates with one day only', 0, '12/15/2026,12/12/2026'],
      ['no dates', 0, '2.5,10%,1 1/2,Late'],
      ['a cell with the Text format', TEXT, DELIVERY],
    ])('%s keep the short message', async (_name, format, items) => {
      const { viewer } = await mount(book(format, items));
      expect(said(viewer.enterValue('2026-12-24', cell('B2')))).toBe(
        plain(items.replaceAll(',', ', '))
      );
    });

    test('a long list is cut between two dates, never inside a day', async () => {
      const items = Array.from({ length: 28 }, (_, i) => `${i + 1}/12/2026`);
      const { viewer } = await mount(book(0, items.join(',')));
      const r = viewer.enterValue('2026-12-06', cell('B2'));
      const shown = r.ok ? '' : r.refusal.validation!.params!.items!;
      expect(shown).toMatch(/^1\/12\/2026 \(2026-01-12\), .*\d\d-12\), …$/);
      expect(shown.length).toBeLessThanOrEqual(255);
    });
  });

  test('items that are no dates read as before in a day-first cell', async () => {
    const { viewer } = await mount(dates([DAY_FIRST], '10%,2.5,1 1/2,Late'));
    viewer.setNumberLocale({ ...DAY_FIRST_LOCALE, decimal: ',', group: '.' });
    for (const text of ['10%', '2,5', '1 1/2', 'late'])
      expect(viewer.enterValue(text, cell('B2')).ok).toBe(true);
    for (const text of ['3', '1/2', 'Early']) expect(enter(viewer, 'B2', text)).toBe(REFUSED);
  });
});
