// Data validation at entry (`x:dataValidation`, `CT_DataValidation`, ECMA-376 Part 1, 18.3.1.32)
// in a happy-dom window: a typed value, the formula bar, `enterValue`, and each lane of a paste
// refuse a value that a checked rule excludes, as a whole. Undo, a clear, a save, and the rules
// that are not checked stay as they were.

import { afterEach, describe, expect, test } from 'bun:test';
import { mountConnected } from './connected-mount.ts';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import {
  connectEditor,
  refusalText,
  type ClientMessage,
  type EditResult,
  type XlsxEditorInstance,
} from '../index.ts';
import { englishText } from '../english.ts';
import { MAX_VALIDATION_CHECKS } from '../entry-validation.ts';
import { EN_US } from '../../cascade/index.ts';
import { MAX_VALIDATION_RANGES } from '../../cascade/data-validation.ts';
import { attr, child, readXlsx, xmlPartOf } from '../../store/index.ts';
import { MAX_COMMAND_OPS } from '../connection/inputs.ts';
import { ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const SHIFT =
  '<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Shift" error="Use Early, Late or Night." sqref="B2:B9"><formula1>"Early,Late,Night"</formula1></dataValidation>';
const WEIGHT =
  '<dataValidation type="decimal" operator="greaterThanOrEqual" allowBlank="1" showErrorMessage="1" sqref="C2:C9"><formula1>0</formula1></dataValidation>';

const rows =
  row(1, [c('A1', 'Item'), c('B1', 'Shift'), c('C1', 'Weight')]) +
  row(2, [c('A2', 'Flour'), c('B2', 'Early'), c('C2', 4.5)]) +
  row(3, [c('A3', 'Butter'), c('B3', 'Late'), c('C3', 1)]);

const log = (rules = SHIFT + WEIGHT, sheet: Partial<FixtureSheet> = {}) =>
  buildXlsx({
    sheets: [
      {
        name: 'Log',
        rows,
        afterMerges: `<dataValidations count="2">${rules}</dataValidations>`,
        ...sheet,
      },
    ],
  });

const mount = (bytes = log()) => mountConnected(viewers, bytes);
const cell = (ref: string) => ({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
const content = (v: XlsxEditorInstance, ref: string) => {
  v.select(cell(ref));
  return v.snapshot().activeCell?.content;
};
const said = (r: EditResult) => (r.ok ? null : refusalText(r.refusal, englishText));

describe('one entered value', () => {
  test('the cell editor keeps a refused value open, and Escape gives the old value back', async () => {
    const { viewer } = await mount();
    viewer.select(cell('B2'));
    viewer.beginEdit('Lunch', 'enter');
    const r = viewer.commitEdit();
    expect(r).toMatchObject({ ok: false, refusal: { code: 'data-validation', subject: 'Log!B2' } });
    expect(said(r)).toBe(
      'The edit was not applied: Log!B2 does not accept this value. Message in the workbook: “Use Early, Late or Night.” To cancel an open cell edit, press Escape.'
    );
    expect(viewer.snapshot()).toMatchObject({ editing: true, editText: 'Lunch', canUndo: false });
    expect(viewer.save()).toBeNull();
    expect(refusalText(viewer.snapshot().refusal!, englishText)).toBe(
      'The workbook was not saved: Log!B2 does not accept the value of the cell edit. Message in the workbook: “Use Early, Late or Night.” Correct the value, or press Escape to cancel the edit, then save.'
    );
    viewer.cancelEdit();
    expect(content(viewer, 'B2')).toBe('Early');
    expect(viewer.snapshot().refusal).toBeNull();
  });

  test('a good value commits after a refused one, and undo and redo do not check', async () => {
    const { viewer } = await mount();
    viewer.select(cell('C2'));
    viewer.setEditText('-5');
    expect(said(viewer.commitEdit())).toBe(
      'The edit was not applied: Log!C2 accepts only a number of at least 0. To cancel an open cell edit, press Escape.'
    );
    viewer.setEditText('5');
    expect(viewer.commitEdit().ok).toBe(true);
    expect(content(viewer, 'C2')).toBe('5');
    expect(viewer.undo().ok && viewer.redo().ok).toBe(true);
    expect(content(viewer, 'C2')).toBe('5');
  });

  test('a value that already breaks a rule survives undo, redo, and its own text', async () => {
    const { viewer } = await mount(log(undefined, { rows: row(2, [c('B2', 'Lunch')]) }));
    expect(viewer.enterValue('Lunch', cell('B2')).ok).toBe(true);
    expect(viewer.enterValue('Late', cell('B2')).ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect(content(viewer, 'B2')).toBe('Lunch');
  });

  test('the cells next to the ranges, formulas, blanks, and clears stay free', async () => {
    const { viewer } = await mount();
    for (const [ref, text] of [
      ['B1', 'Lunch'],
      ['B10', 'Lunch'],
      ['D2', '-5'],
      ['C4', '=C2*-1'],
      ['B2', ''],
    ] as const)
      expect(viewer.enterValue(text, cell(ref)).ok).toBe(true);
    viewer.select(cell('C2'));
    expect(viewer.clearValues().ok).toBe(true);
  });

  test('without allowBlank an empty entry is refused, and a clear still applies', async () => {
    const { viewer } = await mount(log(WEIGHT.replace('allowBlank="1" ', '')));
    expect(said(viewer.enterValue('', cell('C2')))).toBe(
      'The edit was not applied: Log!C2 cannot be empty. To cancel an open cell edit, press Escape.'
    );
    viewer.select(cell('C2'));
    expect(viewer.clearValues().ok).toBe(true);
    expect(content(viewer, 'C2')).toBe('');
  });

  test('a rule that needs a calculation or shows no alert refuses nothing', async () => {
    const { viewer } = await mount(
      log(
        SHIFT.replace('"Early,Late,Night"', '$E$1:$E$3') +
          WEIGHT.replace('showErrorMessage="1" ', '')
      )
    );
    expect(viewer.enterValue('Lunch', cell('B2')).ok).toBe(true);
    expect(viewer.enterValue('-5', cell('C2')).ok).toBe(true);
  });

  test('typed forms are read in the number locale, and so are list items', async () => {
    const { viewer } = await mount(
      log(
        WEIGHT.replace('<formula1>0<', '<formula1>0.5<') +
          SHIFT.replace('Early,Late,Night', '10%,2.5').replace(/ error="[^"]*"/, '')
      )
    );
    viewer.setNumberLocale({ decimal: ',', group: '.' });
    expect(viewer.enterValue('0,75', cell('C2')).ok).toBe(true);
    expect(said(viewer.enterValue('0,25', cell('C2')))).toContain('a number of at least 0,5. ');
    expect(viewer.enterValue('2,5', cell('B2')).ok).toBe(true);
    expect(viewer.enterValue('10%', cell('B3')).ok).toBe(true);
    expect(said(viewer.enterValue('3', cell('B2')))).toContain('a value of this list: 10%, 2.5. ');
  });

  test('with a decimal comma, a text with a decimal point is no number for a rule', async () => {
    const list = SHIFT.replace('Early,Late,Night', '2.5').replace(/ error="[^"]*"/, '');
    const { viewer } = await mount(log(WEIGHT + list));
    viewer.setNumberLocale({ decimal: ',', group: '.' });
    // The cell stores `0.75` as text, so a total leaves it out.
    expect(said(viewer.enterValue('0.75', cell('C2')))).toContain('a number of at least 0. ');
    viewer.select(cell('C2'));
    expect(viewer.paste({ text: '1\n0.75' })).toMatchObject({ refusal: { subject: 'Log!C3' } });
    expect([content(viewer, 'C2'), content(viewer, 'C3')]).toEqual(['4,5', '1']);
    expect(viewer.enterValue('0,75', cell('C2')).ok).toBe(true);
    expect(content(viewer, 'C2')).toBe('0,75');
    // The text of a list item still matches as text.
    expect(viewer.enterValue('2.5', cell('B2')).ok).toBe(true);
    viewer.setNumberLocale(EN_US);
    expect(viewer.enterValue('0.75', cell('C2')).ok).toBe(true);
  });

  test('the text of the file is shown as short plain text', async () => {
    const error = `a_x000D__x000A_b\u202E {subject} &lt;img&gt; ${'x'.repeat(400)}`;
    const { viewer } = await mount(log(SHIFT.replace(/error="[^"]*"/, `error="${error}"`)));
    const text = said(viewer.enterValue('Lunch', cell('B2')))!;
    expect(text).toContain('“a b {subject} <img> xxx');
    expect(text).not.toContain('\u202E');
    expect(text.length).toBeLessThan(450);
  });

  test('a save names the cell and the accepted numbers', async () => {
    const { viewer } = await mount();
    viewer.select(cell('C2'));
    viewer.beginEdit('-5', 'enter');
    expect(viewer.save()).toBeNull();
    expect(refusalText(viewer.snapshot().refusal!, englishText)).toBe(
      'The workbook was not saved: Log!C2 accepts only a number of at least 0. Correct the value, or press Escape to cancel the edit, then save.'
    );
  });

  test('a cell with the Text format accepts a number that the rule accepts', async () => {
    const { viewer } = await mount();
    viewer.select(cell('C2'));
    expect(viewer.applyFormat({ numberFormat: { id: 49 } }).ok).toBe(true);
    expect(viewer.enterValue('5', cell('C2')).ok).toBe(true);
    expect(viewer.enterValue("'6", cell('C3')).ok).toBe(true);
    for (const t of ['-5', 'five', '#N/A'])
      expect(viewer.enterValue(t, cell('C2'))).toMatchObject({
        refusal: { code: 'data-validation', subject: 'Log!C2' },
      });
    expect([content(viewer, 'C2'), content(viewer, 'C3')]).toEqual(['5', "'6"]);
  });

  test('the text of a date with one order is no number for a comparison', async () => {
    const { viewer } = await mount();
    expect(viewer.enterValue('15/09/2026', cell('C2'))).toMatchObject({
      refusal: { code: 'data-validation', subject: 'Log!C2' },
    });
  });

  test('each checked rule of a cell applies', async () => {
    const top = WEIGHT.replace('greaterThanOrEqual', 'lessThan').replace('>0<', '>10<');
    const { viewer } = await mount(log(WEIGHT + top));
    expect(viewer.enterValue('5', cell('C2')).ok).toBe(true);
    expect(said(viewer.enterValue('-1', cell('C2')))).toContain('of at least 0.');
    expect(said(viewer.enterValue('10', cell('C2')))).toContain('less than 10.');
  });

  test('a locked cell keeps its own reason', async () => {
    const { viewer } = await mount(
      log(undefined, {
        afterMerges: `<sheetProtection sheet="1"/><dataValidations>${SHIFT}</dataValidations>`,
      })
    );
    const r = viewer.enterValue('Lunch', cell('B2'));
    expect(r).toMatchObject({ ok: false, refusal: { code: 'locked' } });
  });
});

describe('a paste', () => {
  test('a refusal gives no advice about a cell edit, which no paste has', async () => {
    const { viewer } = await mount();
    for (const [ref, text, message] of [
      ['C2', '-5', 'Log!C2 accepts only a number of at least 0.'],
      [
        'B2',
        'Lunch',
        'Log!B2 does not accept this value. Message in the workbook: “Use Early, Late or Night.”',
      ],
    ] as const) {
      viewer.select(cell(ref));
      expect(said(viewer.paste({ text }))).toBe(`The cells were not pasted: ${message}`);
    }
  });

  test('one bad value refuses the whole block, and names the first bad cell by row', async () => {
    const { viewer } = await mount();
    viewer.select(cell('A2'));
    const r = viewer.paste({ text: 'Milk\tNight\t3\r\nSalt\tLate\t-1\r\nYeast\tLunch\t2' });
    expect(r).toMatchObject({ ok: false, refusal: { code: 'data-validation', subject: 'Log!C3' } });
    expect(viewer.snapshot().canUndo).toBe(false);
    expect(content(viewer, 'A2')).toBe('Flour');
    viewer.select(cell('A2'));
    expect(viewer.paste({ text: 'Milk\tNight\t3\r\nSalt\tLate\t1' }).ok).toBe(true);
    expect(content(viewer, 'C3')).toBe('1');
    expect(viewer.undo().ok).toBe(true);
    expect([content(viewer, 'A2'), content(viewer, 'C3')]).toEqual(['Flour', '1']);
  });

  test('a copy and a cut into a rule are checked, and a refused cut can paste elsewhere', async () => {
    const { viewer } = await mount();
    viewer.select(cell('A2'));
    const cut = viewer.cut();
    if (!cut.ok) throw new Error('cut');
    viewer.select(cell('B4'));
    expect(viewer.paste({ token: cut.content.token }).ok).toBe(false);
    expect(content(viewer, 'A2')).toBe('Flour');
    viewer.select(cell('E4'));
    expect(viewer.paste({ token: cut.content.token }).ok).toBe(true);
    expect([content(viewer, 'A2'), content(viewer, 'E4')]).toEqual(['', 'Flour']);
  });

  test('a record paste keeps an old value that breaks a rule, in both lanes', async () => {
    // B2 and B3 are plain text and rich text of one value. C2 and C3 hold one error.
    const old =
      row(2, [c('A2', 'Flour'), c('B2', 'Lunch'), '<c r="C2" t="e"><v>#N/A</v></c>']) +
      row(3, [
        c('A3', 'Butter'),
        '<c r="B3" t="inlineStr"><is><r><t>Lun</t></r><r><t>ch</t></r></is></c>',
        '<c r="C3" t="e"><v>#N/A</v></c>',
      ]);
    const { viewer } = await mount(log(undefined, { rows: old }));
    viewer.select(cell('A2'), cell('C2'));
    const copy = viewer.copy();
    if (!copy.ok) throw new Error('copy');
    viewer.select(cell('A3'));
    expect(viewer.paste({ token: copy.content.token })).toMatchObject({ ok: true });
    expect(content(viewer, 'A3')).toBe('Flour');
    expect(viewer.undo().ok).toBe(true);
    viewer.select(cell('A3'));
    expect(viewer.paste({ text: 'Salt\tLunch\t#N/A' })).toMatchObject({ ok: true });
    expect([content(viewer, 'A3'), content(viewer, 'B3')]).toEqual(['Salt', 'Lunch']);
    // The same record over a good row enters a bad value, and nothing of it applies.
    viewer.select(cell('A4'));
    expect(viewer.paste({ token: copy.content.token })).toMatchObject({
      ok: false,
      refusal: { code: 'data-validation', subject: 'Log!B4' },
    });
    expect(content(viewer, 'A4')).toBe('');
  });

  test('the result of a formula is not an old value', async () => {
    const formula = row(2, [c('A2', 1), '<c r="B2" t="str"><f>"Lunch"</f><v>Lunch</v></c>']);
    const { viewer } = await mount(log(undefined, { rows: formula }));
    expect(viewer.enterValue('Lunch', cell('B2'))).toMatchObject({
      refusal: { code: 'data-validation', subject: 'Log!B2' },
    });
    expect(content(viewer, 'B2')).toBe('="Lunch"');
  });

  test('an empty copied cell over an empty cell enters nothing', async () => {
    const { viewer } = await mount(log(WEIGHT.replace('allowBlank="1" ', '')));
    viewer.select(cell('E1'));
    const copy = viewer.copy();
    if (!copy.ok) throw new Error('copy');
    viewer.select(cell('C5'));
    expect(viewer.paste({ token: copy.content.token }).ok).toBe(true);
    viewer.select(cell('C2'));
    expect(viewer.paste({ token: copy.content.token })).toMatchObject({
      refusal: { code: 'data-validation', subject: 'Log!C2' },
    });
  });

  test('many small rules cost one check for each range, and too many checks are refused', async () => {
    const one = (sqref: string) => WEIGHT.replace('C2:C9', sqref);
    const small = Array.from({ length: 5_000 }, (_, i) => one(`C${i + 1}`)).join('');
    const many = await mount(log(small));
    many.viewer.select(cell('C1'));
    const lines = Array.from({ length: 5_000 }, (_, i) => String(i));
    expect(many.viewer.paste({ text: lines.join('\n') }).ok).toBe(true);
    expect(many.viewer.paste({ text: [...lines.slice(1), '-1'].join('\n') })).toMatchObject({
      refusal: { subject: 'Log!C5000' },
    });

    // One value stays inside the limit for any rules (`MAX_VALIDATION_RANGES`); a paste may not.
    expect(MAX_VALIDATION_RANGES).toBeLessThan(MAX_VALIDATION_CHECKS);
    const wide = one('A1:XFD1048576').repeat(Math.ceil(MAX_VALIDATION_CHECKS / 5_000) + 1);
    const { viewer } = await mount(log(wide));
    viewer.select(cell('C1'));
    expect(said(viewer.paste({ text: lines.join('\n') }))).toEndWith('Paste fewer cells.');
    expect(viewer.enterValue('1', cell('C1')).ok).toBe(true);
  });
});

// Many hidden rows (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73) split a clear into more
// pieces than it has ranges for: it then writes one empty `setCellValue` for each cell, as an empty
// entry does.
describe('a clear over many hidden rows, with no allowBlank', () => {
  const PIECES = 33;
  const LAST = `B${PIECES * 2}`;
  const strict = SHIFT.replace('allowBlank="1" ', '').replace('B2:B9', 'B2:B500');
  /** Column B holds Early in each shown row and Late in each hidden row between them. */
  const filtered = async () => {
    const lines = Array.from({ length: PIECES * 2 }, (_, i) =>
      row(i + 2, [c(`B${i + 2}`, i % 2 ? 'Late' : 'Early')], i % 2 ? 'hidden="1"' : '')
    );
    const { viewer } = await mount(log(strict, { rows: lines.join('') }));
    viewer.select(cell('B2'), cell(LAST));
    return viewer;
  };
  const ends = (v: XlsxEditorInstance) => ['B2', 'B3', LAST].map((ref) => content(v, ref));

  test.each(['clearValues', 'clearAll'] as const)('%s applies', async (command) => {
    const viewer = await filtered();
    expect(viewer.snapshot().clearValuesRefusal).toBeNull();
    expect(viewer[command]()).toMatchObject({ ok: true });
    expect(ends(viewer)).toEqual(['', 'Late', '']);
    expect(viewer.undo().ok).toBe(true);
    expect(ends(viewer)).toEqual(['Early', 'Late', 'Early']);
  });

  test('a cut clears its source, and its pasted cells stay checked', async () => {
    const viewer = await filtered();
    // An empty cell in the cut block enters an empty value over a shown Early.
    expect(viewer.enterValue('Early', cell('C2')).ok).toBe(true);
    viewer.select(cell('B2'), { row: cell(LAST).row, col: 3 });
    const cut = viewer.cut();
    if (!cut.ok) throw new Error('cut');
    // C2 holds text and C4 is empty, so a paste one column to the left empties B4.
    viewer.select(cell('A2'));
    expect(viewer.paste({ token: cut.content.token })).toMatchObject({
      ok: false,
      refusal: { code: 'data-validation', subject: 'Log!B4' },
    });
    expect(ends(viewer)).toEqual(['Early', 'Late', 'Early']);
    viewer.select(cell('F2'));
    expect(viewer.paste({ token: cut.content.token })).toMatchObject({ ok: true });
    expect(ends(viewer)).toEqual(['', 'Late', '']);
    expect([content(viewer, 'F2'), content(viewer, 'F4')]).toEqual(['Early', 'Early']);
  });

  test('a typed empty entry and an empty pasted cell stay refused', async () => {
    const viewer = await filtered();
    const refused = { ok: false, refusal: { code: 'data-validation', subject: 'Log!B2' } };
    expect(viewer.enterValue('', cell('B2'))).toMatchObject(refused);
    viewer.select(cell('E2'));
    const copy = viewer.copy();
    if (!copy.ok) throw new Error('copy');
    viewer.select(cell('B2'));
    expect(viewer.paste({ token: copy.content.token })).toMatchObject(refused);
    viewer.select(cell('A2'));
    expect(viewer.paste({ text: 'x\t' })).toMatchObject(refused);
    expect(content(viewer, 'A2')).toBe('');
  });

  test('a connected session sends the clear as one command', async () => {
    const viewer = await filtered();
    const sent: ClientMessage[] = [];
    const r = connectEditor(viewer, {
      transport: { send: (msg) => sent.push(msg) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    r.connection.receive(opened(1));
    const before = sent.length;
    expect(viewer.enterValue('', cell('B2'))).toMatchObject({
      refusal: { code: 'data-validation' },
    });
    expect(sent.length).toBe(before);
    viewer.select(cell('B2'), cell(LAST));
    expect(viewer.clearValues()).toMatchObject({ ok: true });
    expect(sent.length).toBe(before + 1);
    expect(sent.at(-1)).toMatchObject({ command: { ops: { length: PIECES } } });
    r.connection.receive(receipt(1, 1));
    expect(ends(viewer)).toEqual(['', 'Late', '']);
  });
});

test('a save keeps every rule, and the reopened workbook checks again', async () => {
  const other =
    '<dataValidation type="custom" showErrorMessage="1" sqref="D2:D9"><formula1>D2&gt;C2</formula1></dataValidation>';
  const { viewer } = await mount(log(SHIFT + WEIGHT + other));
  expect(viewer.enterValue('Lunch', cell('B2')).ok).toBe(false);
  expect(viewer.enterValue('Night', cell('B2')).ok).toBe(true);
  const bytes = viewer.save()!;
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('reopen');
  const list = child(xmlPartOf(read.pkg, '/xl/worksheets/sheet1.xml')!.root, 'x:dataValidations')!;
  expect(
    list.children.flatMap((n) =>
      n.type === 'element' ? [[attr(n, 'type'), attr(n, 'sqref')]] : []
    )
  ).toEqual([
    ['list', 'B2:B9'],
    ['decimal', 'C2:C9'],
    ['custom', 'D2:D9'],
  ]);
  const again = await mount(bytes);
  expect(content(again.viewer, 'B2')).toBe('Night');
  expect(again.viewer.enterValue('Lunch', cell('B2')).ok).toBe(false);
});

test('a connected session sends no refused value', async () => {
  const { viewer } = await mount();
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (msg) => sent.push(msg) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const before = sent.length;
  expect(viewer.enterValue('-5', cell('C2'))).toMatchObject({
    refusal: { code: 'data-validation' },
  });
  expect(sent.length).toBe(before);
  expect(viewer.enterValue('5', cell('C2')).ok).toBe(true);
  expect(sent.length).toBe(before + 1);
  r.connection.receive(receipt(1, 1));
  expect(content(viewer, 'C2')).toBe('5');
});

test('a connected session with a waiting edit takes an old value, and refuses what it cannot send first', async () => {
  const { viewer } = await mount(
    log(undefined, { rows: row(2, [c('A2', 'Flour'), c('B2', 'Lunch')]) })
  );
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (msg) => sent.push(msg) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  expect(viewer.enterValue('Rye', cell('A2')).ok).toBe(true);
  expect(viewer.enterValue('Lunch', cell('B2')).ok).toBe(true);
  const before = sent.length;
  // The typed percent also sets a number format, which a connected session cannot send.
  expect(viewer.enterValue('-5%', cell('C2'))).toMatchObject({
    refusal: { code: 'not-editable', detail: 'connected-unsupported' },
  });
  expect(sent.length).toBe(before);
});

test('a connected session refuses a paste past its op limit for that reason first', async () => {
  const { viewer } = await mount();
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (msg) => sent.push(msg) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const before = sent.length;
  const paste = (lines: number, first: string) => {
    viewer.select(cell('C2'));
    return viewer.paste({ text: [first, ...Array(lines - 1).fill('2')].join('\n') });
  };
  for (const first of ['-5', '5'])
    expect(paste(MAX_COMMAND_OPS + 1, first)).toMatchObject({
      ok: false,
      refusal: { code: 'not-editable', detail: 'command-too-large' },
    });
  expect(paste(MAX_COMMAND_OPS, '-5')).toMatchObject({
    ok: false,
    refusal: { code: 'data-validation', subject: 'Log!C2' },
  });
  expect(sent.length).toBe(before);
  expect(paste(MAX_COMMAND_OPS, '5').ok).toBe(true);
  expect(sent.length).toBe(before + 1);
});
