// The caution for a word of a committed formula that is not a name of the workbook
// (`formula-caution.ts`), such as `Kitchen` in `=SUMIF(C5:C24,Kitchen,D5:D24)`. Text is a
// string-constant (ECMA-376 Part 1, 18.17.2.1) and needs double quotes. Without them it is a name, in
// any case (18.17.2.5), which the user can define later (`CT_DefinedName`, 18.2.5). So the store
// takes the formula, and the status strip explains it. The standard does not say how an editor tells
// the user: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { tablePreviewWorkbook } from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import { withFormulaCorrection } from '../formula-correction.ts';
import { englishText } from '../english.ts';
import { formulaCautionText, cautionFor } from '../formula-caution.ts';
import {
  connectEditor,
  refusalText,
  statusSlice,
  statusView,
  type ClientMessage,
  type XlsxEditorInstance,
} from '../index.ts';
import { mountConnected } from './connected-mount.ts';
import {
  content,
  D1,
  destroyEditors,
  key,
  type Mounted,
  mount,
  open,
  SHEET,
  type,
} from './formula-draft-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  destroyEditors();
  for (const v of viewers.splice(0)) v.destroy();
});

const sourceOf = (bytes: Uint8Array) => {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return { pkg: read.pkg, index: workbookIndex(read.pkg)!, sheet: 0 };
};
const NAMES =
  '<definedName name="Rate">Costs!$B$2</definedName>' +
  '<definedName name="Local" localSheetId="0">Costs!$B$3</definedName>' +
  '<definedName name="Away" localSheetId="1">Other!$A$1</definedName>' +
  '<definedName name="Secret" hidden="1">Costs!$B$4</definedName>' +
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Fallback><definedName name="Branch">Costs!$B$2</definedName></mc:Fallback></mc:AlternateContent>';
const PLAIN = sourceOf(
  buildXlsx({ sheets: [SHEET, { name: 'Other', rows: '' }], definedNames: NAMES })
);

/** `kind name +others` of a draft, or null. */
const found = (text: string, before = '', source = PLAIN) => {
  const f = cautionFor(text, before, source);
  return f && `${f.kind} ${f.name}${f.others ? ` +${f.others}` : ''}`;
};

describe('the word and its kind', () => {
  test.each([
    // A place of the call that takes text.
    ['=SUMIF(C5:C24,Kitchen,D5:D24)', 'text Kitchen'],
    ['=countif( C5:C24 , kitchen )', 'text kitchen'],
    ['=SUMIFS(D5:D24,C5:C24,Kitchen,B5:B24,Paid)', 'text Kitchen +1'],
    ['=IF(D5>40,yes,no)', 'text yes +1'],
    ['=IF(D5>40,yes,YES)', 'text yes'],
    ['=IFERROR(D5/B5,none)', 'text none'],
    ['=CONCATENATE(B2,kg)', 'text kg'],
    // Words with spaces between them are one text.
    ['=SUMIF(C5:C24,Food Cost,D5:D24)', 'text Food Cost'],
    // A comparison and a join of text.
    ['=IF(C5=Kitchen,1,0)', 'text Kitchen'],
    ['=Kitchen=C5', 'text Kitchen'],
    ['=B2&total', 'text total'],
    // An `x` between cells or before a number.
    ['=D5xE5', 'multiply D5xE5'],
    ['=d5Xe5', 'multiply d5Xe5'],
    ['=D5x2', 'multiply D5x2'],
    ['=XX5xE5', 'multiply XX5xE5'],
    ['=X5xXFD8', 'multiply X5xXFD8'],
    ['=D5x20x2', 'name D5x20x2'],
    ['=D5xXFE8', 'name D5xXFE8'],
    ['=D5x20kg', 'name D5x20kg'],
    ['=SUM(D5xE5,1)', 'multiply D5xE5'],
    // A size can be a text of a list.
    ['=SUMIF(C5:C24,M8x20,D5:D24)', 'text M8x20'],
    // A unit after a value.
    ['=D5 kg', 'join kg'],
    ['=D5+E5 kg', 'join kg'],
    // No place for text: the word can be a mistake or a name to come.
    ['=total', 'name total'],
    ['=total*2', 'name total'],
    ['=SUM(total)', 'name total'],
    ['=IF(total>40,1,0)', 'name total'],
  ])('%s', (text, expected) => expect(found(text)).toBe(expected));

  test.each([
    '=SUMIF(C5:C24,"Kitchen",D5:D24)',
    '=IF(D5>40,"yes","no")',
    '=D5*E5',
    '=TRUE',
    '=SUM(C5:C24)',
    'total',
    // A formula that the store refuses.
    '=SUMIF(C5:C24,Kitchen',
    // Names of the workbook, in any case: for the workbook, one sheet, another sheet, and some readers.
    '=Rate*2',
    '=rate',
    '=LOCAL',
    '=away',
    '=branch',
    // A sheet before the name, reserved names, and names of an extension.
    '=Other!Away',
    '=Other!Nothing',
    '=_xlnm.Print_Area',
    '=_xlfn.SINGLE(B2)',
  ])('no caution: %s', (text) => expect(found(text)).toBeNull());

  test('a hidden name gives no caution, so nothing says that the word is free or taken', () => {
    expect(found('=SUMIF(C5:C24,secret,D5:D24)')).toBeNull();
    // Another unknown word shows, and the count leaves the hidden name out.
    expect(found('=IF(B2>1,secret,no)')).toBe('text no');
  });

  test('the names of a table are not unknown', () => {
    const source = sourceOf(buildXlsx(tablePreviewWorkbook()));
    for (const text of [
      '=ROWS(Items)',
      '=ROWS(items)',
      '=SUM(Items[Qty])',
      '=SUM(ITEMS[[#All],[Qty]])',
    ])
      expect([text, found(text, '', source)]).toEqual([text, null]);
    expect(found('=SUMIF(Items[Qty],Itemz)', '', source)).toBe('text Itemz');
  });

  test('a word that the formula had at the start of the edit stays quiet', () => {
    expect(found('=Legacy+B2', '=Legacy+B1')).toBeNull();
    expect(found('=legacy+Other_1', '=Legacy+B1')).toBe('name Other_1');
    // Text of the cell is no formula, so its words do not count.
    expect(found('=Legacy', 'Legacy')).toBe('name Legacy');
  });

  test('the words of the message match the place', () => {
    const say = (text: string) =>
      formulaCautionText({ ref: 'D8', ...cautionFor(text, '', PLAIN)! }, englishText);
    expect(say('=SUMIF(C5:C24,Kitchen,D5:D24)')).toEqual({
      text: 'The formula in D8 uses Kitchen, which is not a name in this workbook. Put text in double quotes, like "Kitchen".',
      brief: 'D8: Kitchen is not a name in this workbook.',
    });
    expect(say('=IF(D5>40,yes,no)').text).toEndWith(
      'like "yes". 1 other word in the formula is not a name in this workbook.'
    );
    expect(say('=D5xE5').text).toEndWith('To multiply, use an asterisk, like D5*E5.');
    expect(say('=D5 kg').text).toEndWith('use & and double quotes, like &" kg".');
    expect(say('=total').text).toContain('Check the spelling, or use a cell reference.');
    // The name is from the user, or from a session: a long one is cut.
    expect(say(`=${'W'.repeat(255)}`).text.length).toBeLessThan(400);
  });
});

test('a direct reference compares A1 bounds on the sheet of the formula', () => {
  const read = (s: string, old = '') => cautionFor(s, old, PLAIN, D1)?.kind;
  for (const text of [
    '=D1',
    '=$D1+1',
    '=SUM(C1:E8)',
    '=SUM(E8:C1)',
    '=SUM(D:D)',
    '=SUM(1:1)',
    "='coSts'!D$1",
  ])
    expect([text, read(text)]).toEqual([text, 'self']);
  for (const text of [
    '="D1"',
    '=SUM(D2:D4)',
    '=SUM(E:E)',
    '=SUM(2:2)',
    '=Other!D1',
    '=Other!C1 : D1',
    '=[1]Costs!D1',
  ])
    expect([text, read(text)]).toEqual([text, undefined]);
  expect(read('=D1+2', '=$D$1+1')).toBeUndefined();
});

const caution = (m: Mounted) => m.editor.snapshot().formulaCaution;
/** Enter in the cell editor, or in the bar as an adapter runs it. */
const enter = (m: Mounted & { field: HTMLTextAreaElement }) => {
  if (m.field === m.input) key(m.input, 'Enter');
  else m.editor.commitEdit('down');
  expect(m.editor.snapshot().editText === null).toBe(!m.editor.snapshot().refusal);
};

for (const where of ['cell', 'bar'] as const)
  describe(`a commit from the ${where}`, () => {
    test('a reference to this cell keeps the formula and follows undo and redo', async () => {
      const m = await open(where, '=$D$1+1');
      expect(caution(m)).toBeNull();
      enter(m);
      expect(content(m, 'D1')).toBe('=$D$1+1');
      const notice = { ref: 'D1', kind: 'self', name: 'D1', others: 0 } as const;
      expect(caution(m)).toEqual(notice);
      expect(formulaCautionText(caution(m)!, englishText).text).toContain('D1');
      m.editor.undo();
      expect(caution(m)).toBeNull();
      m.editor.redo();
      expect(caution(m)).toEqual(notice);
    });

    test('stores the formula as typed and shows the caution', async () => {
      const m = await open(where, '=SUMIF(C1:C6,Kitchen,B1:B6)');
      // Nothing at a key.
      expect(caution(m)).toBeNull();
      enter(m);
      expect(m.editor.snapshot().refusal).toBeNull();
      expect(caution(m)).toEqual({ ref: 'D1', name: 'Kitchen', kind: 'text', others: 0 });
      const view = statusView(statusSlice(m.editor.snapshot()), false, englishText);
      if (view.kind !== 'strip') throw new Error(view.kind);
      expect(view.notices.find((n) => n.id === 'formulaCaution')).toMatchObject({
        on: true,
        short: false,
      });
      expect(content(m, 'D1')).toBe('=SUMIF(C1:C6,Kitchen,B1:B6)');
      // A move of the selection keeps the caution, and the correction ends it.
      expect(caution(m)).not.toBeNull();
      m.editor.select(D1);
      m.editor.beginEdit('', 'enter');
      type(m.input, '=SUMIF(C1:C6,"Kitchen",B1:B6)');
      key(m.input, 'Enter');
      expect(caution(m)).toBeNull();
    });

    test('a name of the workbook gives none', async () => {
      const m = await open(where, '=rate*2', {
        definedNames: '<definedName name="Rate">Costs!$B$2</definedName>',
      });
      enter(m);
      expect(caution(m)).toBeNull();
      expect(content(m, 'D1')).toBe('=rate*2');
    });

    test('a criterion with no quotes is refused with advice, and nothing is written', async () => {
      const m = await open(where, '=COUNTIF(B1:B6,>0)');
      enter(m);
      const { refusal } = m.editor.snapshot();
      expect(refusal).toMatchObject({
        code: 'formula-syntax',
        formulaCorrection: 'quote-criterion',
      });
      expect(refusalText(refusal!, englishText)).toBe(
        'The formula was not applied. Put the condition in double quotes, such as ">0" or ">"&B2.'
      );
      expect(m.editor.snapshot().editText).toBe('=COUNTIF(B1:B6,>0)');
      expect(m.editor.snapshot().canUndo).toBe(false);
    });
  });

describe('how long the caution shows', () => {
  const commit = async () => {
    const m = await open('cell', '=total');
    enter(m);
    expect(caution(m)).toMatchObject({ name: 'total', kind: 'name' });
    return m;
  };

  test('an undo ends it and a redo shows it again', async () => {
    const m = await commit();
    m.editor.undo();
    expect(caution(m)).toBeNull();
    m.editor.redo();
    expect(caution(m)?.name).toBe('total');
  });

  test('the next change ends it, and the undo of that change shows it', async () => {
    const m = await commit();
    const first = caution(m);
    m.editor.enterValue('5', { row: 4, col: 3 });
    expect(caution(m)).toBeNull();
    m.editor.undo();
    expect(caution(m)).toBe(first);
  });

  test('it shows on the sheet of the cell only', async () => {
    const m = await commit();
    m.editor.setActiveSheet(1);
    expect(caution(m)).toBeNull();
    m.editor.setActiveSheet(0);
    expect(caution(m)?.ref).toBe('D1');
  });

  test('enterValue, a paste in the grid, and an opened file give none', async () => {
    const m = await mount({
      sheets: [{ ...SHEET, rows: row(1, [c('B1', 1), '<c r="C1"><f>Legacy*2</f><v>2</v></c>']) }],
    });
    expect(caution(m)).toBeNull();
    m.editor.enterValue('=total', D1);
    expect(caution(m)).toBeNull();
    m.editor.select({ row: 3, col: 3 });
    m.editor.paste({ text: '=total' });
    expect(caution(m)).toBeNull();
    // An edit of the formula of the file keeps its word, with no caution.
    m.editor.select({ row: 0, col: 2 });
    m.editor.beginEdit();
    type(m.input, '+1');
    key(m.input, 'Enter');
    expect(content(m, 'C1')).toBe('=Legacy*2+1');
    expect(caution(m)).toBeNull();
  });
});

test('a connected edit shows the caution when the writer confirms it, never when it refuses', async () => {
  const { viewer, input } = await mountConnected(viewers, buildXlsx({ sheets: [SHEET] }));
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const commit = () => {
    viewer.select(D1);
    viewer.beginEdit('', 'enter');
    type(input, '=IF(B1>4,yes,no)');
    expect(viewer.commitEdit()).toMatchObject({ ok: true });
    const m = sent.filter((s) => s.kind === 'command').at(-1);
    if (m?.kind !== 'command') throw new Error('no command');
    return m;
  };
  const refused = commit();
  expect(viewer.snapshot().formulaCaution).toBeNull();
  r.connection.receive({
    kind: 'refused',
    generation: GEN,
    requestId: refused.requestId,
    code: 'store-refused',
    revision: refused.baseRevision,
  });
  expect(viewer.snapshot().formulaCaution).toBeNull();
  const { requestId, baseRevision } = commit();
  r.connection.receive(receipt(requestId, baseRevision));
  expect(viewer.snapshot().formulaCaution).toEqual({
    ref: 'D1',
    name: 'yes',
    kind: 'text',
    others: 1,
  });
});

describe('a criterion with no quotes', () => {
  const correct = (draft: string) =>
    withFormulaCorrection({ code: 'formula-syntax' }, { draft, target: PLAIN }).formulaCorrection;

  test.each([
    '=COUNTIF(D5:D24,>0)',
    '=countif(D5:D24, >= 10 )',
    '=SUMIF(C5:C24,<>Kitchen,D5:D24)',
    '=SUMIFS(D5:D24,C5:C24,"Kitchen",B5:B24,<5)',
    '=1+COUNTIF(D5:D24,=B2)',
    '=COUNTIF(D5:D24,*bar)',
  ])('advice: %s', (draft) => expect(correct(draft)).toBe('quote-criterion'));

  test.each([
    // The other arguments, other functions, and other faults.
    '=COUNTIF(>0,D5:D24)',
    '=IF(>0,1,2)',
    '=SUM(D5:D24,>0)',
    '=COUNTIF(D5:D24,(>0))',
    '=COUNTIF(D5:D24,5>)',
    '=B2+*3+COUNTIF(D5:D24,>0)',
  ])('no advice: %s', (draft) => expect(correct(draft)).toBeUndefined());

  test('a save says that the workbook was not saved', () => {
    const refusal = withFormulaCorrection(
      { code: 'formula-syntax', command: 'save' },
      { draft: '=COUNTIF(D5:D24,>0)', target: PLAIN }
    );
    expect(refusalText(refusal, englishText)).toBe(
      'The workbook was not saved. Put the condition in the formula in double quotes, such as ">0" or ">"&B2.'
    );
  });
});
