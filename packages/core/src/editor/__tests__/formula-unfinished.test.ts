// The guard on an unfinished function name (`formula-unfinished.ts`). `=su` reads as a name (ECMA-376
// Part 1, 18.17.2.5), so the store takes it. No exit from the cell editor or the formula bar may
// store it while the workbook defines no such name. A name that the workbook defines, a name of the
// stored formula, a pasted formula, and `enterValue` stay as they are. The standard does not say
// how an editor ends an edit: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import en from '../../../../i18n/en.json' with { type: 'json' };
import { readXlsx, workbookIndex } from '../../store/index.ts';
import { editingOf } from '../cell-editing.ts';
import { commitForRename, commitForSheet } from '../formula-binding.ts';
import { isWorkbookName } from '../formula-names.ts';
import { unfinishedCallAt } from '../formula-suggest.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  click,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  type Mounted,
  mount,
  open,
  options,
  revision,
  SHEET,
  type,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const code = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;
const PLACES = ['cell', 'bar'] as const;

/** A name that only some readers see (Part 3, 7.5). */
const BRANCH =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Fallback><definedName name="su">Costs!$B$2</definedName></mc:Fallback></mc:AlternateContent>';

/** The exits that act the same in each field. */
const EXITS: readonly (readonly [string, (m: Mounted) => unknown])[] = [
  ['a press on another cell', (m) => click(m, 'B5')],
  ['a press with Control', (m) => click(m, 'B5', { ctrlKey: true })],
  ['Shift+Tab', (m) => m.editor.commitEdit('left')],
  ['Shift+Enter', (m) => m.editor.commitEdit('up')],
  ['a sheet tab', (m) => commitForSheet(editingOf(m.editor)!)],
  ['the rename of a sheet', (m) => commitForRename(m.editor)],
  ['the name box', (m) => m.editor.selectReference('B5')],
  ['a format command', (m) => m.editor.toggleFormat('bold')],
  ['view mode', (m) => m.editor.setMode('view')],
  ['a save', (m) => m.editor.save()],
];

for (const where of PLACES)
  describe(`an unfinished name in the ${where}`, () => {
    for (const [name, exit] of EXITS)
      test(`${name} keeps the draft and says why`, async () => {
        const m = await open(where, '=su');
        const before = revision(m);
        await exit(m);
        flushEditor(m.editor);
        expect([draft(m), revision(m), active(m)]).toEqual(['=su', before, D1]);
        expect([code(m), m.editor.snapshot().refusal?.subject]).toEqual(['unfinished-name', 'su']);
        expect([caret(m.field), m.doc.activeElement === m.field]).toEqual([[3, 3], true]);
        // The list stays, so Tab still completes the name.
        expect(options(m).length).toBeGreaterThan(1);
      });

    test('the list still completes the name after a refusal, and the save then works', async () => {
      const m = await open(where, '=su');
      expect(await m.editor.save()).toBeNull();
      expect(m.editor.snapshot().refusal?.command).toBe('save');
      key(m.field, 'Tab');
      expect([draft(m), code(m)]).toEqual(['=SUM(', null]);
      click(m, 'B2');
      type(m.field, ')');
      expect(await m.editor.save()).not.toBeNull();
      expect([content(m, 'D1'), code(m)]).toEqual(['=SUM(B2)', null]);
    });

    test('Escape closes the list, keeps the guard, and then cancels the edit', async () => {
      const m = await open(where, '=su');
      const before = revision(m);
      key(m.field, 'Escape');
      expect(options(m)).toHaveLength(0);
      expect(m.editor.commitEdit('down').ok).toBe(false);
      expect([draft(m), code(m)]).toEqual(['=su', 'unfinished-name']);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, code(m)]).toEqual([false, null]);
      expect(await m.editor.save()).not.toBeNull();
      expect([revision(m), content(m, 'D1')]).toEqual([before, '']);
    });

    for (const text of ['=SUM', '=B2*rat', '=SUM(B2,su', '=su ', '=-co', '=B2>i'])
      test(`${text} is not stored`, async () => {
        const m = await open(where, text);
        expect(m.editor.commitEdit('left').ok).toBe(false);
        expect([draft(m), code(m)]).toEqual([text, 'unfinished-name']);
      });

    test('a caret that moved away does not finish the name', async () => {
      const m = await open(where, '=SUM(B2)');
      m.field.setSelectionRange(5, 7);
      type(m.field, 'su');
      m.field.setSelectionRange(0, 0);
      expect(m.editor.commitEdit('up').ok).toBe(false);
      expect([draft(m), code(m)]).toEqual(['=SUM(su)', 'unfinished-name']);
    });

    test('Undo of a completion guards the name again', async () => {
      const m = await open(where, '=su');
      key(m.field, 'Tab');
      key(m.field, 'z', { ctrlKey: true });
      expect(m.editor.commitEdit('left').ok).toBe(false);
      expect([draft(m), code(m)]).toEqual(['=su', 'unfinished-name']);
    });

    for (const [text, stored] of [
      ['=PI()', '=PI()'],
      ['=B2', '=B2'],
      ['=LOG10', '=LOG10'],
      ['=TRUE', '=TRUE'],
      ['=Region', '=Region'],
      ['=Rate*2', '=Rate*2'],
      ['=Costs!su', '=Costs!su'],
      ['="su', null],
      ['="su"', '="su"'],
      ['su', 'su'],
      ["'=su", "'=su"],
    ] as const)
      test(`${text} has no guard`, async () => {
        const m = await open(where, text);
        expect(m.editor.commitEdit('left').ok).toBe(stored !== null);
        expect(code(m)).toBe(stored === null ? 'unreadable-formula' : null);
        if (stored !== null) expect(content(m, 'D1')).toBe(stored);
      });

    test('a call to another function gives its own reason', async () => {
      const m = await open(where, '=su(B2)');
      expect(m.editor.commitEdit('left').ok).toBe(false);
      expect(code(m)).toBe('unsupported-function');
    });

    for (const [kind, xml] of [
      ['a cell', '<definedName name="Su">Costs!$B$2</definedName>'],
      ['a constant', '<definedName name="SU">2</definedName>'],
      ['a hidden name', '<definedName name="su" hidden="1">Costs!$B$2</definedName>'],
      ['this sheet', '<definedName name="su" localSheetId="0">Costs!$B$2</definedName>'],
      ['another sheet', '<definedName name="su" localSheetId="1">Other!$A$1</definedName>'],
      ['one branch', BRANCH],
    ] as const)
      test(`a defined name for ${kind} commits as typed`, async () => {
        const m = await open(where, '=B2*su', { definedNames: xml });
        expect(m.editor.commitEdit('left').ok).toBe(true);
        expect([content(m, 'D1'), code(m)]).toEqual(['=B2*su', null]);
      });

    test('a pasted formula commits as it is', async () => {
      const m = await open(where, '=');
      type(m.field, 'su', 'insertFromPaste');
      // `type` gives one event for each character, and each one is a paste.
      expect(m.editor.commitEdit('left').ok).toBe(true);
      expect(content(m, 'D1')).toBe('=su');
    });
  });

for (const [k, init] of [
  ['ArrowLeft', {}],
  ['ArrowRight', {}],
  ['Tab', { shiftKey: true }],
  ['Enter', { shiftKey: true }],
  ['F6', {}],
] as const)
  test(`${'shiftKey' in init ? 'Shift+' : ''}${k} in the cell keeps the draft and its hint`, async () => {
    const m = await open('cell', '=su');
    const before = revision(m);
    // In the open list, Left and Right move the caret (`formula-list-caret.test.ts`).
    if (k.startsWith('Arrow')) key(m.input, 'Escape');
    key(m.input, k, init);
    expect([draft(m), revision(m), active(m)]).toEqual(['=su', before, D1]);
    expect(code(m)).toBe('unfinished-name');
    // The field names its reason, for assistive technology too.
    expect(m.input.getAttribute('aria-invalid')).toBe('true');
    const ids = m.input.getAttribute('aria-describedby')!.split(' ');
    const words = ids.map((id) => m.doc.getElementById(id)?.textContent).join(' ');
    expect(words).toContain('su');
    type(m.input, 'm');
    expect([code(m), m.input.getAttribute('aria-invalid')]).toEqual([null, null]);
  });

test('the message names the typed text, and a save says that nothing was saved', () => {
  const { refused, saveRefused } = en.editing;
  expect(refused['unfinished-name']).toContain('{subject}');
  expect(saveRefused['unfinished-name']).toContain('{subject}');
  expect(saveRefused['unfinished-name']).toStartWith('The workbook was not saved');
});

test('a name of the stored formula stays valid in an edit of that formula', async () => {
  const m = await mount();
  expect(m.editor.enterValue('=B2*su', D1).ok).toBe(true);
  m.editor.select(D1);
  flushEditor(m.editor);
  expect(m.editor.beginEdit().ok).toBe(true);
  m.input.setSelectionRange(2, 3);
  type(m.input, '3');
  expect(m.editor.commitEdit('left').ok).toBe(true);
  expect(content(m, 'D1')).toBe('=B3*su');
  // Another unfinished name in it is new.
  m.editor.beginEdit();
  type(m.input, '+co');
  expect(m.editor.commitEdit('left').ok).toBe(false);
  expect(m.editor.snapshot().refusal?.subject).toBe('co');
});

test('an edit with no change commits, and a field of the host page has the guard', async () => {
  const m = await mount();
  m.editor.enterValue('=su', D1);
  m.editor.select(D1);
  m.editor.beginEdit();
  expect(m.editor.commitEdit().ok).toBe(true);
  m.editor.select({ row: 1, col: 3 });
  m.editor.setEditText('=su');
  expect(m.editor.commitEdit().ok).toBe(false);
  expect(code(m)).toBe('unfinished-name');
});

test('a surface that closes keeps the stored value and the reason', async () => {
  const m = await mount();
  m.editor.enterValue('7', D1);
  m.editor.select(D1);
  m.editor.beginEdit('=', 'enter');
  type(m.input, 'su');
  m.editor.detach();
  expect([m.editor.snapshot().editing, code(m)]).toEqual([false, 'unfinished-name']);
  expect(content(m, 'D1')).toBe('7');
});

test('a table counts as a name of the workbook, and `enterValue` has no guard', async () => {
  const table =
    '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Su" ' +
    'displayName="Su" ref="B1:B2"><tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns></table>';
  const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
  const opened = readXlsx(
    buildXlsx({
      sheets: [SHEET],
      extraParts: [['xl/tables/table1.xml', type, new TextEncoder().encode(table)]],
    })
  );
  if (!opened.ok) throw new Error('The workbook did not open');
  const { pkg } = opened;
  const source = { pkg, index: workbookIndex(pkg)!, sheet: 0 };
  expect(['su', 'SU', 'co'].map((name) => isWorkbookName(source, name))).toEqual([
    true,
    true,
    false,
  ]);
  const m = await mount();
  expect(m.editor.enterValue('=su', D1).ok).toBe(true);
});

test('the name at a caret', () => {
  for (const [marked, name] of [
    ['=su|', 'su'],
    ['=s|u', 'su'],
    ['=SUM|', 'SUM'],
    ['=SUM(co|,2)', 'co'],
    ['=|su', null],
    ['=su+|', null],
    ['=SUM|(B2)', null],
    ['=su|(B2)', null],
    ['=su|(', null],
    ['=su| (B2)', null],
    ['=Costs!su|', null],
    ['=su|!A1', null],
    ['=su|[A]', null],
    ['=su|:B2', null],
    ['="su|"', null],
    ['={su|}', null],
    ['=B2|', null],
    ['=NOSUCH|', null],
    ['su|', null],
    ['|', null],
  ] as const)
    expect([marked, unfinishedCallAt(marked.replaceAll('|', ''), marked.indexOf('|'))]).toEqual([
      marked,
      name,
    ]);
});
