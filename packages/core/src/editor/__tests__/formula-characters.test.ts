// A character that can only be in quoted text, such as `×` in `=B2×C2`, in the cell editor and in
// the formula bar. The store refuses it (`store/formula/name-characters.ts`), so each exit keeps the
// draft as typed and names the character. The standard does not say how an editor ends an edit:
// these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import en from '../../../../i18n/en.json' with { type: 'json' };
import { refusalText } from '../cell-input.ts';
import { editingOf } from '../cell-editing.ts';
import { commitForRename, commitForSheet } from '../formula-binding.ts';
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
  revision,
  type,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const english = (path: string, params: Readonly<Record<string, string | number>> = {}) => {
  let text: unknown = en;
  for (const part of path.split('.')) text = (text as Record<string, unknown>)[part];
  return String(text).replace(/\{(\w+)\}/g, (_, name: string) => String(params[name]));
};
const message = (m: Mounted) => {
  const { refusal } = m.editor.snapshot();
  return refusal ? refusalText(refusal, english) : null;
};

const EXITS: readonly (readonly [string, (m: Mounted & { field: HTMLElement }) => unknown])[] = [
  ['Enter', (m) => (m.field === m.input ? key(m.field, 'Enter') : m.editor.commitEdit('down'))],
  ['a press on another cell', (m) => click(m, 'B5')],
  ['a sheet tab', (m) => commitForSheet(editingOf(m.editor)!)],
  ['the rename of a sheet', (m) => commitForRename(m.editor)],
  ['the name box', (m) => m.editor.selectReference('B5')],
  ['a format command', (m) => m.editor.toggleFormat('bold')],
  ['view mode', (m) => m.editor.setMode('view')],
  ['a save', (m) => m.editor.save()],
];

for (const where of ['cell', 'bar'] as const)
  describe(`a wrong character in the ${where}`, () => {
    for (const [name, exit] of EXITS)
      test(`${name} keeps the draft and names it`, async () => {
        const m = await open(where, '=B2×C2');
        const before = revision(m);
        await exit(m);
        flushEditor(m.editor);
        expect([draft(m), revision(m), active(m)]).toEqual(['=B2×C2', before, D1]);
        expect(m.editor.snapshot().refusal).toMatchObject({
          code: 'unreadable-formula',
          formulaCharacter: { position: 4, character: '×', replacement: '*' },
        });
        expect(message(m)).toContain('has × outside quoted text. Use * instead.');
        expect([caret(m.field), m.doc.activeElement === m.field]).toEqual([[6, 6], true]);
      });

    test('a press after an operator that is not one does not store the draft', async () => {
      const m = await open(where, '=B2×');
      const before = revision(m);
      click(m, 'C2');
      flushEditor(m.editor);
      expect([draft(m), revision(m)]).toEqual(['=B2×', before]);
      expect(message(m)).toContain('Use * instead.');
    });

    test('a save works after the user corrects the character', async () => {
      const m = await open(where, '=B2×C2');
      expect(await m.editor.save()).toBeNull();
      expect(message(m)).toStartWith('The workbook was not saved: the formula has ×');
      m.field.setSelectionRange(3, 4);
      type(m.field, '*');
      expect(await m.editor.save()).not.toBeNull();
      expect([content(m, 'D1'), m.editor.snapshot().refusal]).toEqual(['=B2*C2', null]);
    });

    for (const [text, advice] of [
      ['=B2÷2', 'has ÷ outside quoted text. Use / instead.'],
      ['=B2–C2', 'has – outside quoted text. Use - instead.'],
      ['=B2²', 'has ² outside quoted text. Use ^2 instead.'],
      ['=B2≤C2', 'has ≤ outside quoted text. Use <= instead.'],
      ['=SUM(B2，C2)', 'has ， outside quoted text. Use , instead.'],
      ['=“Kitchen”', 'has “ outside quoted text. Use " instead.'],
      ['=‘Other’!A1', "has ‘ outside quoted text. Use ' instead."],
      ['=B2€', 'has € outside quoted text. Remove it, or put the text in double quotes.'],
      ['=B2?2', 'has ? outside quoted text. Remove it, or put the text in double quotes.'],
      ['=SUM(B2,\u00a0C2)', 'character 9 is a special space or a hidden character.'],
      // The character comes before a delimiter, a call, a number and a sheet.
      ['=SUM(B2×C2', 'Use * instead.'],
      ['=IF(B2>1,“yes”,"no)', 'Use " instead.'],
      ['=B2×(C2+1)', 'Use * instead.'],
      ['=2×B2', 'Use * instead.'],
      ['=B2×Other!A1', 'Use * instead.'],
    ] as const)
      test(`${JSON.stringify(text)} gets advice`, async () => {
        const m = await open(where, text);
        const before = revision(m);
        expect(m.editor.commitEdit('down').ok).toBe(false);
        expect([draft(m), revision(m)]).toEqual([text, before]);
        expect(message(m)).toContain(advice);
      });

    for (const text of ['="5×5"', '=Cost€*2', '=Größe', "='Q1 £'!A1"])
      test(`${text} is stored`, async () => {
        const m = await open(where, text, {
          definedNames: '<definedName name="Cost€">Costs!$B$2</definedName>',
          sheets: [
            { name: 'Costs', headings: true, rows: '' },
            { name: 'Q1 £', rows: '' },
          ],
        });
        expect(m.editor.commitEdit('left').ok).toBe(true);
        expect(content(m, 'D1')).toBe(text);
      });
  });

test('a value from code and pasted text are refused too', async () => {
  const m = await mount();
  const before = revision(m);
  m.editor.select(D1);
  for (const text of ['=B2×C2', '=SUMIF(B1:B6,“Kitchen”,C1:C6)']) {
    expect(m.editor.enterValue(text, D1)).toMatchObject({
      refusal: { code: 'unreadable-formula' },
    });
    expect(m.editor.paste({ text })).toMatchObject({ refusal: { code: 'unreadable-formula' } });
  }
  expect([revision(m), content(m, 'D1')]).toEqual([before, '']);
});
