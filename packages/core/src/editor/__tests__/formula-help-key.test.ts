// The formula help in an open edit, in the cell and in the formula bar: it follows the caret and the
// active row, F1 hides it and shows it again, a pick makes it short, and an input method keeps its
// keys. The help is chrome: no key of it changes the draft or the workbook.

import { afterEach, describe, expect, test } from 'bun:test';
import { englishText } from '../english.ts';
import { flushEditor } from './flush-editor.ts';
import {
  caret,
  click,
  content,
  destroyEditors,
  draft,
  key,
  type Mounted,
  open,
  revision,
  type,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const text = (m: Mounted, name: string) =>
  [...m.doc.querySelectorAll(`.xlsx-formula-help-${name}`)].map((el) => el.textContent);
const toggle = (m: Mounted) => text(m, 'toggle')[0];
const about = (m: Mounted) =>
  m.doc.querySelector('.xlsx-formula-help-detail[data-active] .xlsx-formula-help-about')
    ?.textContent;

for (const where of ['cell', 'bar'] as const)
  describe(`the help of a formula in the ${where}`, () => {
    test('follows the active row, and then the argument at the caret', async () => {
      const m = await open(where, '=SUM');
      expect(about(m)).toStartWith('Adds numbers.');
      key(m.field, 'ArrowDown');
      expect(about(m)).toBe('Adds the cells that match one condition.');
      key(m.field, 'Tab');
      flushEditor(m.editor);
      expect(draft(m)).toStartWith('=SUMIF(');
      expect(text(m, 'note')).toEqual(['The cells to check against the condition.']);
      expect(text(m, 'argument')).toEqual(['B2:B20']);
      type(m.field, 'B1:B6,');
      flushEditor(m.editor);
      expect(text(m, 'argument')).toEqual(['"Travel"']);
      m.field.setSelectionRange(8, 8);
      m.doc.dispatchEvent(
        new (m.doc.defaultView as unknown as typeof globalThis).Event('selectionchange')
      );
      flushEditor(m.editor);
      expect(text(m, 'argument')).toEqual(['B2:B20']);
    });

    test('F1 hides it and shows it again, and writes nothing', async () => {
      const m = await open(where, '=SUMIF(');
      const before = [revision(m), draft(m), caret(m.field)];
      const hidden = key(m.field, 'F1');
      expect(hidden.defaultPrevented).toBe(true);
      expect([text(m, 'note'), text(m, 'about'), toggle(m)]).toEqual([[], [], 'F1: show help']);
      expect(m.doc.querySelector('.xlsx-formula-menu-signature')).not.toBeNull();
      // A held key does not switch it on and off.
      expect(key(m.field, 'F1', { repeat: true }).defaultPrevented).toBe(true);
      expect(toggle(m)).toBe('F1: show help');
      key(m.field, 'F1');
      expect(text(m, 'note')).toHaveLength(1);
      expect([revision(m), draft(m), caret(m.field)]).toEqual(before);
      expect(m.doc.activeElement).toBe(m.field);
    });

    test('the choice stays for the next formula, and the commit writes the formula only', async () => {
      const m = await open(where, '=SUM(1');
      key(m.field, 'F1');
      type(m.field, ')');
      key(m.field, 'Enter');
      flushEditor(m.editor);
      expect(content(m, 'D1')).toBe('=SUM(1)');
      m.editor.selectReference('E1');
      m.editor.beginEdit('', 'enter');
      m.input.focus();
      type(m.input, '=SUM');
      flushEditor(m.editor);
      expect([toggle(m), about(m)]).toEqual(['F1: show help', undefined]);
      key(m.input, 'F1');
      expect(about(m)).toStartWith('Adds numbers.');
    });

    test('a press on a cell leaves only the note, and typing gives the help back', async () => {
      const m = await open(where, '=SUM(');
      expect(text(m, 'about')).toHaveLength(1);
      click(m, 'C2');
      flushEditor(m.editor);
      expect(draft(m)).toBe('=SUM(C2');
      expect([text(m, 'about').length, text(m, 'note').length]).toEqual([0, 1]);
      type(m.field, ',');
      flushEditor(m.editor);
      expect(text(m, 'about')).toHaveLength(1);
    });

    test('F1 with a modifier, in an input method, and with no popup keeps its use', async () => {
      const m = await open(where, '=SUM(');
      for (const init of [
        { shiftKey: true },
        { ctrlKey: true },
        { altKey: true },
        { metaKey: true },
      ])
        expect(key(m.field, 'F1', init).defaultPrevented).toBe(false);
      expect(key(m.field, 'F1', { isComposing: true }).defaultPrevented).toBe(false);
      expect(toggle(m)).toBe('F1: hide help');
      key(m.field, 'a', { ctrlKey: true });
      m.field.setSelectionRange(0, m.field.value.length);
      type(m.field, '12');
      flushEditor(m.editor);
      expect(m.doc.querySelector('.xlsx-formula-menu')).toBeNull();
      expect(key(m.field, 'F1').defaultPrevented).toBe(false);
    });

    test('a function with no description says so', async () => {
      const m = await open(where, '=SQRT(', {
        translate: (key, params) =>
          key.startsWith('formulaBar.help.functions.SQRT.') ? key : englishText(key, params),
      });
      expect(text(m, 'about')).toEqual(['There is no description for this function yet.']);
      expect(text(m, 'example')).toEqual([]);
    });
  });
