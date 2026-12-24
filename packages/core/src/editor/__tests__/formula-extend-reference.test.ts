// Shift and a press on the grid at a reference that no pick wrote (`formula-press.ts`): one that the
// cell stores, or that the user typed. The range goes from the first cell as it is written to the
// pressed cell (`cell-reference`, ECMA-376 Part 1, 18.17.2.3), and keeps its `$` markers (18.17.2.3.1)
// and its sheet prefix. The standard does not say how an editor extends a reference from the pointer:
// these tests hold the rules, for both fields.

import { afterEach, describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import type { FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  click,
  clickHeading,
  content,
  D1,
  destroyEditors,
  draft,
  drag,
  key,
  type Mounted,
  mount,
  OTHER,
  press,
  release,
  revision,
  SHEET,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const SHIFT = { shiftKey: true } as const;
const CTRL = { ctrlKey: true } as const;
const said = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;

/** The text of `x:f` of D1 in the saved file. */
const savedFormula = (m: Mounted): string | undefined => {
  const xml = strFromU8(unzipSync(m.editor.save()!)['xl/worksheets/sheet1.xml']!);
  return /<c r="D1"[^>]*><f>([^<]*)<\/f>/.exec(xml)?.[1];
};

/**
 * The stored formula `marked` of D1, open in a field with the keyboard. `|` is the caret, and two of
 * them are a selection.
 */
async function stored(where: 'cell' | 'bar', marked: string, sheet: Partial<FixtureSheet> = {}) {
  const text = marked.replaceAll('|', '');
  const m = await mount({ sheets: [{ ...SHEET, ...sheet }, OTHER] });
  expect(m.editor.enterValue(text, D1).ok).toBe(true);
  m.editor.select(D1);
  flushEditor(m.editor);
  m.editor.beginEdit(undefined, 'edit');
  const field = where === 'cell' ? m.input : m.bar;
  field.focus();
  const start = marked.indexOf('|');
  const end = marked.indexOf('|', start + 1);
  // The first marker is absent from the text in the field.
  field.setSelectionRange(start, end < 0 ? start : end - 1);
  field.dispatchEvent(new (win(field).Event)('select'));
  flushEditor(m.editor);
  expect(field.value).toBe(text);
  return { ...m, field, text };
}

for (const where of ['cell', 'bar'] as const)
  describe(`Shift and a press at a stored reference in the ${where}`, () => {
    for (const [marked, ref, next] of [
      // The caret at the end, inside and at the start, and the whole reference selected.
      ['=SUM(B2:B4|)', 'B6', '=SUM(B2:B6)'],
      ['=SUM(B2|:B4)', 'B6', '=SUM(B2:B6)'],
      ['=SUM(|B2:B4)', 'B6', '=SUM(B2:B6)'],
      ['=SUM(|B2:B4|)', 'C6', '=SUM(B2:C6)'],
      // One selected end moves alone.
      ['=SUM(B2:|B4|)', 'B6', '=SUM(B2:B6)'],
      ['=SUM(|B2|:B4)', 'B1', '=SUM(B1:B4)'],
      // The range can also get shorter, or be the first cell.
      ['=SUM(B2:B6|)', 'B3', '=SUM(B2:B3)'],
      ['=SUM($B$2:B6|)', 'B2', '=SUM($B$2)'],
      // The first cell stays where it is written, with its markers.
      ['=SUM($B$3:B5|)', 'B1', '=SUM($B$3:B1)'],
      ['=SUM(B5:$C$3|)', 'B1', '=SUM(B5:$B$1)'],
      ['=SUM(B$2:$C4|)', 'B6', '=SUM(B$2:$B6)'],
      // One cell becomes a range.
      ['=SUM(B2|)', 'B6', '=SUM(B2:B6)'],
      ['=SUM($B$2|)', 'C6', '=SUM($B$2:$C$6)'],
      ['=|B2*2', 'B4', '=B2:B4*2'],
      // Only the reference at the caret changes.
      ['=SUM(B1,B2:B4|,C1)*2', 'B6', '=SUM(B1,B2:B6,C1)*2'],
      ['=SUM(B2 : B4|)', 'B6', '=SUM(B2 : B6)'],
    ] as const)
      test(`${marked} and ${ref} give ${next}`, async () => {
        const m = await stored(where, marked);
        const [before, selected] = [revision(m), caret(m.field)];
        click(m, ref, SHIFT);
        expect([draft(m), m.field.value, said(m)]).toEqual([next, next, null]);
        expect([active(m), revision(m)]).toEqual([D1, before]);
        expect(m.doc.activeElement).toBe(m.field);
        // One press is one undo step.
        key(m.field, 'z', CTRL);
        expect([draft(m), caret(m.field)]).toEqual([m.text, selected]);
        key(m.field, 'y', CTRL);
        key(m.field, 'Enter');
        expect([content(m, 'D1'), revision(m)]).toEqual([next, before + 1]);
        expect(savedFormula(m)).toBe(next.slice(1));
      });

    for (const name of ['Pay sheet', "Kim's pay"])
      test(`the quoted prefix of ${name} stays`, async () => {
        const prefix = `'${name.replaceAll("'", "''")}'!`;
        const m = await stored(where, `=SUM(${prefix}$B$2:B4|)`, { name });
        click(m, 'B6', SHIFT);
        expect(draft(m)).toBe(`=SUM(${prefix}$B$2:B6)`);
      });

    test('the next presses, a drag and the arrow keys go on from the first cell', async () => {
      const m = await stored(where, '=SUM($B$3:B4|)');
      click(m, 'B6', SHIFT);
      click(m, 'C1', SHIFT);
      expect(draft(m)).toBe('=SUM($B$3:C1)');
      press(m, 'B5', SHIFT);
      drag(m, 'C6', SHIFT);
      expect(draft(m)).toBe('=SUM($B$3:C6)');
      key(m.field, 'Escape');
      expect(draft(m)).toBe('=SUM($B$3:C1)');
      release(m, 'C6', SHIFT);
      key(m.field, 'ArrowDown', SHIFT);
      expect(draft(m)).toBe('=SUM($B$3:C2)');
      key(m.field, 'F4');
      key(m.field, 'ArrowUp', SHIFT);
      expect(draft(m)).toBe('=SUM(B$3:C$1)');
      // An arrow key with no Shift moves the reference as one cell.
      key(m.field, 'ArrowDown');
      expect(draft(m)).toBe('=SUM(B$4)');
      key(m.field, 'ArrowDown', SHIFT);
      expect(draft(m)).toBe('=SUM(B$4:B$5)');
    });

    test('a press with no key still replaces the whole reference', async () => {
      const m = await stored(where, '=SUM(B2:B4|)');
      click(m, 'C6');
      expect(draft(m)).toBe('=SUM(C6)');
      key(m.field, 'z', CTRL);
      click(m, 'B6', SHIFT);
      click(m, 'C5');
      expect(draft(m)).toBe('=SUM(C5)');
      // This pick is the first cell of the next range, in the order of the sheet as before.
      click(m, 'B2', SHIFT);
      expect(draft(m)).toBe('=SUM(B2:C5)');
    });

    test('the platform modifier after it adds an argument', async () => {
      const m = await stored(where, '=SUM(B2:B4|)');
      click(m, 'B6', SHIFT);
      click(m, 'C1', CTRL);
      click(m, 'C3', SHIFT);
      expect(draft(m)).toBe('=SUM(B2:B6,C1:C3)');
    });

    for (const marked of ['=SUM(B:B|)', '=SUM(|$2:$4|)'])
      test(`${marked} has no first cell, so the press is refused`, async () => {
        const m = await stored(where, marked);
        const selected = caret(m.field);
        click(m, 'C6', SHIFT);
        expect([draft(m), caret(m.field), said(m)]).toEqual([
          m.text,
          selected,
          'formula-reference',
        ]);
        expect(active(m)).toEqual(D1);
        // A press with no key replaces it.
        click(m, 'C6');
        expect(draft(m)).toMatch(/C\$?6\)$/);
      });

    for (const init of [
      { shiftKey: true, ctrlKey: true },
      { shiftKey: true, metaKey: true },
      { shiftKey: true, altKey: true },
    ])
      test(`Shift with ${Object.keys(init)[1]} is refused`, async () => {
        const m = await stored(where, '=SUM(B2:B4|)');
        click(m, 'B6', init);
        clickHeading(m, 'column', 'B6', SHIFT);
        expect([draft(m), said(m), active(m)]).toEqual([m.text, 'formula-reference', D1]);
      });

    test('a merged cell between the ends adds no column', async () => {
      const m = await stored(where, '=SUM(C1:C2|)', { merges: ['B4:C4'] });
      click(m, 'C6', SHIFT);
      expect(draft(m)).toBe('=SUM(C1:C6)');
      key(m.field, 'ArrowUp', SHIFT);
      expect(draft(m)).toBe('=SUM(C1:C5)');
    });

    test('a press on a frozen row or below it extends from the first cell', async () => {
      const pane = '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>';
      const m = await stored(where, '=SUM(B1:B4|)', { viewChildren: pane });
      click(m, 'B6', SHIFT);
      expect(draft(m)).toBe('=SUM(B1:B6)');
      click(m, 'C2', SHIFT);
      expect(draft(m)).toBe('=SUM(B1:C2)');
    });

    test('a typed reference extends before its call is closed', async () => {
      const m = await stored(where, '=SUM(|)');
      type(m.field, 'B2');
      click(m, 'B5', SHIFT);
      expect(draft(m)).toBe('=SUM(B2:B5)');
    });
  });

test('the whole reference selected in the formula bar extends, and opens the edit', async () => {
  const m = await mount();
  expect(m.editor.enterValue('=SUM(B2:B4)', D1).ok).toBe(true);
  m.editor.select(D1);
  flushEditor(m.editor);
  m.bar.focus();
  m.bar.setSelectionRange(5, 10);
  m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
  expect(m.editor.snapshot().editing).toBe(false);
  click(m, 'B6', SHIFT);
  expect([draft(m), active(m)]).toEqual(['=SUM(B2:B6)', D1]);
});

test('with no open edit and only a caret in the formula bar, the grid takes the press', async () => {
  const m = await mount();
  expect(m.editor.enterValue('=SUM(B2:B4)', D1).ok).toBe(true);
  m.editor.select(D1);
  flushEditor(m.editor);
  m.bar.focus();
  m.bar.setSelectionRange(10, 10);
  m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
  click(m, 'B6', SHIFT);
  expect(m.editor.snapshot().editing).toBe(false);
  expect(content(m, 'D1')).toBe('=SUM(B2:B4)');
});

test('a tap with Shift extends at its release', async () => {
  const m = await stored('cell', '=SUM(B2:B4|)');
  press(m, 'B6', { ...SHIFT, pointerType: 'touch' });
  expect(draft(m)).toBe('=SUM(B2:B4)');
  release(m, 'B6', { ...SHIFT, pointerType: 'touch' });
  expect(draft(m)).toBe('=SUM(B2:B6)');
});
