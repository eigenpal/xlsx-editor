// A complete defined name stays as the user typed it (ECMA-376 Part 1, 18.17.2.5), also when a
// longer name was the active row before the last character. Enter and Tab then commit the formula. A
// row that the user moves to with Up or Down after that character is a choice, and it stays active
// when the editor paints again. The pointer over a row is no choice: only a click is.
import { afterEach, describe, expect, test } from 'bun:test';
import {
  active,
  chosen,
  content,
  destroyEditors,
  draft,
  key,
  open,
  options,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';
import { flushEditor } from './flush-editor.ts';

afterEach(destroyEditors);

const LEVIES =
  '<definedName name="Levy">Costs!$C$1</definedName>' +
  '<definedName name="Levy_2025">Costs!$C$2</definedName>';

type Field = Mounted & { readonly field: HTMLTextAreaElement };

/** Move the mouse over a row, to a new place each time, by default over the longer name. */
let place = 0;
function hoverRow(m: Field, index = 1): void {
  const init = { bubbles: true, pointerType: 'mouse', clientX: (place += 1), clientY: 30 };
  options(m)[index]!.dispatchEvent(new (win(m.stage).PointerEvent)('pointermove', init));
}
const ACCEPTS = ['Enter', 'Tab'] as const;

/** Paint the grid and the list again with the same draft. */
function repaint(m: Field): void {
  m.editor.setZoom(m.editor.snapshot().zoom === 1 ? 1.25 : 1);
  flushEditor(m.editor);
}

/**
 * Commit the draft as the field does, and check the next cell. The adapter handles a key that the
 * list leaves alone.
 */
function commit(where: 'cell' | 'bar', m: Field, accept: (typeof ACCEPTS)[number]): void {
  const event = key(m.field, accept);
  if (where === 'bar') {
    expect(event.defaultPrevented).toBe(false);
    expect(m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down').ok).toBe(true);
  }
  expect(m.editor.snapshot().editing).toBe(false);
  expect(active(m)).toEqual(accept === 'Tab' ? { row: 0, col: 4 } : { row: 1, col: 3 });
}

for (const where of ['cell', 'bar'] as const) {
  describe(`a longer name in the list of the ${where}`, () => {
    for (const accept of ACCEPTS) {
      for (const by of ['ArrowDown', 'ArrowUp']) {
        test(`${accept} commits the name that is complete after ${by}`, async () => {
          const m = await open(where, '=B2*Lev', { definedNames: LEVIES });
          key(m.field, by);
          expect(chosen(m)).toBe('Levy_2025');
          type(m.field, 'y');
          repaint(m);
          expect(chosen(m)).toBe('Levy');
          commit(where, m, accept);
          expect(content(m, 'D1')).toBe('=B2*Levy');
        });

        test(`${accept} takes the row that ${by} chose after the name`, async () => {
          const m = await open(where, '=B2*Levy', { definedNames: LEVIES });
          key(m.field, by);
          repaint(m);
          // The pointer over the other row does not take the choice back.
          hoverRow(m, 0);
          expect(chosen(m)).toBe('Levy_2025');
          expect(key(m.field, accept).defaultPrevented).toBe(true);
          expect(draft(m)).toBe('=B2*Levy_2025');
          expect(m.editor.snapshot().editing).toBe(true);
        });
      }

      test(`${accept} commits a complete name, and the next entry goes to the next cell`, async () => {
        const m = await open(where, '=B2*Levy', { definedNames: LEVIES });
        expect(options(m).length).toBeGreaterThan(1);
        // The pointer crosses the list and rests on the longer name.
        for (const row of [0, 1, 0, 1]) hoverRow(m, row);
        repaint(m);
        expect([chosen(m), draft(m)]).toEqual(['Levy', '=B2*Levy']);
        commit(where, m, accept);
        expect(m.editor.enterValue('500').ok).toBe(true);
        const next = accept === 'Tab' ? 'E1' : 'D2';
        expect([content(m, 'D1'), content(m, next)]).toEqual(['=B2*Levy', '500']);
      });

      test(`${accept} completes with the first row, not the row under the pointer`, async () => {
        const m = await open(where, '=B2*Lev', { definedNames: LEVIES });
        hoverRow(m);
        expect(key(m.field, accept).defaultPrevented).toBe(true);
        expect([draft(m), m.editor.snapshot().editing]).toEqual(['=B2*Levy', true]);
      });
    }

    test('a click takes the longer name after a complete one', async () => {
      const m = await open(where, '=B2*Levy', { definedNames: LEVIES });
      hoverRow(m);
      const click = new (win(m.stage).MouseEvent)('click', { bubbles: true, cancelable: true });
      options(m)[1]!.dispatchEvent(click);
      expect([draft(m), m.editor.snapshot().editing]).toEqual(['=B2*Levy_2025', true]);
      expect(m.doc.activeElement).toBe(m.field);
    });

    // A defined name and a function cannot have the same name (18.17.2.4, 18.17.2.5).
    test('Enter and Tab keep a complete name that stands before a parenthesis', async () => {
      const definedNames = '<definedName name="Mi">Costs!$C$1</definedName>';
      const m = await open(where, '=(B2)', { definedNames });
      m.field.setSelectionRange(1, 1);
      type(m.field, 'Mi');
      for (const accept of ['Enter', 'Tab']) {
        expect(options(m)).toHaveLength(0);
        key(m.field, accept);
        if (where === 'bar') m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down');
        // No function has this name, so the commit is refused and the draft stays.
        expect(m.editor.snapshot().editing).toBe(true);
        expect(draft(m)).toBe('=Mi(B2)');
      }
      // With one more letter it is another name, and the function list comes back.
      type(m.field, 'n');
      expect(chosen(m)).toBe('MIN');
      key(m.field, 'ArrowDown');
      key(m.field, 'Enter');
      expect(draft(m)).toBe('=MINUTE(B2)');
    });
  });
}
