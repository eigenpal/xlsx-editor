// While an open formula shows another sheet, a refused command says "Press Enter to finish it or
// Escape to cancel it". So the field of the draft must have the keyboard after a refused press on
// the grid: a secondary press moves the focus to the grid, and the user can also leave for a field
// of the page. A command that the page runs takes no keyboard from the page.
//
// The formula is `x:f` of the edited cell (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40). The
// standard does not say where the keyboard goes: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { flushEditor } from './flush-editor.ts';
import {
  at,
  caret,
  click,
  content,
  destroyEditors,
  draft,
  key,
  mount,
  open,
  pointer,
  revision,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Open = Awaited<ReturnType<typeof open>>;

/** What a sheet tab of the adapters runs on a press: the sheet, then the keyboard. */
function pressTab(m: Mounted, sheet: number): void {
  expect(m.editor.setActiveSheet(sheet)).toBe(true);
  m.editor.focus();
  flushEditor(m.editor);
}

const PLACES = {
  cell: {},
  'column heading': { clientY: 2 },
  'row heading': { clientX: 2 },
  corner: { clientX: 2, clientY: 2 },
} as const;
type Place = keyof typeof PLACES;

/**
 * A secondary press at `on`. As in a browser, the grid takes the focus unless a listener cancels the
 * `mousedown`. A long press of a touch sends no `mousedown` before the menu (`held`).
 */
function rightPress(m: Mounted, on: Place = 'cell', held = false): boolean {
  const init = { bubbles: true, cancelable: true, button: 2, ...at(m, 'B4'), ...PLACES[on] };
  let kept = false;
  if (!held) {
    pointer(m, 'pointerdown', 'B4', { button: 2, buttons: 2, ...PLACES[on] });
    const down = new (win(m.stage).MouseEvent)('mousedown', init);
    kept = !m.stage.dispatchEvent(down);
    if (!kept) m.scroller.focus();
  }
  m.stage.dispatchEvent(new (win(m.stage).MouseEvent)('contextmenu', init));
  flushEditor(m.editor);
  return kept;
}

const code = (m: Mounted) => m.editor.snapshot().refusal?.code;
const place = (m: Mounted) => {
  const { activeSheet, editSheet } = m.editor.snapshot();
  return [activeSheet, editSheet];
};
const menus = (m: Mounted) => {
  const asked: unknown[] = [];
  m.editor.on('contextMenu', (request) => asked.push(request));
  return asked;
};
/** A field of the page that has the keyboard. */
function pageField(m: Mounted): HTMLInputElement {
  const field = m.doc.createElement('input');
  m.doc.body.append(field);
  field.focus();
  expect(m.doc.activeElement).toBe(field);
  return field;
}
const away = async (where: 'bar' | 'cell', text = '=SUM('): Promise<Open> => {
  const m = await open(where, text);
  pressTab(m, 1);
  expect(m.doc.activeElement).toBe(m.field);
  return m;
};
const escape = (m: Open) => {
  if (m.field === m.input) key(m.field, 'Escape');
  else m.editor.cancelEdit();
  flushEditor(m.editor);
};

for (const where of ['bar', 'cell'] as const)
  describe(`the keyboard of a formula of the ${where} that shows another sheet`, () => {
    for (const on of Object.keys(PLACES) as Place[])
      test(`stays after a secondary press on a ${on}`, async () => {
        const m = await away(where);
        const asked = menus(m);
        const { selection } = m.editor.snapshot();
        rightPress(m, on);
        expect([code(m), asked.length, place(m)]).toEqual(['edit-pending', 0, [1, 0]]);
        expect(m.doc.activeElement).toBe(m.field);
        expect([draft(m), caret(m.field)]).toEqual(['=SUM(', [5, 5]]);
        expect(m.editor.snapshot().selection).toEqual(selection);
        // The next press picks, and Escape then cancels.
        click(m, 'B2');
        expect(draft(m)).toBe('=SUM(Other!B2');
        rightPress(m, on);
        expect(m.doc.activeElement).toBe(m.field);
        escape(m);
        expect([place(m), m.editor.snapshot().editing, revision(m)]).toEqual([[0, null], false, 0]);
        expect([m.doc.activeElement === m.scroller, content(m, 'D1')]).toEqual([true, '']);
      });

    test('comes back after a long press, and Enter then commits', async () => {
      const m = await away(where, '=SUM(B2');
      menus(m);
      m.scroller.focus();
      rightPress(m, 'cell', true);
      expect([code(m), m.doc.activeElement === m.field]).toEqual(['edit-pending', true]);
      if (where === 'cell') m.input.setSelectionRange(7, 7);
      else m.bar.setSelectionRange(7, 7);
      m.editor.setEditText('=SUM(B2)');
      if (where === 'cell') key(m.field, 'Enter');
      else m.editor.commitEdit('down');
      flushEditor(m.editor);
      expect([place(m), revision(m), content(m, 'D1')]).toEqual([[0, null], 1, '=SUM(B2)']);
    });

    test('stays when no context menu listens: the browser shows its own', async () => {
      const m = await away(where);
      expect(rightPress(m)).toBe(true);
      expect([code(m), m.doc.activeElement === m.field]).toEqual([undefined, true]);
    });

    for (const type of ['mouse', 'touch', 'secondary'] as const)
      test(`comes back from a field of the page with a ${type} press on the grid`, async () => {
        const m = await away(where);
        menus(m);
        pageField(m);
        if (type === 'secondary') rightPress(m);
        else click(m, 'B2', { pointerType: type });
        flushEditor(m.editor);
        expect([code(m), draft(m)]).toEqual(['edit-pending', '=SUM(']);
        expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [5, 5]]);
        click(m, 'B3', type === 'touch' ? { pointerType: 'touch' } : {});
        expect(draft(m)).toBe('=SUM(Other!B3');
      });

    test('comes back from the grid and from no element with any refused command', async () => {
      const m = await away(where);
      const commands: readonly (() => unknown)[] = [
        () => m.editor.save(),
        () => m.editor.toggleFormat('bold'),
        () => key(m.scroller, 'ArrowDown'),
      ];
      for (const leave of [
        () => m.scroller.focus(),
        () => (m.doc.activeElement as HTMLElement).blur(),
      ])
        for (const run of commands) {
          leave();
          expect(m.doc.activeElement).not.toBe(m.field);
          run();
          expect([code(m), m.doc.activeElement === m.field]).toEqual(['edit-pending', true]);
        }
      expect([draft(m), place(m), revision(m)]).toEqual(['=SUM(', [1, 0], 0]);
    });

    test('stays in a field of the page when the page runs a command', async () => {
      const m = await away(where);
      const field = pageField(m);
      for (const run of [
        () => m.editor.save(),
        () => m.editor.toggleFormat('bold'),
        () => m.editor.select({ row: 3, col: 1 }),
        () => m.editor.addSheet(),
      ]) {
        run();
        flushEditor(m.editor);
        expect([code(m), m.doc.activeElement === field]).toEqual(['edit-pending', true]);
      }
      escape(m);
      expect([place(m), m.editor.snapshot().editing]).toEqual([[0, null], false]);
    });

    test('the reason of a refused save goes with its message when a tab shows a sheet', async () => {
      for (const sheet of [2, 0]) {
        const m = await mountThree(where);
        m.editor.save();
        const { refusal } = m.editor.snapshot();
        expect(refusal).toMatchObject({ code: 'edit-pending', command: 'save' });
        expect(m.input.getAttribute('aria-invalid')).toBe('true');
        expect(description(m)).toContain('The workbook was not saved');
        pressTab(m, sheet);
        expect([code(m), m.input.hasAttribute('aria-invalid')]).toEqual([undefined, false]);
        expect(description(m)).not.toContain('not saved');
        // The argument help shows again for the same text.
        expect(m.doc.querySelector('.xlsx-formula-menu-argument')).not.toBeNull();
      }
    });
  });

/** `=SUM(` that shows the second of three sheets. */
async function mountThree(where: 'bar' | 'cell'): Promise<Open> {
  const rows = '';
  const m = await open(where, '=SUM(', {
    sheets: ['Costs', 'Other', 'Last'].map((name) => ({ name, headings: true, rows })),
  });
  pressTab(m, 1);
  return m;
}
const description = (m: Mounted) =>
  (m.input.getAttribute('aria-describedby') ?? '')
    .split(' ')
    .map((id) => m.doc.getElementById(id)?.textContent ?? '')
    .join(' ');

describe('a formula that shows its own sheet', () => {
  test('a secondary press keeps the rule of the commit, and its mousedown', async () => {
    const m = await open('cell', '=SUM(');
    menus(m);
    expect(rightPress(m)).toBe(false);
    expect([code(m), m.doc.activeElement === m.input]).toEqual(['unreadable-formula', true]);
  });

  test('a refused press leaves the keyboard in a field of the page', async () => {
    const m = await open('cell', '=SUM(');
    const field = pageField(m);
    click(m, 'B2');
    expect([code(m), m.doc.activeElement === field]).toEqual(['unreadable-formula', true]);
  });

  test('a secondary press with no open edit gives the grid the keyboard', async () => {
    const m = await mount();
    const asked = menus(m);
    m.bar.focus();
    expect(rightPress(m)).toBe(false);
    expect([asked.length, m.doc.activeElement === m.scroller]).toEqual([1, true]);
  });
});
