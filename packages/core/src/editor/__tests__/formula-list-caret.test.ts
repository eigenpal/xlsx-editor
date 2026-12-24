// Left and Right while the list of functions and names is open (`formula-draft.ts`): the browser moves
// the caret in the cell editor and in a formula bar field, and no arrow key commits the draft of the
// cell editor before the text changes (`CellEditor.keepCaret`).
//
// The list of a complete call, such as `SUM(B2,B3)`, opens where the user types its name. A caret that
// only moves there opens no list, so nothing covers the cells to pick.
//
// A draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at a commit. The standard
// does not say how an editor moves the caret, so these tests hold the rules. happy-dom moves no caret
// at a key, so `walk` moves it where the key keeps its default.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  chosen,
  click,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  open,
  options,
  OTHER,
  revision,
  SHEET,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Open = Mounted & { readonly field: HTMLTextAreaElement };
const E1 = { row: 0, col: 4 };

/** A caret that the browser moved, by a press in the field or by a key. */
function caretTo(m: Open, start: number, end = start): void {
  m.field.setSelectionRange(start, end);
  m.field.dispatchEvent(new (win(m.field).Event)('select'));
}

/** Press Left or Right as a browser does. True when the browser moved the caret. */
function walk(m: Open, k: 'ArrowLeft' | 'ArrowRight', init: KeyboardEventInit = {}): boolean {
  if (key(m.field, k, init).defaultPrevented) return false;
  const [start = 0, end = 0] = caret(m.field);
  const by = k === 'ArrowLeft' ? -1 : 1;
  const to = Math.min(m.field.value.length, Math.max(0, (by < 0 ? start : end) + by));
  if (!init.shiftKey) caretTo(m, to);
  else caretTo(m, Math.min(start, to), Math.max(end, to));
  return true;
}

/** `=SU(L11)` typed over D1, then the `M` that the name needs, which opens the list. */
async function corrected(where: 'cell' | 'bar', argument = 'L11'): Promise<Open> {
  const m = await open(where, `=SU(${argument})`);
  caretTo(m, 3);
  type(m.field, 'M');
  expect([draft(m), caret(m.field)]).toEqual([`=SUM(${argument})`, [4, 4]]);
  expect(options(m).length).toBeGreaterThan(1);
  return m;
}

for (const where of ['cell', 'bar'] as const)
  describe(`the caret in the open list in the ${where}`, () => {
    for (const k of ['ArrowLeft', 'ArrowRight'] as const)
      test(`${k} walks out of the list to the end of the text, and writes nothing`, async () => {
        const m = await corrected(where);
        const before = revision(m);
        const by = k === 'ArrowLeft' ? -1 : 1;
        for (let i = 1; i <= 10; i += 1) {
          expect(walk(m, k)).toBe(true);
          const to = Math.min(9, Math.max(0, 4 + by * i));
          expect([draft(m), caret(m.field)]).toEqual(['=SUM(L11)', [to, to]]);
        }
        expect([revision(m), active(m), m.editor.snapshot().refusal]).toEqual([before, D1, null]);
        expect(m.doc.activeElement).toBe(m.field);
        // Enter still commits, and the bar leaves it to its adapter.
        key(m.field, 'Enter');
        if (where === 'bar') m.editor.commitEdit('down');
        expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '=SUM(L11)']);
      });

    test('the caret enters empty parentheses and picks no cell', async () => {
      const m = await corrected(where, '');
      expect([walk(m, 'ArrowRight'), walk(m, 'ArrowRight')]).toEqual([true, true]);
      expect([draft(m), caret(m.field)]).toEqual(['=SUM()', [6, 6]]);
      // F2 gives the keys back to the cells, as at any other caret.
      caretTo(m, 5);
      key(m.field, 'F2');
      expect(key(m.field, 'ArrowLeft').defaultPrevented).toBe(true);
      expect(draft(m)).toBe('=SUM(C1)');
    });

    for (const init of [{ shiftKey: true }, { ctrlKey: true }, { metaKey: true }, { altKey: true }])
      test(`${Object.keys(init)[0]} keeps its use, and the next key commits nothing`, async () => {
        const m = await corrected(where);
        expect(walk(m, 'ArrowLeft', init)).toBe(true);
        expect(options(m)).toHaveLength(0);
        expect(walk(m, 'ArrowRight')).toBe(true);
        expect([draft(m), active(m)]).toEqual(['=SUM(L11)', D1]);
      });

    test('Left and Right keep an unfinished name, and the list still completes it', async () => {
      const m = await open(where, '=su');
      for (const k of ['ArrowRight', 'ArrowLeft'] as const) expect(walk(m, k)).toBe(true);
      expect([draft(m), caret(m.field), m.editor.snapshot().refusal]).toEqual([
        '=su',
        [2, 2],
        null,
      ]);
      const first = chosen(m);
      expect(key(m.field, 'ArrowDown').defaultPrevented).toBe(true);
      expect(chosen(m)).not.toBe(first);
      expect(key(m.field, 'ArrowUp').defaultPrevented).toBe(true);
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=SUM(');
      // The completed name takes a pick, and the next key moves it.
      key(m.field, 'ArrowLeft');
      key(m.field, 'ArrowDown');
      expect(draft(m)).toBe('=SUM(C2');
    });

    test('Escape closes the list and then cancels, also after Left', async () => {
      const m = await open(where, '=su');
      walk(m, 'ArrowLeft');
      walk(m, 'ArrowRight');
      expect(options(m).length).toBeGreaterThan(1);
      key(m.field, 'Escape');
      expect([options(m).length, draft(m)]).toEqual([0, '=su']);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '']);
    });
  });

for (const where of ['cell', 'bar'] as const)
  describe(`the caret at the name of a complete call in the ${where}`, () => {
    const TEXT = '=SUM(B2,B3)';
    const menu = (m: Open) => m.doc.querySelector('.xlsx-formula-menu');

    test('a caret that moves there opens no list, and Enter and Tab commit the formula', async () => {
      for (const accept of ['Enter', 'Tab']) {
        const m = await open(where, TEXT);
        caretTo(m, 4);
        flushEditor(m.editor);
        expect([options(m).length, menu(m)]).toEqual([0, null]);
        expect(key(m.field, accept).defaultPrevented).toBe(where === 'cell');
        if (where === 'bar') m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down');
        expect(active(m)).toEqual(accept === 'Tab' ? E1 : { row: 1, col: 3 });
        expect(content(m, 'D1')).toBe(TEXT);
      }
    });

    test('a nested call shows the argument help of the call around it, and no list', async () => {
      const m = await open(where, '=IF(SUM(B2,B3),1)');
      caretTo(m, 7);
      expect(options(m)).toHaveLength(0);
      expect(menu(m)?.querySelector('.xlsx-formula-menu-signature')?.textContent).toStartWith(
        'IF('
      );
    });

    test('the arrow keys move the caret there, and commit nothing', async () => {
      for (const k of ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown']) {
        const m = await open(where, TEXT);
        caretTo(m, 4);
        expect(key(m.field, k).defaultPrevented).toBe(false);
        expect([draft(m), active(m)]).toEqual([TEXT, D1]);
      }
    });

    test('a character that the user types there opens the list, and a row replaces the name', async () => {
      const m = await open(where, TEXT);
      caretTo(m, 4);
      type(m.field, 'I');
      expect(chosen(m)).toBe('SUMIF');
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=SUMIF(B2,B3)');
    });

    test('the list of a typed name stays after a paint, and goes when the caret leaves', async () => {
      const m = await corrected(where, 'B2,B3');
      m.editor.setZoom(1.25);
      flushEditor(m.editor);
      expect(options(m).length).toBeGreaterThan(1);
      caretTo(m, 6);
      caretTo(m, 4);
      expect(options(m)).toHaveLength(0);
      // An incomplete name still opens the list at a caret that moves there.
      m.field.setSelectionRange(3, 4);
      type(m.field, 'X');
      caretTo(m, 6);
      m.field.setSelectionRange(3, 4);
      m.field.setRangeText('', 3, 4, 'end');
      m.field.dispatchEvent(
        new (win(m.field).InputEvent)('input', {
          bubbles: true,
          inputType: 'deleteContentBackward',
        })
      );
      caretTo(m, 6);
      expect(options(m)).toHaveLength(0);
      caretTo(m, 3);
      expect(chosen(m)).toBe('SUM');
    });
  });

describe('the arrow keys of the cell editor outside the list', () => {
  /** Whether Right commits the draft and moves to E1. */
  const commits = (m: Open) => {
    const { defaultPrevented } = key(m.field, 'ArrowRight');
    return defaultPrevented && !m.editor.snapshot().editing && active(m)?.col === E1.col;
  };

  test('with no key in the list, an arrow key still commits a complete formula', async () => {
    const m = await corrected('cell');
    caretTo(m, 9);
    expect(commits(m)).toBe(true);
    expect(content(m, 'D1')).toBe('=SUM(L11)');
  });

  test('after the text changes, an arrow key commits again', async () => {
    const m = await corrected('cell');
    walk(m, 'ArrowRight');
    type(m.field, 'B1,');
    caretTo(m, m.field.value.length);
    expect(commits(m)).toBe(true);
    expect(content(m, 'D1')).toBe('=SUM(B1,L11)');
  });

  test('the same text typed again takes no caret from the list before it', async () => {
    const m = await corrected('cell');
    walk(m, 'ArrowRight');
    m.field.setSelectionRange(8, 9);
    type(m.field, ')');
    expect(draft(m)).toBe('=SUM(L11)');
    expect(commits(m)).toBe(true);
  });

  test('after a completed name and a pick, an arrow key commits the closed formula', async () => {
    const m = await open('cell', '=su');
    walk(m, 'ArrowLeft');
    key(m.field, 'Tab');
    key(m.field, 'ArrowLeft');
    type(m.field, ')');
    expect(draft(m)).toBe('=SUM(C1)');
    expect(commits(m)).toBe(true);
  });

  test('F2 after the walk lets an arrow key commit, and F2 again moves the caret', async () => {
    const m = await corrected('cell');
    walk(m, 'ArrowRight');
    key(m.field, 'F2');
    key(m.field, 'F2');
    expect(walk(m, 'ArrowRight')).toBe(true);
    key(m.field, 'F2');
    expect(commits(m)).toBe(true);
  });

  test('a key of an input method in the list changes nothing after it', async () => {
    const m = await corrected('cell');
    expect(key(m.field, 'ArrowRight', { isComposing: true }).defaultPrevented).toBe(false);
    expect(draft(m)).toBe('=SUM(L11)');
    caretTo(m, 9);
    expect(commits(m)).toBe(true);
  });

  test('the next edit starts with its own keys', async () => {
    const m = await corrected('cell');
    walk(m, 'ArrowRight');
    m.editor.cancelEdit();
    m.editor.beginEdit('', 'enter');
    type(m.field, '=SUM(L11)');
    expect(commits(m)).toBe(true);
  });

  test('with the edited cell out of the window, the first key only shows the cell', async () => {
    const rows = Array.from({ length: 80 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join('');
    const m = await open('cell', '=SUM(L11)', { sheets: [{ ...SHEET, rows }] });
    caretTo(m, 4);
    m.scroller.scrollTop = 1200;
    m.scroller.dispatchEvent(new (win(m.scroller).Event)('scroll'));
    flushEditor(m.editor);
    expect(m.input.hasAttribute('data-offscreen')).toBe(true);
    expect(key(m.field, 'ArrowRight').defaultPrevented).toBe(true);
    expect([m.input.hasAttribute('data-offscreen'), draft(m)]).toEqual([false, '=SUM(L11)']);
    flushEditor(m.editor);
    caretTo(m, 4);
    expect([walk(m, 'ArrowRight'), walk(m, 'ArrowRight')]).toEqual([true, true]);
    expect([draft(m), active(m)]).toEqual(['=SUM(L11)', D1]);
  });

  test('while another sheet shows, Left and Right keep the draft and the sheet', async () => {
    const m = await open('cell', '=SUM(', { sheets: [SHEET, OTHER] });
    expect(m.editor.setActiveSheet(1)).toBe(true);
    m.editor.focus();
    flushEditor(m.editor);
    click(m, 'A1');
    type(m.field, ',su');
    flushEditor(m.editor);
    expect(options(m).length).toBeGreaterThan(1);
    for (let i = 0; i < 4; i += 1) expect(walk(m, 'ArrowLeft')).toBe(true);
    expect([draft(m), m.editor.snapshot().activeSheet]).toEqual(['=SUM(Other!A1,su', 1]);
    expect(m.doc.activeElement).toBe(m.input);
  });
});

test('after the walk leaves the list, the cue says that the arrow keys move the caret', async () => {
  const m = await corrected('cell');
  const cue = m.doc.createElement('span');
  cue.className = 'xlsx-cell-content-keys';
  m.bar.after(cue);
  walk(m, 'ArrowRight');
  expect(cue.title).toBe('Arrow keys move in the text. F2: arrows finish');
  type(m.field, 'B1,');
  caretTo(m, m.field.value.length);
  expect(cue.title).toBe('Arrow keys finish the edit. F2: move in text');
});
