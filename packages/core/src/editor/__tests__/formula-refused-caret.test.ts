// The arrow keys after a commit refused the text of a formula (`FormulaRefusal.stops`). ROUND needs
// `number-digits` (ECMA-376 Part 1, 18.17.7.278), so `=ROUND(B6)` stays open. Another commit of the
// same text gives the same reason, so Left and Right move the caret to the missing part, in the cell
// editor as in a formula bar field. The arrow keys still pick a cell where the formula waits for one.
//
// The standard does not say how an editor moves the caret, so these tests hold the rules. happy-dom
// moves no caret at a key, so `walk` moves it where the key keeps its default.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  open,
  revision,
  SHEET,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Open = Mounted & { readonly field: HTMLTextAreaElement };
const E1 = { row: 0, col: 4 };
const SHORT = '=ROUND(B6)';

const code = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;
const said = (m: Mounted) => m.host.querySelector('[aria-live="polite"]')?.textContent;

/** A caret that the browser moved, by a press in the field or by a key. */
function caretTo(m: Open, start: number, end = start): void {
  m.field.setSelectionRange(start, end);
  m.field.dispatchEvent(new (win(m.field).Event)('select'));
}

/** Press Left or Right as a browser does. True when the browser moved the caret. */
function walk(m: Open, k: 'ArrowLeft' | 'ArrowRight'): boolean {
  if (key(m.field, k).defaultPrevented) return false;
  const at = m.field.selectionStart + (k === 'ArrowLeft' ? -1 : 1);
  caretTo(m, Math.min(m.field.value.length, Math.max(0, at)));
  return true;
}

/** Press Enter. The bar leaves it to its adapter, which commits the edit. */
function enter(m: Open): void {
  key(m.field, 'Enter');
  if (m.field === m.bar) m.editor.commitEdit('down');
}

/** `text` typed over D1, and refused at Enter. */
async function refused(where: 'cell' | 'bar', text = SHORT): Promise<Open> {
  const m = await open(where, text);
  enter(m);
  expect([draft(m), m.doc.activeElement === m.field]).toEqual([text, true]);
  expect(code(m)).not.toBeNull();
  return m;
}

/** Add the node that each adapter renders after its content field, and give its text. */
function cueOf(m: Open): () => string {
  const cue = m.doc.createElement('span');
  cue.className = 'xlsx-cell-content-keys';
  m.bar.after(cue);
  caretTo(m, m.field.selectionStart);
  return () => cue.title;
}

for (const where of ['cell', 'bar'] as const)
  describe(`the arrow keys after a refused formula in the ${where}`, () => {
    test('Left moves the caret at once, and the added digits commit', async () => {
      const m = await refused(where);
      const [before, reason] = [revision(m), said(m)];
      expect(walk(m, 'ArrowLeft')).toBe(true);
      expect([draft(m), caret(m.field), active(m)]).toEqual([SHORT, [9, 9], D1]);
      // The reason stays until the text changes, and is not announced again.
      expect([code(m), said(m), revision(m)]).toEqual(['formula-syntax', reason, before]);
      type(m.field, ',2');
      expect([draft(m), code(m)]).toEqual(['=ROUND(B6,2)', null]);
      enter(m);
      expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '=ROUND(B6,2)']);
    });

    test('Left and Right walk through the whole text and commit nothing', async () => {
      const m = await refused(where);
      const before = revision(m);
      for (let i = 1; i <= 12; i += 1) {
        expect(walk(m, 'ArrowLeft')).toBe(true);
        expect(caret(m.field)[0]).toBe(Math.max(0, SHORT.length - i));
      }
      for (let i = 1; i <= 12; i += 1) expect(walk(m, 'ArrowRight')).toBe(true);
      expect([draft(m), caret(m.field)]).toEqual([SHORT, [10, 10]]);
      expect([revision(m), active(m), m.doc.activeElement === m.field]).toEqual([before, D1, true]);
    });

    test('F2 and then Left moves the caret too', async () => {
      const m = await refused(where);
      key(m.field, 'F2');
      expect(walk(m, 'ArrowLeft')).toBe(true);
      key(m.field, 'F2');
      expect(walk(m, 'ArrowLeft')).toBe(true);
      expect([draft(m), caret(m.field)]).toEqual([SHORT, [8, 8]]);
    });

    test('F2 with the reference selected still replaces it', async () => {
      const m = await refused(where);
      walk(m, 'ArrowLeft');
      caretTo(m, 7, 9);
      key(m.field, 'F2');
      expect(key(m.field, 'ArrowLeft').defaultPrevented).toBe(true);
      expect([draft(m), code(m)]).toEqual(['=ROUND(A6)', null]);
    });

    test('an arrow key still fills a missing operand and moves the pick', async () => {
      const m = await refused(where, '=SUM(');
      expect(walk(m, 'ArrowLeft')).toBe(false);
      expect([draft(m), code(m)]).toEqual(['=SUM(C1', null]);
      enter(m);
      expect(walk(m, 'ArrowLeft')).toBe(false);
      expect(draft(m)).toBe('=SUM(B1');
    });

    test('after a comma that the user adds, an arrow key picks a cell', async () => {
      const m = await refused(where);
      walk(m, 'ArrowLeft');
      type(m.field, ',');
      expect(walk(m, 'ArrowLeft')).toBe(false);
      expect(draft(m)).toBe('=ROUND(B6,C1)');
    });

    test('a key of an input method keeps the draft', async () => {
      const m = await refused(where);
      const composed = key(m.field, 'ArrowLeft', { isComposing: true });
      expect([composed.defaultPrevented, draft(m)]).toEqual([false, SHORT]);
      expect(walk(m, 'ArrowLeft')).toBe(true);
    });

    test('Enter gives the reason again, and Escape cancels the edit', async () => {
      const m = await refused(where);
      walk(m, 'ArrowLeft');
      enter(m);
      expect([draft(m), code(m), caret(m.field)]).toEqual([SHORT, 'formula-syntax', [9, 9]]);
      expect(walk(m, 'ArrowLeft')).toBe(true);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '']);
    });

    test('a refused save leaves the arrow keys with the caret', async () => {
      const m = await open(where, SHORT);
      expect(await m.editor.save()).toBeNull();
      expect(walk(m, 'ArrowLeft')).toBe(true);
      expect([draft(m), m.editor.snapshot().refusal?.command]).toEqual([SHORT, 'save']);
    });

    test('the cue names the use of the arrow keys', async () => {
      const m = await open(where, SHORT);
      const cue = cueOf(m);
      const caretCue = 'Arrow keys move in the text.';
      if (where === 'cell') expect(cue()).toStartWith('Arrow keys finish the edit.');
      enter(m);
      expect(cue()).toStartWith(caretCue);
      walk(m, 'ArrowLeft');
      expect(cue()).toStartWith(caretCue);
      type(m.field, ',2');
      expect(cue()).toStartWith(where === 'cell' ? 'Arrow keys finish the edit.' : caretCue);
    });
  });

describe('an arrow key that finishes an edit in the cell', () => {
  /** Whether Right commits the draft and moves to E1. */
  const commits = (m: Open): boolean => {
    const { defaultPrevented } = key(m.field, 'ArrowRight');
    return defaultPrevented && !m.editor.snapshot().editing && active(m)?.col === E1.col;
  };

  test('commits a complete formula, also one that the user corrected', async () => {
    const complete = await open('cell', '=ROUND(B6,2)');
    expect(commits(complete)).toBe(true);
    const m = await refused('cell');
    walk(m, 'ArrowLeft');
    type(m.field, ',2');
    expect(commits(m)).toBe(true);
    expect(content(m, 'D1')).toBe('=ROUND(B6,2)');
  });

  test('gives the reason first, and the next key moves the caret', async () => {
    const m = await open('cell', SHORT);
    expect(walk(m, 'ArrowLeft')).toBe(false);
    expect([draft(m), code(m), caret(m.field)]).toEqual([SHORT, 'formula-syntax', [10, 10]]);
    expect(walk(m, 'ArrowLeft')).toBe(true);
    expect(caret(m.field)).toEqual([9, 9]);
  });

  test('commits in the next edit, also with the same text in another cell', async () => {
    const m = await refused('cell');
    key(m.field, 'Escape');
    m.editor.beginEdit('', 'enter');
    type(m.field, SHORT);
    expect(walk(m, 'ArrowLeft')).toBe(false);
    expect(code(m)).toBe('formula-syntax');
  });

  test('commits after a refused value that a page writes to another cell', async () => {
    const m = await open('cell', '=B6');
    expect(m.editor.enterValue('=1+*2', { row: 3, col: 3 }).ok).toBe(false);
    expect(draft(m)).toBe('=B6');
    expect(commits(m)).toBe(true);
    expect(content(m, 'D1')).toBe('=B6');
  });

  test('stays with the grid after a refusal that is not about the text', async () => {
    const m = await open('cell', '=B6');
    m.input.dispatchEvent(new (win(m.input).Event)('compositionstart'));
    expect(m.editor.commitEdit('down').ok).toBe(false);
    expect(code(m)).toBe('composing');
    m.input.dispatchEvent(new (win(m.input).Event)('compositionend'));
    expect(commits(m)).toBe(true);
  });

  test('first shows a cell that is out of the window', async () => {
    const rows = Array.from({ length: 80 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join('');
    const m = await open('cell', SHORT, { sheets: [{ ...SHEET, rows }] });
    enter(m);
    m.scroller.scrollTop = 1200;
    m.scroller.dispatchEvent(new (win(m.scroller).Event)('scroll'));
    flushEditor(m.editor);
    expect(m.input.hasAttribute('data-offscreen')).toBe(true);
    expect(walk(m, 'ArrowLeft')).toBe(false);
    expect([m.input.hasAttribute('data-offscreen'), draft(m)]).toEqual([false, SHORT]);
    flushEditor(m.editor);
    expect(walk(m, 'ArrowLeft')).toBe(true);
  });
});
