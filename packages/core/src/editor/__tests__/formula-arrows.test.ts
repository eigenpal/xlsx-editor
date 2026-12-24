// The arrow keys of an open formula (`formula-arrows.ts`) in a happy-dom window: the first key writes
// the cell beside the edited cell where the formula waits for a reference, the next keys move it, and
// Shift moves its far corner, in the cell editor and in a formula bar field.
//
// A draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at the commit, and a
// reference names cells of the same worksheet (Part 1, 18.17.2.3). The standard does not say how an
// editor takes a reference from the keyboard, so these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { runToolbarCommand, toolbarCommandState } from '../index.ts';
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
  drag,
  insert,
  key,
  mount,
  type Mounted,
  open,
  outlines,
  press,
  release,
  revision,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const WHERE = ['cell', 'bar'] as const;
type Where = (typeof WHERE)[number];

const NAMES: Readonly<Record<string, string>> = {
  L: 'ArrowLeft',
  R: 'ArrowRight',
  U: 'ArrowUp',
  D: 'ArrowDown',
};

/** Press arrow keys in the field, such as `'L D'`. `+D` holds Shift. True when each was taken. */
function arrows(m: Mounted & { field: HTMLTextAreaElement }, keys: string): boolean {
  return keys
    .split(' ')
    .map((k) => key(m.field, NAMES[k.at(-1)!]!, { shiftKey: k.startsWith('+') }).defaultPrevented)
    .every(Boolean);
}

/** Open `text` over `ref`, with the keyboard in the cell editor or in the bar. */
async function openAt(where: Where, ref: string, text: string, sheets: readonly FixtureSheet[]) {
  const m = await mount({ sheets });
  m.editor.selectReference(ref);
  flushEditor(m.editor);
  const field = where === 'cell' ? m.input : m.bar;
  if (where === 'cell') m.editor.beginEdit('', 'enter');
  else m.bar.focus();
  type(field, text);
  flushEditor(m.editor);
  return { ...m, field };
}

const commit = (m: Mounted & { field: HTMLTextAreaElement }, where: Where) =>
  where === 'cell' ? key(m.field, 'Enter') : m.editor.commitEdit('down');

const STOCK: FixtureSheet = {
  name: 'Stock',
  headings: true,
  rows: Array.from({ length: 20 }, (_, i) =>
    row(i + 1, [c(`K${i + 1}`, i + 1), c(`L${i + 1}`, i * 2)])
  ).join(''),
};

for (const where of WHERE)
  for (const typing of [true, false])
    describe(`a formula in the ${where}, ${typing ? 'with' : 'without'} the insert command`, () => {
      test('the first key picks, the next ones move, and typing goes on', async () => {
        const m = await open(where, '=SUM(', { typing });
        const before = revision(m);
        expect(arrows(m, 'L')).toBe(true);
        expect([draft(m), m.field.value, m.input.value]).toEqual(Array(3).fill('=SUM(C1'));
        expect(caret(m.field)).toEqual([7, 7]);
        expect(outlines(m)).toBe(1);
        expect(m.doc.activeElement).toBe(m.field);
        expect(arrows(m, 'D D L')).toBe(true);
        expect(draft(m)).toBe('=SUM(B3');
        expect(arrows(m, '+D +D +R +U')).toBe(true);
        expect(draft(m)).toBe('=SUM(B3:C4');
        expect(arrows(m, '+U +L')).toBe(true);
        expect(draft(m)).toBe('=SUM(B3');
        // Past the first cell, the range goes the other way.
        expect(arrows(m, '+U')).toBe(true);
        expect(draft(m)).toBe('=SUM(B2:B3');
        type(m.field, ',');
        expect(arrows(m, 'L')).toBe(true);
        expect(draft(m)).toBe('=SUM(B2:B3,C1');
        type(m.field, ')');
        expect([active(m), revision(m)]).toEqual([D1, before]);
        commit(m, where);
        expect(content(m, 'D1')).toBe('=SUM(B2:B3,C1)');
        expect(m.editor.undo().ok).toBe(true);
        expect(content(m, 'D1')).toBe('');
        expect(m.editor.undo().ok).toBe(false);
      });

      test('F4 pins the pick, and the next keys keep the markers', async () => {
        const m = await open(where, '=2*', { typing });
        arrows(m, 'L D');
        key(m.field, 'F4');
        expect(draft(m)).toBe('=2*$C$2');
        expect(arrows(m, 'D')).toBe(true);
        expect(draft(m)).toBe('=2*$C$3');
        expect(arrows(m, '+D')).toBe(true);
        expect(draft(m)).toBe('=2*$C$3:$C$4');
        key(m.field, 'F4');
        expect(draft(m)).toBe('=2*C$3:C$4');
        type(m.field, '+1');
        expect(draft(m)).toBe('=2*C$3:C$4+1');
      });

      test('a run of keys is one undo step, and F4 is its own', async () => {
        const m = await open(where, '=SUM(', { typing });
        arrows(m, 'L D D +D');
        expect(draft(m)).toBe('=SUM(C3:C4');
        key(m.field, 'F4');
        arrows(m, '+D +D');
        expect(draft(m)).toBe('=SUM($C$3:$C$6');
        const step = (kind: 'undo' | 'redo') => {
          expect(toolbarCommandState(m.editor.snapshot(), `history.${kind}`).enabled).toBe(true);
          expect(runToolbarCommand(m.editor, `history.${kind}`).ok).toBe(true);
          return draft(m);
        };
        expect([step('undo'), step('undo'), step('undo')]).toEqual([
          '=SUM($C$3:$C$4',
          '=SUM(C3:C4',
          '=SUM(',
        ]);
        expect(caret(m.field)).toEqual([5, 5]);
        expect([step('redo'), step('redo'), step('redo')]).toEqual([
          '=SUM(C3:C4',
          '=SUM($C$3:$C$4',
          '=SUM($C$3:$C$6',
        ]);
        // The pick is live again, and a new key ends the redo.
        step('undo');
        expect(arrows(m, '+U')).toBe(true);
        expect(draft(m)).toBe('=SUM($C$3');
        expect(toolbarCommandState(m.editor.snapshot(), 'history.redo').enabled).toBe(false);
        expect(m.editor.snapshot().editing).toBe(true);
      });

      test('after an undo to the empty argument, a key picks again', async () => {
        const m = await open(where, '=SUM(', { typing });
        arrows(m, 'L');
        expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
        expect(arrows(m, 'D')).toBe(true);
        expect(draft(m)).toBe('=SUM(D2');
      });
    });

for (const where of WHERE)
  describe(`where the keys pick in the ${where}`, () => {
    test('M18 takes L18 as its first argument', async () => {
      const m = await openAt(where, 'M18', '=SUM(', [STOCK]);
      expect(arrows(m, 'L')).toBe(true);
      expect(draft(m)).toBe('=SUM(L18');
      expect(active(m)).toEqual({ row: 17, col: 12 });
    });

    test.each(['=', '=-', '=B1*', '=SUM(B1,', '=SUM(B1, ', '=B1&', '=IF(B1>'])(
      '%s waits for a reference',
      async (text) => {
        const m = await open(where, text);
        expect(arrows(m, 'L')).toBe(true);
        expect(draft(m)).toBe(`${text}C1`);
      }
    );

    test.each(['=SUM(B1', '=SUM(B1:B2', '=B1', '=2', '="a', '=SUM(B1)', '={1,', 'text', '12'])(
      '%s keeps its text: the key has its earlier use',
      async (text) => {
        const m = await open(where, text);
        const taken = arrows(m, 'L');
        // The cell editor commits or refuses, as before. The bar leaves the key to the caret.
        if (where === 'bar') expect([taken, draft(m)]).toEqual([false, text]);
        else expect([taken, draft(m) ?? content(m, 'D1')]).toEqual([true, text]);
      }
    );

    test('after a range operator, only the second end moves', async () => {
      const m = await open(where, '=SUM(B2:');
      expect(arrows(m, 'D D')).toBe(true);
      expect(draft(m)).toBe('=SUM(B2:B4');
      expect(arrows(m, '+R')).toBe(true);
      expect(draft(m)).toBe('=SUM(B2:C4');
      key(m.field, 'F4');
      expect(arrows(m, 'D')).toBe(true);
      expect(draft(m)).toBe('=SUM($B$2:$C$5');
    });

    test('no key with another modifier starts a pick, and Shift alone starts none', async () => {
      const m = await open(where, '=SUM(');
      expect(key(m.field, 'ArrowLeft', { shiftKey: true }).defaultPrevented).toBe(false);
      for (const init of [{ ctrlKey: true }, { metaKey: true }])
        expect(key(m.field, 'ArrowLeft', init).defaultPrevented).toBe(false);
      expect(draft(m)).toBe('=SUM(');
      arrows(m, 'L');
      key(m.field, 'ArrowLeft', { altKey: true });
      expect(draft(m)).toBe('=SUM(C1');
    });

    test('a composed key belongs to the input method', async () => {
      const m = await open(where, '=SUM(');
      expect(key(m.field, 'ArrowLeft', { isComposing: true }).defaultPrevented).toBe(false);
      if (where === 'bar') m.editor.setEditText('=SUM(', { composing: true });
      else m.input.dispatchEvent(new (win(m.input).Event)('compositionstart'));
      key(m.field, 'ArrowLeft');
      expect(draft(m)).toBe('=SUM(');
    });

    test('Up and Down stay in the open list, and pick after it closes', async () => {
      const m = await open(where, '=su');
      const first = chosen(m);
      arrows(m, 'D');
      expect(chosen(m)).not.toBe(first);
      arrows(m, 'U');
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=SUM(');
      expect(arrows(m, 'D')).toBe(true);
      expect(draft(m)).toBe('=SUM(D2');
    });

    test('Escape after a pick cancels the edit and restores the cell', async () => {
      const m = await open(where, '=SUM(');
      const before = revision(m);
      arrows(m, 'L D');
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, revision(m), outlines(m)]).toEqual([false, before, 0]);
      expect(content(m, 'D1')).toBe('');
    });

    test('a moved caret ends the pick, so no key replaces the reference', async () => {
      const m = await open(where, '=SUM(');
      arrows(m, 'L');
      m.field.setSelectionRange(6, 6);
      arrows(m, 'D');
      expect(draft(m)).toBe('=SUM(C1');
    });

    test('a key moves the reference of a press, and Shift moves the end of a drag', async () => {
      const m = await open(where, '=SUM(');
      press(m, 'B2');
      drag(m, 'C4');
      release(m, 'C4');
      expect(arrows(m, '+D')).toBe(true);
      expect(draft(m)).toBe('=SUM(B2:C5');
      expect(arrows(m, 'D')).toBe(true);
      expect(draft(m)).toBe('=SUM(B3');
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      expect(draft(m)).toBe('=SUM(B2:C4');
      click(m, 'C6');
      expect(draft(m)).toBe('=SUM(C6');
    });

    test('a key ends a drag that still runs, and the pointer writes no more', async () => {
      const m = await open(where, '=SUM(');
      press(m, 'B2');
      drag(m, 'C3');
      expect(arrows(m, '+D')).toBe(true);
      expect(draft(m)).toBe('=SUM(B2:C4');
      drag(m, 'C6');
      release(m, 'C6');
      expect(draft(m)).toBe('=SUM(B2:C4');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe('=SUM(B2:C3');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe('=SUM(');
    });

    test('a press after the keys takes the place of the pick, and Shift extends it', async () => {
      const m = await open(where, '=SUM(');
      arrows(m, 'L D');
      click(m, 'B5', { shiftKey: true });
      expect(draft(m)).toBe('=SUM(B2:C5');
      arrows(m, 'D');
      click(m, 'B6');
      expect(draft(m)).toBe('=SUM(B6');
    });

    test('a refused commit lets a key fill the missing operand only', async () => {
      const m = await open(where, '=B2*');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      expect(arrows(m, 'L')).toBe(true);
      expect([draft(m), m.editor.snapshot().refusal]).toEqual(['=B2*C1', null]);
    });

    test('says each picked reference once in the live region', async () => {
      const m = await open(where, '=SUM(');
      const said = () => m.host.querySelector('[aria-live="polite"]')?.textContent;
      arrows(m, 'L');
      expect(said()).toBe('C1');
      arrows(m, '+D');
      expect(said()).toBe('C1:C2');
    });
  });

describe('F2 and stored formulas', () => {
  test('the cell editor moves the caret after F2, and picks after F2 again', async () => {
    const m = await open('cell', '=SUM(');
    key(m.field, 'F2');
    expect(arrows(m, 'L')).toBe(false);
    expect(draft(m)).toBe('=SUM(');
    key(m.field, 'F2');
    expect(arrows(m, 'L')).toBe(true);
    key(m.field, 'F2');
    expect(arrows(m, 'D')).toBe(false);
    expect(draft(m)).toBe('=SUM(C1');
  });

  test('the bar moves the caret after F2, and picks after F2 again', async () => {
    const m = await open('bar', '=SUM(');
    expect(key(m.bar, 'F2').defaultPrevented).toBe(true);
    expect(arrows(m, 'L')).toBe(false);
    key(m.bar, 'F2');
    expect(arrows(m, 'L')).toBe(true);
    expect(draft(m)).toBe('=SUM(C1');
  });

  /** D1 holds `=SUM(B1)`, and its edit is open in the cell, or its text has the keyboard in the bar. */
  async function stored(where: Where) {
    const m = await open('cell', '=SUM(B1)');
    key(m.input, 'Enter');
    m.editor.select(D1);
    flushEditor(m.editor);
    const field = where === 'cell' ? m.input : m.bar;
    if (where === 'cell') m.editor.beginEdit(undefined, 'edit');
    else {
      m.bar.focus();
      m.bar.setSelectionRange(8, 8);
    }
    return { ...m, field };
  }

  for (const where of WHERE) {
    test(`an edit of a stored formula in the ${where} picks after a typed operator`, async () => {
      const m = await stored(where);
      if (where === 'bar') {
        // With no open edit, no key acts, F2 included.
        expect(arrows(m, 'L')).toBe(false);
        expect(key(m.bar, 'F2').defaultPrevented).toBe(false);
        expect(m.editor.snapshot().editing).toBe(false);
      }
      expect(arrows(m, 'L')).toBe(false);
      type(m.field, '+');
      expect(arrows(m, 'L D')).toBe(true);
      expect(draft(m)).toBe('=SUM(B1)+C2');
    });
  }

  test('a new formula over a stored one picks in the bar', async () => {
    const m = await stored('bar');
    m.bar.setSelectionRange(0, m.bar.value.length);
    type(m.bar, '=2*');
    expect(arrows(m, 'L')).toBe(true);
    expect(draft(m)).toBe('=2*C1');
    // The choice ends with the edit: the next stored formula starts with the caret.
    m.editor.commitEdit();
    m.editor.select(D1);
    m.bar.focus();
    m.bar.setSelectionRange(3, 5);
    insert(m.bar, '');
    m.bar.dispatchEvent(
      new (win(m.bar).InputEvent)('input', { bubbles: true, inputType: 'deleteContentBackward' })
    );
    expect(draft(m)).toBe('=2*');
    expect(arrows(m, 'L')).toBe(false);
  });

  test('a caret that moves through the bar never picks at a place that waits', async () => {
    const m = await open('bar', '=SUM(,1)');
    m.bar.setSelectionRange(5, 5);
    expect(arrows(m, 'R')).toBe(false);
    expect(draft(m)).toBe('=SUM(,1)');
    // F2 there picks at the caret.
    key(m.bar, 'F2');
    expect(arrows(m, 'L')).toBe(true);
    expect(draft(m)).toBe('=SUM(C1,1)');
  });

  test('view mode takes no key', async () => {
    const m = await open('bar', '=SUM(');
    m.editor.cancelEdit();
    m.editor.setMode('view');
    m.bar.focus();
    for (const k of ['ArrowLeft', 'F2']) expect(key(m.bar, k).defaultPrevented).toBe(false);
    expect(draft(m)).toBeNull();
  });
});

describe('the cells that a key can reach', () => {
  const sheet = (more: Partial<FixtureSheet>): FixtureSheet => ({ ...STOCK, ...more });

  for (const where of WHERE) {
    test(`${where}: at the edges of the sheet, the draft stays open as it is`, async () => {
      const m = await openAt(where, 'A1', '=SUM(', [STOCK]);
      expect(arrows(m, 'L U')).toBe(true);
      expect(draft(m)).toBe('=SUM(');
      arrows(m, 'R');
      expect(draft(m)).toBe('=SUM(B1');
      expect(arrows(m, 'U +U')).toBe(true);
      expect(draft(m)).toBe('=SUM(B1');
      const last = await openAt(where, 'XFD1048576', '=', [STOCK]);
      expect(arrows(last, 'R D')).toBe(true);
      expect(draft(last)).toBe('=');
      arrows(last, 'L');
      expect(draft(last)).toBe('=XFC1048576');
    });

    test(`${where}: hidden rows and columns are passed over`, async () => {
      const rows = [1, 2, 3, 4, 5]
        .map((n) => row(n, [c(`A${n}`, n)], n === 2 || n === 3 ? 'hidden="1"' : ''))
        .join('');
      const cols = '<cols><col min="2" max="3" width="9" hidden="1" customWidth="1"/></cols>';
      const m = await openAt(where, 'D1', '=SUM(', [sheet({ rows, cols })]);
      arrows(m, 'L');
      expect(draft(m)).toBe('=SUM(A1');
      arrows(m, 'D');
      expect(draft(m)).toBe('=SUM(A4');
      arrows(m, '+U');
      expect(draft(m)).toBe('=SUM(A1:A4');
    });

    test(`${where}: a merged range is one cell, and a range grows over it`, async () => {
      const m = await openAt(where, 'D3', '=SUM(', [sheet({ merges: ['B2:C4'] })]);
      arrows(m, 'L');
      expect(draft(m)).toBe('=SUM(B2');
      arrows(m, 'D');
      expect(draft(m)).toBe('=SUM(B5');
      arrows(m, '+U');
      expect(draft(m)).toBe('=SUM(B2:C5');
      arrows(m, '+U');
      expect(draft(m)).toBe('=SUM(B1:C5');
      arrows(m, '+D +D');
      expect(draft(m)).toBe('=SUM(B5');
    });

    test(`${where}: a key inside a grown range changes no text and adds no undo step`, async () => {
      const merges = ['B2:C2', 'C3:C6'];
      const m = await openAt(where, 'D1', '=SUM(', [sheet({ merges })]);
      arrows(m, 'L +D +D');
      expect(draft(m)).toBe('=SUM(B1:C6');
      expect(arrows(m, '+L')).toBe(true);
      expect(draft(m)).toBe('=SUM(B1:C6');
      key(m.field, 'F4');
      expect(arrows(m, '+D')).toBe(true);
      expect(draft(m)).toBe('=SUM($B$1:$C$6');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe('=SUM(B1:C6');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe('=SUM(');
    });

    test(`${where}: a key goes over the frozen lines and scrolls the picked cell in`, async () => {
      const viewChildren =
        '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>';
      const m = await openAt(where, 'B4', '=SUM(', [sheet({ viewChildren })]);
      arrows(m, 'U U U');
      expect(draft(m)).toBe('=SUM(B1');
      arrows(m, Array(60).fill('D').join(' '));
      expect(draft(m)).toBe('=SUM(B61');
      flushEditor(m.editor);
      expect(m.scroller.scrollTop).toBeGreaterThan(0);
      expect(outlines(m)).toBe(1);
      expect(m.host.querySelector('.xlsx-row-heads [data-row="60"]')).not.toBeNull();
      if (where === 'cell') expect(m.input.hasAttribute('data-offscreen')).toBe(true);
      // The next key moves the pick, and does not scroll back to the edited cell first.
      const top = m.scroller.scrollTop;
      arrows(m, 'U');
      flushEditor(m.editor);
      expect([draft(m), m.scroller.scrollTop]).toEqual(['=SUM(B60', top]);
      type(m.field, ')');
      commit(m, where);
      expect(content(m, 'B4')).toBe('=SUM(B60)');
    });
  }
});

describe('the undo list of the browser', () => {
  interface Entry {
    readonly from: readonly [string, number, number];
    readonly to: readonly [string, number, number];
  }
  /** One undo list, as a browser keeps for typed text and for `insertText` commands. */
  async function listed(where: Where, text: string) {
    const m = await open(where, '');
    const { field } = m;
    const [done, undone]: [Entry[], Entry[]] = [[], []];
    const now = () => [field.value, field.selectionStart, field.selectionEnd] as const;
    const tell = (inputType: string) =>
      field.dispatchEvent(new (win(field).InputEvent)('input', { bubbles: true, inputType }));
    const enter = (typed: string) => {
      const from = now();
      insert(field, typed);
      undone.length = 0;
      done.push({ from, to: now() });
      tell('insertText');
    };
    const step = (kind: 'undo' | 'redo') => {
      const entry = (kind === 'undo' ? done : undone).pop();
      if (!entry) return false;
      (kind === 'undo' ? undone : done).push(entry);
      const [value, start, end] = kind === 'undo' ? entry.from : entry.to;
      field.value = value;
      field.setSelectionRange(start, end);
      tell(kind === 'undo' ? 'historyUndo' : 'historyRedo');
      return true;
    };
    (m.doc as { execCommand: unknown }).execCommand = (name: string, _ui: boolean, typed = '') => {
      if (name === 'undo' || name === 'redo') return step(name);
      enter(typed);
      return true;
    };
    enter(text);
    const press = (kind: 'undo' | 'redo') => {
      const init = { ctrlKey: true };
      if (!key(field, kind === 'undo' ? 'z' : 'y', init).defaultPrevented) step(kind);
      return draft(m);
    };
    return { ...m, done, enter, press };
  }

  for (const where of WHERE)
    test(`${where}: a run is one entry, and typing around it keeps its own`, async () => {
      const m = await listed(where, '=SUM(');
      arrows(m, 'L D D +D');
      expect([draft(m), m.done.length]).toEqual(['=SUM(C3:C4', 2]);
      m.enter(',');
      arrows(m, 'L D');
      m.enter(')');
      expect([draft(m), m.done.length]).toEqual(['=SUM(C3:C4,C2)', 5]);
      const back = ['=SUM(C3:C4,C2', '=SUM(C3:C4,', '=SUM(C3:C4', '=SUM('];
      expect(back.map(() => m.press('undo'))).toEqual(back);
      const again = [...back.slice(0, 3).reverse(), '=SUM(C3:C4,C2)'];
      expect(again.map(() => m.press('redo'))).toEqual(again);
      expect(m.editor.snapshot().editing).toBe(true);
    });

  test('a run that comes back to its start leaves no step', async () => {
    const m = await listed('cell', '=SUM(');
    click(m, 'C2');
    arrows(m, 'D U');
    expect(draft(m)).toBe('=SUM(C2');
    arrows(m, 'D');
    expect(draft(m)).toBe('=SUM(C3');
    expect([m.press('undo'), m.press('undo')]).toEqual(['=SUM(C2', '=SUM(']);
  });
});
