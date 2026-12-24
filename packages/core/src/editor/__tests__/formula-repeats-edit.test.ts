// Repeated references in an open formula (`formula-repeats.ts`), and the keys that need no function
// key, in a happy-dom window: from the keyboard and the pointer, in the cell and in the formula bar.
// The user asks for the change of all of them with a key. Without that key, a pick and a typed
// character change the selected text alone.
//
// The draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at a commit. The
// standard does not say how an editor changes repeated references, so these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { runToolbarCommand } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  caret,
  click,
  content,
  destroyEditors,
  drag,
  draft,
  key,
  mount,
  open,
  options,
  OTHER,
  press,
  release,
  revision,
  SHEET,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Open = Mounted & { readonly field: HTMLTextAreaElement };
const WHERE = ['cell', 'bar'] as const;
const E = { ctrlKey: true };
const SHIFT_E = { ctrlKey: true, shiftKey: true };
/** The two keys that ask for all matching references. */
const KEYS = [
  ['Shift+F2', 'F2', { shiftKey: true }],
  ['Ctrl+Shift+E', 'E', SHIFT_E],
] as const;

const cueOf = (m: Open) => m.doc.querySelector('.xlsx-cell-content-keys') as HTMLElement;
const said = (m: Open) =>
  m.host.querySelector('[aria-live="polite"]')!.textContent!.replace(/\u00a0|\u200b/g, '');
/** The references that stand out in the text of the field. */
const strong = (m: Open) =>
  [...m.doc.querySelectorAll('.xlsx-formula-ink')].map(
    (layer) => layer.querySelectorAll('.xlsx-formula-ink-mark--active').length
  );
const undo = (m: Open) => runToolbarCommand(m.editor, 'history.undo');
const redo = (m: Open) => runToolbarCommand(m.editor, 'history.redo');

function select(m: Open, start: number, end = start): void {
  m.field.setSelectionRange(start, end);
  m.field.dispatchEvent(new (win(m.field).Event)('select'));
}

/** Add the node that each adapter renders after its content field. */
function withCue(m: Open): Open {
  const cue = m.doc.createElement('span');
  cue.className = 'xlsx-cell-content-keys';
  m.bar.after(cue);
  return m;
}

/** A draft over D1 with its `|` selection. */
async function started(
  where: (typeof WHERE)[number],
  marked: string,
  init: Parameters<typeof open>[2] = {}
): Promise<Open> {
  const [a, b, rest] = marked.split('|');
  const m = withCue(await open(where, a! + b + rest, init));
  select(m, a!.length, a!.length + b!.length);
  return m;
}
/** The same, after the key that asks for all matching references. */
async function together(...args: Parameters<typeof started>): Promise<Open> {
  const m = await started(...args);
  expect(key(m.field, 'F2', { shiftKey: true }).defaultPrevented).toBe(true);
  return m;
}

for (const where of WHERE)
  describe(`repeated references in the ${where}`, () => {
    for (const [name, k, init] of KEYS)
      test(`${name} changes all of them with one pick, and one undo takes it back`, async () => {
        const m = await started(where, '=|B2|+B2*C2&"B2"');
        expect(key(m.field, k, init).defaultPrevented).toBe(true);
        expect([draft(m), ...caret(m.field)]).toEqual(['=B2+B2*C2&"B2"', 1, 3]);
        click(m, 'C5');
        expect(draft(m)).toBe('=C5+C5*C2&"B2"');
        undo(m);
        expect([draft(m), ...caret(m.field)]).toEqual(['=B2+B2*C2&"B2"', 1, 3]);
        redo(m);
        expect(draft(m)).toBe('=C5+C5*C2&"B2"');
      });

    test('without the key, a pick changes the selected one alone', async () => {
      const m = await started(where, '=|B2|+B2');
      click(m, 'C5');
      expect(draft(m)).toBe('=C5+B2');
      expect(cueOf(m).hasAttribute('data-repeats')).toBe(false);
    });

    test('a typed character changes the selected text alone, and ends the choice', async () => {
      const m = await together(where, '=|B2|+B2');
      type(m.field, 'C');
      type(m.field, '3');
      expect(draft(m)).toBe('=C3+B2');
      expect(cueOf(m).hasAttribute('data-repeats')).toBe(false);
      select(m, 1, 3);
      click(m, 'C5');
      expect(draft(m)).toBe('=C5+B2');
    });

    test('a moved caret ends the choice, and the old selection does not bring it back', async () => {
      const m = await together(where, '=|B2|+B2');
      select(m, 4, 6);
      expect(said(m)).toBe('Matching references do not change together now');
      select(m, 1, 3);
      click(m, 'C5');
      expect(draft(m)).toBe('=C5+B2');
    });

    test('arrow keys move and extend all of them, as one undo step', async () => {
      const m = await together(where, '=SUM(|B2|)/COUNT(B2)');
      // In a stored or a corrected formula, F2 can come first: the cue says so.
      if (cueOf(m).title.endsWith('F2: pick cells')) key(m.field, 'F2');
      key(m.field, 'ArrowDown');
      const first = draft(m)!;
      expect(first).toMatch(/^=SUM\((\w\d)\)\/COUNT\(\1\)$/);
      key(m.field, 'ArrowDown');
      key(m.field, 'ArrowDown', { shiftKey: true });
      expect(draft(m)).toMatch(/^=SUM\((\w\d:\w\d)\)\/COUNT\(\1\)$/);
      undo(m);
      expect([draft(m), ...caret(m.field)]).toEqual(['=SUM(B2)/COUNT(B2)', 5, 7]);
      expect(cueOf(m).hasAttribute('data-repeats')).toBe(true);
    });

    test('a drag writes the range at each of them, and one undo takes it back', async () => {
      const m = await together(where, '=SUM(|B2|)/COUNT(B2)');
      press(m, 'B3');
      drag(m, 'C4');
      drag(m, 'C5');
      release(m, 'C5');
      expect(draft(m)).toBe('=SUM(B3:C5)/COUNT(B3:C5)');
      expect(said(m)).toBe('B3:C5 in 2 places');
      undo(m);
      expect(draft(m)).toBe('=SUM(B2)/COUNT(B2)');
    });

    test('Escape in a drag cancels the drag alone', async () => {
      const m = await together(where, '=|B2|+B2');
      press(m, 'B3');
      drag(m, 'C4');
      key(m.field, 'Escape');
      expect(draft(m)).toBe('=B2+B2');
      expect(cueOf(m).hasAttribute('data-repeats')).toBe(true);
      release(m, 'C4');
      click(m, 'C5');
      expect(draft(m)).toBe('=C5+C5');
    });

    test('Shift keeps the first cell of every selected range above the end', async () => {
      const m = await together(where, '=SUM($B$3:B5)+SUM(|$B$3:B5|)');
      click(m, 'B1', { shiftKey: true });
      expect(draft(m)).toBe('=SUM($B$3:B1)+SUM($B$3:B1)');
      undo(m);
      expect(draft(m)).toBe('=SUM($B$3:B5)+SUM($B$3:B5)');
      redo(m);
      expect(draft(m)).toBe('=SUM($B$3:B1)+SUM($B$3:B1)');
    });

    test('a later pick, also with Shift, changes them again', async () => {
      const m = await together(where, '=|B2|+B2');
      click(m, 'B3');
      click(m, 'B4');
      expect(draft(m)).toBe('=B4+B4');
      click(m, 'C6', { shiftKey: true });
      expect(draft(m)).toBe('=B4:C6+B4:C6');
    });

    test('F4 changes the markers of all of them, before and after a pick', async () => {
      const m = await together(where, '=|B2|+B2');
      key(m.field, 'F4');
      expect(draft(m)).toBe('=$B$2+$B$2');
      click(m, 'C5');
      expect(draft(m)).toBe('=$C$5+$C$5');
      key(m.field, 'F4');
      expect(draft(m)).toBe('=C$5+C$5');
      click(m, 'C6');
      expect(draft(m)).toBe('=C$6+C$6');
      undo(m);
      undo(m);
      undo(m);
      expect(draft(m)).toBe('=$B$2+$B$2');
    });

    test('Escape puts the start back in one undo step, and the next one cancels the edit', async () => {
      const m = await together(where, '=|B2|+B2');
      click(m, 'B3');
      click(m, 'C5');
      expect(key(m.field, 'Escape').defaultPrevented).toBe(true);
      expect([draft(m), ...caret(m.field)]).toEqual(['=B2+B2', 1, 3]);
      expect(cueOf(m).hasAttribute('data-repeats')).toBe(false);
      expect(said(m)).toBe('Matching references do not change together now');
      undo(m);
      expect(draft(m)).toBe('=C5+C5');
      redo(m);
      expect(draft(m)).toBe('=B2+B2');
      // A held Escape does not go on to the edit.
      key(m.field, 'Escape', { repeat: true });
      expect(m.editor.snapshot().editing).toBe(true);
      const before = revision(m);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, revision(m)]).toEqual([false, before]);
      expect(content(m, 'D1')).toBe('');
    });

    test('Escape with no pick yet ends the choice alone', async () => {
      const m = await together(where, '=|B2|+B2');
      key(m.field, 'Escape');
      expect([draft(m), ...caret(m.field)]).toEqual(['=B2+B2', 1, 3]);
      click(m, 'C5');
      expect(draft(m)).toBe('=C5+B2');
    });

    test('a pick on another sheet names it at each of them', async () => {
      const quoted: FixtureSheet = { ...OTHER, name: "It's here" };
      const m = await together(where, '=|B2|+B2', { sheets: [SHEET, quoted] });
      m.editor.setActiveSheet(1);
      flushEditor(m.editor);
      click(m, 'A1');
      expect(draft(m)).toBe("='It''s here'!A1+'It''s here'!A1");
      expect(m.editor.commitEdit('down')).toEqual({ ok: true });
      expect(content(m, 'D1')).toBe("='It''s here'!A1+'It''s here'!A1");
    });

    test('a commit writes one cell in one transaction', async () => {
      const m = await together(where, '=|B2|+B2');
      const before = revision(m);
      click(m, 'C5');
      expect(revision(m)).toBe(before);
      expect(m.editor.commitEdit('down')).toEqual({ ok: true });
      expect(revision(m)).toBe(before + 1);
      expect(content(m, 'D1')).toBe('=C5+C5');
      m.editor.undo();
      expect(content(m, 'D1')).toBe('');
    });

    test('an added argument ends the choice', async () => {
      const m = await together(where, '=SUM(|B2|)/COUNT(B2)');
      click(m, 'B3');
      click(m, 'C5', { ctrlKey: true });
      expect(draft(m)).toBe('=SUM(B3,C5)/COUNT(B3)');
      expect(cueOf(m).hasAttribute('data-repeats')).toBe(false);
    });

    test('the cue, the marks and the voice say how many, and how to stop', async () => {
      const m = await started(where, '=|B2|+B2*B2');
      expect(strong(m)).toEqual([1, 1]);
      key(m.field, 'F2', { shiftKey: true });
      expect(strong(m)).toEqual([3, 3]);
      expect(cueOf(m).title).toMatch(/^3 matches change together\. (Esc: stop|F2: pick cells)$/);
      expect(said(m)).toBe('3 matching references change together. Escape stops this.');
      click(m, 'C5');
      expect(cueOf(m).title).toBe('3 matches change together. Esc: stop');
      expect(said(m)).toBe('C5 in 3 places');
      key(m.field, 'F2', { shiftKey: true });
      expect(said(m)).toBe('3 matching references change together. Escape stops this.');
      expect([draft(m), strong(m)]).toEqual(['=C5+C5*C5', [3, 3]]);
      key(m.field, 'Escape');
      expect(strong(m)).toEqual([1, 1]);
    });

    test.each([
      ['=|B2|+$B$2', 'No other matching reference'],
      ['=|B|2+B2', 'Select one whole reference first'],
      [`=|B2|${'+B2'.repeat(64)}`, 'More than 64 matches: none selected'],
    ])('%#: says why nothing changes together', async (text, words) => {
      const m = await started(where, text);
      const before = draft(m);
      expect(key(m.field, 'F2', { shiftKey: true }).defaultPrevented).toBe(true);
      expect([cueOf(m).title, said(m), draft(m)]).toEqual([words, words, before]);
      // The next pick is a plain one.
      select(m, 1, 3);
      click(m, 'C5');
      expect(draft(m)).toBe(before!.replace('B2', 'C5'));
      expect(cueOf(m).title).not.toBe(words);
    });
  });

for (const where of WHERE)
  describe(`Ctrl+E in the ${where}`, () => {
    test('does what F2 does in an open formula', async () => {
      const m = await started(where, '=SUM(||');
      expect(cueOf(m).title).toBe('Arrow keys pick cells. F2: move in text');
      expect(key(m.field, 'e', E).defaultPrevented).toBe(true);
      expect(said(m)).toBe('Arrow keys move in the text.');
      expect(key(m.field, 'ArrowLeft').defaultPrevented).toBe(false);
      expect(key(m.field, 'E', E).defaultPrevented).toBe(true);
      expect(said(m)).toBe('Arrow keys pick cells.');
      key(m.field, 'ArrowLeft');
      expect(draft(m)).toBe('=SUM(C1');
    });

    test.each([
      ['Alt', { ctrlKey: true, altKey: true }],
      ['Command', { metaKey: true }],
      ['Control and Command', { ctrlKey: true, metaKey: true }],
      ['no modifier', {}],
    ])('with %s stays with the browser', async (_name, init) => {
      const m = await started(where, '=|B2|+B2');
      const title = cueOf(m).title;
      expect(key(m.field, 'e', init).defaultPrevented).toBe(false);
      expect(key(m.field, 'E', { ...init, shiftKey: true }).defaultPrevented).toBe(false);
      expect(cueOf(m).title).toBe(title);
    });

    test('and Ctrl+Shift+E stay with the browser in a value', async () => {
      const m = await started(where, '|12| kg');
      expect(key(m.field, 'e', E).defaultPrevented).toBe(false);
      expect(key(m.field, 'E', SHIFT_E).defaultPrevented).toBe(false);
      expect(draft(m)).toBe('12 kg');
    });

    test('does not go to the browser, or change the text, while the names show', async () => {
      const m = await started(where, '=SU||');
      expect(options(m).length).toBeGreaterThan(0);
      expect(key(m.field, 'e', E).defaultPrevented).toBe(true);
      expect(draft(m)).toBe('=SU');
    });
  });

test('Ctrl+E and Ctrl+Shift+E stay with the browser on the grid', async () => {
  const m = await mount();
  const grid = m.host.querySelector('.xlsx-grid') as HTMLElement;
  m.editor.select({ row: 0, col: 3 });
  for (const [k, init] of [
    ['e', E],
    ['E', SHIFT_E],
  ] as const)
    expect([key(grid, k, init).defaultPrevented, m.editor.snapshot().editing]).toEqual([
      false,
      false,
    ]);
});

describe('a stored formula in the bar', () => {
  const sheet: FixtureSheet = {
    name: 'Costs',
    headings: true,
    rows: [2, 3, 4, 5]
      .map((n) =>
        row(n, [
          c(`B${n}`, n),
          c(`C${n}`, n * 10),
          ...(n === 2 ? ['<c r="D2"><f>B2*C2+B2</f><v>1</v></c>'] : []),
        ])
      )
      .join(''),
  };
  /** D2 with `B2` selected in the bar, and no open edit. */
  async function shown(): Promise<Open> {
    const mounted = await mount({ sheets: [sheet] });
    const m = withCue({ ...mounted, field: mounted.bar });
    m.editor.selectReference('D2');
    flushEditor(m.editor);
    m.bar.focus();
    select(m, 1, 3);
    return m;
  }

  for (const mode of ['stored', 'draft'] as const)
    test(`a new count checks the selected text once in a narrow bar, ${mode}`, async () => {
      const m = mode === 'stored' ? await shown() : await started('bar', '=B2*C2+|B2|');
      select(m, 7, 9);
      const seen: number[] = [];
      Object.defineProperty(m.bar, 'scrollWidth', {
        get() {
          if (cueOf(m).hasAttribute('data-repeats')) seen.push(m.bar.selectionEnd);
          return 0;
        },
      });
      const before = revision(m);
      key(m.field, 'F2', { shiftKey: true });
      expect(seen).toEqual([9]);
      flushEditor(m.editor);
      expect(seen).toEqual([9]);
      expect([m.bar.value, ...caret(m.bar), revision(m)]).toEqual(['=B2*C2+B2', 7, 9, before]);
    });

  test('Shift+F2 opens no edit, and the first pick changes each of them', async () => {
    const m = await shown();
    const before = revision(m);
    expect(key(m.field, 'F2', { shiftKey: true }).defaultPrevented).toBe(true);
    expect([m.editor.snapshot().editing, cueOf(m).hasAttribute('data-repeats')]).toEqual([
      false,
      true,
    ]);
    key(m.field, 'F2');
    key(m.field, 'ArrowDown');
    const [, one, two] = /^=(\w\d)\*C2\+(\w\d)$/.exec(draft(m)!)!;
    expect(one).toBe(two!);
    expect(one).not.toBe('B2');
    m.editor.cancelEdit();
    expect([m.bar.value, revision(m)]).toEqual(['=B2*C2+B2', before]);
  });

  test('Escape ends the choice first, with no edit to cancel', async () => {
    const m = await shown();
    key(m.field, 'F2', { shiftKey: true });
    expect(key(m.field, 'Escape').defaultPrevented).toBe(true);
    expect([m.bar.value, cueOf(m).hasAttribute('data-repeats')]).toEqual(['=B2*C2+B2', false]);
    expect(m.editor.snapshot().editing).toBe(false);
  });

  test('the Control keys stay with the browser until the edit opens', async () => {
    const m = await shown();
    expect(key(m.field, 'e', E).defaultPrevented).toBe(false);
    expect(key(m.field, 'E', SHIFT_E).defaultPrevented).toBe(false);
    expect(m.editor.snapshot().editing).toBe(false);
  });

  test('the choice of one cell never reaches the next one', async () => {
    const m = await shown();
    key(m.field, 'F2', { shiftKey: true });
    m.editor.selectReference('B4');
    flushEditor(m.editor);
    m.editor.selectReference('D2');
    flushEditor(m.editor);
    m.bar.focus();
    select(m, 1, 3);
    key(m.field, 'F2');
    key(m.field, 'ArrowDown');
    expect(draft(m)!.endsWith('*C2+B2')).toBe(true);
  });
});
