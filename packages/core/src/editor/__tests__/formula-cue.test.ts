// The cue of the arrow keys in an open formula, and the words of the live region (`formula-cue.ts`),
// in a happy-dom window. The cue must name what the next arrow key does, so each case reads the cue
// first and then presses the key. The live region must never keep a reference that the formula does
// not hold any more.
//
// The draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at a commit. The
// standard does not say how an editor shows the use of a key, so these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { relabelEditor, runToolbarCommand } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  click,
  destroyEditors,
  drag,
  draft,
  key,
  mount,
  open,
  options,
  press,
  release,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const WHERE = ['cell', 'bar'] as const;
type Where = (typeof WHERE)[number];
type Open = Mounted & { readonly field: HTMLTextAreaElement };
type Use = 'pick' | 'caret' | 'commit';

const NOW: Readonly<Record<Use, string>> = {
  pick: 'Arrow keys pick cells.',
  caret: 'Arrow keys move in the text.',
  commit: 'Arrow keys finish the edit.',
};
const NEXT: Readonly<Record<Use, string>> = {
  pick: 'F2: pick cells',
  caret: 'F2: move in text',
  commit: 'F2: arrows finish',
};

const brackets = (m: Open) => m.doc.querySelectorAll('.xlsx-formula-ink-point');
const cueOf = (m: Open) => m.doc.querySelector('.xlsx-cell-content-keys') as HTMLElement;
const full = (m: Open) => cueOf(m).querySelector('.xlsx-cell-content-keys-full')?.textContent ?? '';
const said = (m: Open) =>
  m.host.querySelector('[aria-live="polite"]')!.textContent!.replace(/\u00a0|\u200b/g, '');

/** The lines of the short form, for a narrow editor. */
const brief = (m: Open) =>
  [...cueOf(m).querySelectorAll('.xlsx-cell-content-keys-brief > span')].map((l) => l.textContent);

/** The uses that the cue names: now, and after F2. */
function uses(m: Open): { now: Use; next: Use } | null {
  const text = full(m);
  const now = (Object.keys(NOW) as Use[]).find((use) => text.startsWith(NOW[use]));
  if (!now) return null;
  return { now, next: (Object.keys(NEXT) as Use[]).find((use) => text.endsWith(NEXT[use])) ?? now };
}

/** Add the node that each adapter renders after its content field. */
function withCue(m: Open): Open {
  const cue = m.doc.createElement('span');
  cue.className = 'xlsx-cell-content-keys';
  m.bar.after(cue);
  moved(m);
  return m;
}
const started = async (where: Where, text: string) => withCue(await open(where, text));

/** The event of a caret that moved. */
const moved = (m: Open) => m.field.dispatchEvent(new (win(m.field).Event)('select'));
function caretTo(m: Open, start: number, end = start): void {
  m.field.setSelectionRange(start, end);
  moved(m);
}

/** What an arrow key did. */
function pressed(m: Open, k: string): Use {
  const { defaultPrevented } = key(m.field, k);
  if (!defaultPrevented) return 'caret';
  const s = m.editor.snapshot();
  return !s.editing || s.refusal ? 'commit' : 'pick';
}

const formula = (ref: string, text: string) => `<c r="${ref}"><f>${text}</f><v>1</v></c>`;
const STORED: FixtureSheet = {
  name: 'Costs',
  headings: true,
  rows: Array.from({ length: 6 }, (_, i) => {
    const n = i + 1;
    return row(n, [
      c(`B${n}`, n),
      c(`C${n}`, n * 10),
      ...(n === 2 ? [formula('D2', 'B2*C2')] : []),
    ]);
  }).join(''),
};

/** Edit the stored formula of D2, as F2 or a press in the bar does. */
async function stored(where: Where): Promise<Open> {
  const m = await open(where, '=', { sheets: [STORED] });
  m.editor.cancelEdit();
  m.editor.selectReference('D2');
  flushEditor(m.editor);
  if (where === 'cell') m.editor.beginEdit(undefined, 'edit');
  else {
    m.bar.focus();
    m.bar.setSelectionRange(m.bar.value.length, m.bar.value.length);
  }
  return withCue(m);
}

/** The states of a draft, each from a new edit. */
const STATES: readonly (readonly [name: string, start: (where: Where) => Promise<Open>])[] = [
  ...['=', '=SUM(', '=B2', '=B2+', '=SUM(B2)', '=SUM(B2,', '={', '="x', '=B2:', '=1', '=-'].map(
    (text) => [text, (where: Where) => started(where, text)] as const
  ),
  [
    'a pick',
    async (where) => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      return m;
    },
  ],
  [
    'typing after a pick',
    async (where) => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      type(m.field, '*');
      return m;
    },
  ],
  [
    'a pointer pick',
    async (where) => {
      const m = await started(where, '=SUM(');
      click(m, 'B2');
      return m;
    },
  ],
  [
    'F4',
    async (where) => {
      const m = await started(where, '=SUM(');
      click(m, 'B2');
      key(m.field, 'F4');
      return m;
    },
  ],
  [
    'an undone pick',
    async (where) => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      runToolbarCommand(m.editor, 'history.undo');
      return m;
    },
  ],
  [
    'a caret in the middle',
    async (where) => {
      const m = await started(where, '=SUM(,B2)');
      caretTo(m, 5);
      return m;
    },
  ],
  [
    'a selected reference',
    async (where) => {
      const m = await started(where, '=SUM(B2)');
      caretTo(m, 5, 7);
      return m;
    },
  ],
  [
    'a refused commit',
    async (where) => {
      const m = await started(where, '=B2*');
      m.editor.commitEdit('down');
      return m;
    },
  ],
  [
    'a pick after a refused commit',
    async (where) => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      m.editor.commitEdit('down');
      return m;
    },
  ],
  [
    'a stored formula with an operator',
    async (where) => {
      const m = await stored(where);
      type(m.field, '+');
      return m;
    },
  ],
  [
    'a stored formula with a digit',
    async (where) => {
      const m = await stored(where);
      type(m.field, '0');
      return m;
    },
  ],
];

for (const where of WHERE)
  describe(`the cue of the arrow keys in the ${where}`, () => {
    for (const [name, start] of STATES) {
      for (const k of ['ArrowLeft', 'ArrowDown'])
        test(`${name}: names what ${k} does`, async () => {
          const m = await start(where);
          const now = uses(m)!.now;
          const caret = m.field.selectionStart === m.field.selectionEnd;
          expect(brackets(m).length).toBe(now === 'pick' && caret ? 1 : 0);
          expect(pressed(m, k)).toBe(now);
        });

      test(`${name}: names what F2 changes, at each F2`, async () => {
        const m = await start(where);
        for (let i = 0; i < 4; i += 1) {
          const { next } = uses(m)!;
          key(m.field, 'F2');
          // At once, and still after the key goes up.
          expect(uses(m)!.now).toBe(next);
          expect(said(m)).toBe(NOW[next]);
          const caret = m.field.selectionStart === m.field.selectionEnd;
          expect(brackets(m).length).toBe(next === 'pick' && caret ? 1 : 0);
          m.field.dispatchEvent(new (win(m.field).KeyboardEvent)('keyup', { key: 'F2' }));
          expect(uses(m)!.now).toBe(next);
        }
        const { now } = uses(m)!;
        expect(pressed(m, 'ArrowDown')).toBe(now);
      });
    }

    test('a new use from the typing changes the cue and says nothing', async () => {
      const m = await started(where, '=');
      expect(uses(m)!.now).toBe('pick');
      type(m.field, 'B2');
      expect(uses(m)!.now).toBe(where === 'cell' ? 'commit' : 'caret');
      type(m.field, '+');
      expect(uses(m)!.now).toBe('pick');
      expect(said(m)).not.toContain('Arrow keys');
    });

    test('the use that F2 said goes when it is not true any more', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'F2');
      expect(said(m)).toBe(NOW.caret);
      type(m.field, 'B2,');
      expect(said(m)).toBe('');
    });

    test('only the caret that can pick a cell has a bracket', async () => {
      const m = await started(where, '=SUM(');
      expect(brackets(m).length).toBe(1);
      const point = brackets(m)[0]!;
      expect(point.closest('[aria-hidden="true"]')).not.toBeNull();
      expect(point.previousSibling?.textContent).toBe('=SUM(');
      key(m.field, 'F2');
      expect(brackets(m).length).toBe(0);
      key(m.field, 'F2');
      expect(brackets(m).length).toBe(1);
      type(m.field, 'SU');
      expect(options(m).length).toBeGreaterThan(0);
      expect(brackets(m).length).toBe(0);
      m.editor.cancelEdit();
      expect(brackets(m).length).toBe(0);
    });

    test('an open list has no cue, and keeps its room', async () => {
      const m = await started(where, '=SU');
      expect(options(m).length).toBeGreaterThan(0);
      expect([full(m), cueOf(m).hasAttribute('data-open')]).toEqual(['', true]);
      key(m.field, 'Escape');
      expect(uses(m)!.now).toBe(where === 'cell' ? 'commit' : 'caret');
    });

    test('a value has no cue, no description, and F2 says nothing', async () => {
      const m = await started(where, '12');
      const before = said(m);
      key(m.field, 'F2');
      expect([full(m), cueOf(m).hasAttribute('data-open'), said(m)]).toEqual(['', false, before]);
      expect(m.input.hasAttribute('aria-description')).toBe(false);
    });

    test('the cue goes with the edit, and with the keyboard', async () => {
      const m = await started(where, '=SUM(');
      expect(m.input.getAttribute('aria-description')).toContain('F2');
      const other = m.doc.createElement('input');
      m.doc.body.append(other);
      other.focus();
      expect(brackets(m).length).toBe(0);
      expect(full(m)).toBe('');
      m.field.focus();
      expect(uses(m)!.now).toBe('pick');
      m.editor.cancelEdit();
      expect([full(m), cueOf(m).hasAttribute('data-open')]).toEqual(['', false]);
      expect(m.input.hasAttribute('aria-description')).toBe(false);
    });

    test('the cue takes no focus, and is no live region', async () => {
      const m = await started(where, '=SUM(');
      expect(cueOf(m).querySelector('button, a, [tabindex]')).toBeNull();
      expect(cueOf(m).closest('[aria-live], [role="status"]')).toBeNull();
      expect(cueOf(m).title).toBe(full(m));
    });

    test('a cell out of the window has a cue only while an arrow key acts at once', async () => {
      const m = await started(where, '=SUM(');
      m.field.setAttribute('data-offscreen', '');
      moved(m);
      expect(brackets(m).length).toBe(0);
      expect(full(m)).toBe('');
      m.field.removeAttribute('data-offscreen');
      key(m.field, 'ArrowLeft');
      m.field.setAttribute('data-offscreen', '');
      moved(m);
      expect(uses(m)!.now).toBe('pick');
    });

    test('an input method has no cue', async () => {
      const m = await started(where, '=SUM(');
      if (where === 'cell') m.input.dispatchEvent(new (win(m.input).Event)('compositionstart'));
      else m.editor.setEditText(m.bar.value, { composing: true });
      moved(m);
      expect(brackets(m).length).toBe(0);
      expect(full(m)).toBe('');
    });
  });

describe('the cue of a stored formula that the bar shows, with no open edit', () => {
  /** D2 with its formula in the bar, the keyboard there, and `text` selected. */
  async function shown(text: string, sheet: FixtureSheet = STORED): Promise<Open> {
    const mounted = await mount({ sheets: [sheet] });
    const m: Open = { ...mounted, field: mounted.bar };
    m.editor.selectReference('D2');
    flushEditor(m.editor);
    m.bar.focus();
    // Start at the equals sign. The default caret at the end can touch the last reference.
    m.bar.setSelectionRange(0, 0);
    withCue(m);
    select(m, text);
    return m;
  }
  const select = (m: Open, text: string): void => {
    const at = m.bar.value.indexOf(text);
    caretTo(m, at, at + text.length);
  };
  const state = (m: Open) => {
    const { editing, editText, revision, refusal } = m.editor.snapshot();
    const { value, selectionStart, selectionEnd } = m.bar;
    const text = [value, selectionStart, selectionEnd];
    return {
      editing,
      editText,
      revision,
      refusal,
      text,
      active: active(m),
      at: m.doc.activeElement,
    };
  };

  for (const ref of ['B2', 'C2'])
    for (const k of ['ArrowUp', 'ArrowLeft', 'ArrowRight', 'ArrowDown'])
      test(`${ref} selected: names what F2 and ${k} do, before and after F2`, async () => {
        const m = await shown(ref);
        const before = state(m);
        expect(before.editing).toBe(false);
        expect([uses(m), said(m).includes('Arrow keys')]).toEqual([
          { now: 'caret', next: 'pick' },
          false,
        ]);
        expect(pressed(m, k)).toBe('caret');
        // F2 changes the use, and nothing else: no edit, no other text, no other focus.
        key(m.bar, 'F2');
        expect([uses(m), said(m)]).toEqual([{ now: 'pick', next: 'caret' }, NOW.pick]);
        flushEditor(m.editor);
        moved(m);
        expect([uses(m)!.now, said(m)]).toEqual(['pick', NOW.pick]);
        expect(state(m)).toEqual(before);
        expect(key(m.bar, k).defaultPrevented).toBe(true);
        const next = ref === 'B2' ? ['B1', 'A2', 'C2', 'B3'] : ['C1', 'B2', 'D2', 'C3'];
        const to = next[['ArrowUp', 'ArrowLeft', 'ArrowRight', 'ArrowDown'].indexOf(k)]!;
        expect(m.editor.snapshot().editing).toBe(true);
        expect(m.bar.value).toBe('=B2*C2'.replace(ref, to));
        expect(said(m)).not.toContain('Arrow keys');
        m.editor.cancelEdit();
        expect(state(m).revision).toBe(before.revision);
      });

  test('F2 again gives the keys back to the text', async () => {
    const m = await shown('C2');
    const before = state(m);
    for (const now of ['pick', 'caret', 'pick', 'caret'] as const) {
      key(m.bar, 'F2');
      expect([uses(m)!.now, said(m)]).toEqual([now, NOW[now]]);
    }
    expect(pressed(m, 'ArrowUp')).toBe('caret');
    expect(state(m)).toEqual(before);
  });

  for (const place of [1, 2, 3])
    test(`F2 selects the stored reference under the caret at ${place} for one pick`, async () => {
      const m = await shown('*');
      caretTo(m, place);
      const before = state(m);
      expect(uses(m)).toEqual({ now: 'caret', next: 'pick' });
      expect(pressed(m, 'ArrowRight')).toBe('caret');
      expect(key(m.bar, 'F2').defaultPrevented).toBe(true);
      expect(state(m)).toEqual({ ...before, text: ['=B2*C2', 1, 3] });
      expect(uses(m)).toEqual({ now: 'pick', next: 'caret' });
      key(m.bar, 'F2', { repeat: true });
      expect(pressed(m, 'ArrowDown')).toBe('pick');
      expect(m.bar.value).toBe('=B3*C2');
      m.editor.cancelEdit();
      expect(state(m).revision).toBe(before.revision);
    });

  test('F2 lets a click replace a range without changing the rest of the stored formula', async () => {
    const m = await shown('SUM', {
      ...STORED,
      rows: STORED.rows.replace('B2*C2', 'SUM($B$2:B5)+C2'),
    });
    caretTo(m, 3);
    expect(key(m.bar, 'F2').defaultPrevented).toBe(false);
    expect(uses(m)).toBeNull();
    caretTo(m, 8);
    const before = state(m);
    expect(key(m.bar, 'F2').defaultPrevented).toBe(true);
    expect(state(m).text).toEqual(['=SUM($B$2:B5)+C2', 5, 12]);
    click(m, 'C5');
    expect(m.bar.value).toBe('=SUM($C$5)+C2');
    expect(active(m)).toEqual(before.active);
    expect(m.editor.snapshot().editing).toBe(true);
    m.editor.cancelEdit();
    expect(state(m).revision).toBe(before.revision);
  });

  test('F2 at a caret in a protected formula opens no edit and selects no text', async () => {
    const m = await shown('*', { ...STORED, beforeMerges: '<sheetProtection sheet="1"/>' });
    caretTo(m, 2);
    const before = state(m);
    expect(uses(m)).toBeNull();
    expect(key(m.bar, 'F2').defaultPrevented).toBe(false);
    expect(state(m)).toEqual(before);
  });

  test('moving the caret after F2 leaves the arrow keys with the text until a new F2', async () => {
    const m = await shown('*');
    caretTo(m, m.bar.value.length);
    expect(uses(m)).toEqual({ now: 'caret', next: 'pick' });
    key(m.bar, 'F2');
    expect(state(m).text).toEqual(['=B2*C2', 4, 6]);
    caretTo(m, 5);
    expect(pressed(m, 'ArrowLeft')).toBe('caret');
    key(m.bar, 'F2');
    expect(pressed(m, 'ArrowDown')).toBe('pick');
    expect(m.bar.value).toBe('=B2*C3');
  });

  test('a caret in a read-only bar takes no reference', async () => {
    const m = await shown('*');
    m.editor.setMode('view');
    m.bar.readOnly = true;
    caretTo(m, 2);
    const before = state(m);
    expect(uses(m)).toBeNull();
    expect(key(m.bar, 'F2').defaultPrevented).toBe(false);
    expect(state(m)).toEqual(before);
  });

  test('other text has no cue, and F2 does nothing there', async () => {
    for (const text of ['*', '2*C', '=B2*C2']) {
      const m = await shown(text);
      expect([full(m), cueOf(m).hasAttribute('data-open')]).toEqual(['', false]);
      expect(key(m.bar, 'F2').defaultPrevented).toBe(false);
      expect([full(m), pressed(m, 'ArrowUp')]).toEqual(['', 'caret']);
    }
  });

  test('the words go with the selected reference, and the room with the keyboard', async () => {
    const m = await shown('C2');
    key(m.bar, 'F2');
    caretTo(m, 2);
    expect([uses(m), said(m)]).toEqual([{ now: 'caret', next: 'pick' }, '']);
    caretTo(m, 0);
    expect([full(m), said(m), cueOf(m).hasAttribute('data-open')]).toEqual(['', '', true]);
    expect(pressed(m, 'ArrowUp')).toBe('caret');
    select(m, 'B2');
    expect(uses(m)).toEqual({ now: 'caret', next: 'pick' });
    m.bar.blur();
    expect([full(m), cueOf(m).hasAttribute('data-open')]).toEqual(['', false]);
  });

  test('the room does not open while the pointer selects the text', async () => {
    const m = await shown('*');
    // happy-dom has no pressed state.
    const real = m.bar.matches.bind(m.bar);
    let held = true;
    const matches = (selector: string) => (selector === ':active' ? held : real(selector));
    Object.defineProperty(m.bar, 'matches', { value: matches });
    select(m, 'C2');
    expect([full(m), cueOf(m).hasAttribute('data-open')]).toEqual(['', false]);
    held = false;
    moved(m);
    expect(uses(m)).toEqual({ now: 'caret', next: 'pick' });
  });

  test('a cell that opens no edit has no cue', async () => {
    const locked = { ...STORED, beforeMerges: '<sheetProtection sheet="1"/>' };
    const m = await shown('C2', locked);
    expect([full(m), m.editor.snapshot().refusal]).toEqual(['', null]);
    key(m.bar, 'F2');
    expect([full(m), said(m).includes('Arrow keys')]).toEqual(['', false]);
    key(m.bar, 'ArrowUp');
    expect(m.editor.snapshot().refusal?.code).toBe('locked');
    expect([m.bar.value, m.editor.snapshot().editing]).toEqual(['=B2*C2', false]);
  });

  test('the unopened cell editor gets no description', async () => {
    const m = await shown('C2');
    expect(m.input.hasAttribute('aria-description')).toBe(false);
  });
});

test('the short form has a line for the arrow keys and a line for F2', async () => {
  const m = await started('cell', '=SUM(');
  expect(brief(m)).toEqual(['Arrows: pick', 'F2: move in text']);
  key(m.field, 'F2');
  expect(brief(m)).toEqual(['Arrows: in text', 'F2: pick cells']);
  const done = await started('cell', '=SUM(B2)');
  expect(brief(done)).toEqual(['Arrows: finish', 'F2: move in text']);
});

for (const where of WHERE)
  describe(`the live region of a formula in the ${where}`, () => {
    test('an undo and a redo say the step, never the old reference', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      key(m.field, 'F4');
      expect(said(m)).toBe('$C$1');
      runToolbarCommand(m.editor, 'history.undo');
      expect([draft(m), said(m)]).toEqual(['=SUM(C1', 'Undone. C1']);
      runToolbarCommand(m.editor, 'history.undo');
      expect([draft(m), said(m)]).toEqual(['=SUM(', 'Undone']);
      runToolbarCommand(m.editor, 'history.redo');
      expect([draft(m), said(m)]).toEqual(['=SUM(C1', 'Redone. C1']);
      runToolbarCommand(m.editor, 'history.redo');
      expect([draft(m), said(m)]).toEqual(['=SUM($C$1', 'Redone. $C$1']);
    });

    test('a press says its reference, and a drag only the last one', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      press(m, 'B2');
      expect(said(m)).toBe('');
      drag(m, 'C3');
      drag(m, 'C4');
      expect(said(m)).toBe('');
      release(m, 'C4');
      expect([draft(m), said(m)]).toEqual(['=SUM(B2:C4', 'B2:C4']);
      click(m, 'B5');
      expect(said(m)).toBe('B5');
    });

    test('a canceled drag leaves no reference', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      press(m, 'B2');
      drag(m, 'C4');
      key(m.field, 'Escape');
      release(m, 'C4');
      expect([draft(m), said(m)]).toEqual(['=SUM(C1', '']);
    });

    test('F4 on a typed reference says it with its markers', async () => {
      const m = await started(where, '=B2');
      key(m.field, 'F4');
      expect(said(m)).toBe('$B$2');
      key(m.field, 'F4');
      expect(said(m)).toBe('B$2');
    });

    test('typing and a completed name drop the last reference', async () => {
      const m = await started(where, '=');
      key(m.field, 'ArrowLeft');
      expect(said(m)).toBe('C1');
      type(m.field, '+SU');
      expect(said(m)).toBe('');
      key(m.field, 'Tab');
      expect(draft(m)).toContain('SUM');
      expect(said(m)).toBe('');
    });

    test('a canceled edit says the cell, not the reference', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      m.editor.cancelEdit();
      flushEditor(m.editor);
      expect(said(m)).not.toBe('C1');
      expect(active(m)).toEqual({ row: 0, col: 3 });
    });

    test('a commit that keeps the cell says its new words', async () => {
      const m = await started(where, '=');
      key(m.field, 'ArrowLeft');
      expect(m.editor.commitEdit().ok).toBe(true);
      flushEditor(m.editor);
      expect(said(m)).toContain('D1');
    });

    test('a refused commit keeps its reason until the next pick', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      m.editor.commitEdit('down');
      const reason = said(m);
      expect(reason).toContain('parenthesis');
      moved(m);
      flushEditor(m.editor);
      expect(said(m)).toBe(reason);
      key(m.field, 'ArrowDown');
      expect(said(m)).toBe('C2');
    });

    test('a key that changes nothing says nothing again', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowUp');
      const region = m.host.querySelector('[aria-live="polite"]')!;
      const before = region.textContent;
      key(m.field, 'ArrowUp');
      moved(m);
      flushEditor(m.editor);
      expect(region.textContent).toBe(before);
    });

    test('a new catalog changes the cue, and reads no old words', async () => {
      const m = await started(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      relabelEditor(m.editor);
      expect([said(m), uses(m)!.now]).toEqual(['', 'pick']);
    });
  });
