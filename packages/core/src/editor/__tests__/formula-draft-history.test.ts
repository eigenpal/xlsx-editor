// The undo steps of an open formula edit (`formula-draft-history.ts`) in a happy-dom window: one
// press or one whole drag on the grid is one step, in the cell editor and in a formula bar field.
// Each F4 and each completed name is one step too.
//
// happy-dom has no undo list. These tests run with a model of the one that a browser has: one list
// for the whole page, with an entry for each run of typed text and for each `insertText` command.
// The model joins a command to the typing before it on request, as some browsers do. The standard
// does not say how an editor undoes a draft that is not yet `x:f` (`CT_CellFormula`, ECMA-376
// Part 1, 18.3.1.40), so these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { MAX_PICK_STEPS } from '../formula-draft-history.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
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
  open as openDraft,
  options,
  press,
  release,
  revision,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Field = HTMLTextAreaElement;
interface State {
  readonly text: string;
  readonly start: number;
  readonly end: number;
}
interface Entry {
  readonly field: Field;
  readonly from: State;
  to: State;
}

const stateOf = (f: Field): State => ({
  text: f.value,
  start: f.selectionStart,
  end: f.selectionEnd,
});
const say = (f: Field, inputType: string) =>
  f.dispatchEvent(new (win(f).InputEvent)('input', { bubbles: true, inputType }));

/** The undo list of the page `doc`, behind its `execCommand`. */
function undoList(doc: Document, joins = false) {
  const done: Entry[] = [];
  const undone: Entry[] = [];
  const enter = (field: Field, text: string, join = false) => {
    const from = stateOf(field);
    insert(field, text);
    const top = done.at(-1);
    undone.length = 0;
    if (join && top?.field === field && top.to.text === from.text && top.to.end === from.start)
      top.to = stateOf(field);
    else done.push({ field, from, to: stateOf(field) });
    say(field, 'insertText');
  };
  const step = (kind: 'undo' | 'redo'): boolean => {
    const entry = (kind === 'undo' ? done : undone).pop();
    if (!entry) return false;
    (kind === 'undo' ? undone : done).push(entry);
    const { field } = entry;
    const { text, start, end } = kind === 'undo' ? entry.from : entry.to;
    field.focus();
    field.value = text;
    field.setSelectionRange(start, end);
    say(field, kind === 'undo' ? 'historyUndo' : 'historyRedo');
    return true;
  };
  (doc as { execCommand: unknown }).execCommand = (command: string, _ui: boolean, text: string) => {
    if (command === 'undo' || command === 'redo') return step(command);
    if (command !== 'insertText') return false;
    enter(doc.activeElement as Field, text, joins);
    return true;
  };
  return { done, enter, step };
}

/** An open formula in D1 whose typed text is one entry of the undo list. */
async function open(where: 'cell' | 'bar', text: string, joins = false) {
  const m = await openDraft(where, '');
  const list = undoList(m.doc, joins);
  list.enter(m.field, text);
  /** Press a history key. The browser acts on it when the editor does not take it. */
  const press = (kind: 'undo' | 'redo', k: string, init: KeyboardEventInit, field = m.field) => {
    const taken = key(field, k, init).defaultPrevented;
    if (!taken) list.step(kind);
    return taken;
  };
  return {
    ...m,
    list,
    undo: (field?: Field) => press('undo', 'z', { ctrlKey: true }, field),
    redo: (field?: Field) => press('redo', 'y', { ctrlKey: true }, field),
    redoShift: () => press('redo', 'Z', { metaKey: true, shiftKey: true }),
    /** The text of the edit, which each field shows, with the selected range. */
    now: () => {
      expect([m.input.value, m.bar.value]).toEqual(Array(2).fill(draft(m)));
      return [draft(m), ...caret(m.field)];
    },
  };
}

/** Drag from the first of `cells` over the others, and let go at the last. */
function sweep(m: Mounted, ...cells: string[]): void {
  press(m, cells[0]!);
  for (const cell of cells.slice(1)) drag(m, cell);
  release(m, cells.at(-1)!);
}

for (const where of ['cell', 'bar'] as const)
  describe(`a formula in the ${where}`, () => {
    test('undo takes a whole drag back, and redo writes its last range', async () => {
      const m = await open(where, '=SUM(');
      const before = revision(m);
      sweep(m, 'B1', 'B2', 'C3', 'B4');
      expect([m.now(), m.list.done.length]).toEqual([['=SUM(B1:B4', 10, 10], 2]);
      expect(m.undo()).toBe(true);
      expect(m.now()).toEqual(['=SUM(', 5, 5]);
      expect(m.redo()).toBe(true);
      expect(m.now()).toEqual(['=SUM(B1:B4', 10, 10]);
      m.undo();
      // The typing before the drag stays with the browser.
      expect(m.undo()).toBe(false);
      expect(m.now()).toEqual(['', 0, 0]);
      expect([m.undo(), m.now()[0]]).toEqual([true, '']);
      expect(m.redo()).toBe(false);
      expect(m.now()[0]).toBe('=SUM(');
      expect(m.redoShift()).toBe(true);
      expect(m.now()[0]).toBe('=SUM(B1:B4');
      expect([active(m), revision(m), m.doc.activeElement]).toEqual([D1, before, m.field]);
    });

    test('a press keeps a partial reference selected until the whole range is ready', async () => {
      const m = await open(where, '=SUM(B1:B3)');
      m.field.setSelectionRange(5, 9);
      sweep(m, 'C5');
      expect(m.now()).toEqual(['=SUM(B1:B3)', 5, 9]);
      expect(m.editor.snapshot().refusal?.code).toBe('formula-reference');
      m.field.setSelectionRange(5, 10);
      sweep(m, 'C5');
      expect(m.now()[0]).toBe('=SUM(C5)');
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B3)', 5, 10]);
    });

    test('dragging one selected end follows the pointer and leaves the other end intact', async () => {
      const m = await open(where, '=SUM($B1:B$6)');
      m.field.setSelectionRange(5, 8);
      sweep(m, 'C2', 'B3', 'A4');
      expect(m.now()[0]).toBe('=SUM($A4:B$6)');
      m.undo();
      expect(m.now()).toEqual(['=SUM($B1:B$6)', 5, 8]);
      m.redo();
      expect(m.now()[0]).toBe('=SUM($A4:B$6)');
      m.field.setSelectionRange(9, 12);
      sweep(m, 'B6', 'B5', 'B2');
      expect(m.now()[0]).toBe('=SUM($A4:B$2)');
      m.undo();
      expect(m.now()).toEqual(['=SUM($A4:B$6)', 9, 12]);
    });

    test('a drag after the range operator uses the last cell without adding a second colon', async () => {
      const m = await open(where, '=SUM(B1:');
      sweep(m, 'B3', 'B4', 'B6');
      expect(m.now()[0]).toBe('=SUM(B1:B6');
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:', 8, 8]);
    });

    test('undo selects the replaced reference again, and the next press replaces it', async () => {
      const m = await open(where, '=SUM(B1:B4)');
      m.field.setSelectionRange(8, 10);
      click(m, 'B6');
      expect(m.now()[0]).toBe('=SUM(B1:B6)');
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B4)', 8, 10]);
      click(m, 'B5');
      expect([m.now()[0], m.editor.snapshot().editing]).toEqual(['=SUM(B1:B5)', true]);
      m.undo();
      m.field.setSelectionRange(5, 10);
      sweep(m, 'C1', 'C2', 'C5');
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B4)', 5, 10]);
      sweep(m, 'C1', 'C3');
      expect(m.now()[0]).toBe('=SUM(C1:C3)');
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=SUM(C1:C3)');
    });

    test('typing before, between, and after the steps undoes and redoes in order', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      m.list.enter(m.field, '+');
      sweep(m, 'C1', 'C2', 'C3');
      m.list.enter(m.field, '*2');
      const texts = ['=', '=B1', '=B1+', '=B1+C1:C3', '=B1+C1:C3*2'];
      for (const text of texts.slice(0, -1).reverse()) {
        m.undo();
        expect(m.now()[0]).toBe(text);
      }
      for (const text of texts.slice(1)) {
        m.redo();
        expect(m.now()[0]).toBe(text);
      }
      expect([m.undo(), m.undo()]).toEqual([false, true]);
      expect(m.now()[0]).toBe('=B1+');
    });

    test('a text that is typed and deleted again keeps its own steps', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      m.list.enter(m.field, '+');
      m.field.setSelectionRange(3, 4);
      m.list.enter(m.field, '');
      const texts = [m.undo(), m.now()[0], m.undo(), m.now()[0], m.undo(), m.now()[0]];
      expect(texts).toEqual([false, '=B1+', false, '=B1', true, '=']);
    });

    test('a press after a press is a step, and undo makes the first one live again', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      click(m, 'C2');
      m.undo();
      expect(m.now()).toEqual(['=B1', 3, 3]);
      click(m, 'C3');
      expect(m.now()[0]).toBe('=C3');
      m.undo();
      m.undo();
      expect(m.now()[0]).toBe('=');
    });

    test('a later edit ends the redo', async () => {
      const m = await open(where, '=SUM(');
      sweep(m, 'B1', 'B3');
      m.undo();
      m.list.enter(m.field, '1');
      m.redo();
      expect(m.now()[0]).toBe('=SUM(1');
      m.undo();
      click(m, 'C1');
      m.redo();
      expect(m.now()[0]).toBe('=SUM(C1');
      m.undo();
      expect(m.now()[0]).toBe('=SUM(');
    });

    for (const [name, end] of [
      ['Escape', (m: Mounted, f: Field) => key(f, 'Escape')],
      ['the undo key', (m: Mounted, f: Field) => key(f, 'z', { ctrlKey: true })],
      ['a lost button', (m: Mounted) => drag(m, 'C5', { buttons: 0 })],
    ] as const)
      test(`a drag that ends with ${name} has no step`, async () => {
        const m = await open(where, '=SUM(,1)');
        m.field.setSelectionRange(5, 5);
        click(m, 'C1');
        m.undo();
        press(m, 'B1');
        drag(m, 'B3');
        drag(m, 'C4');
        end(m, m.field);
        expect(m.now()).toEqual(['=SUM(,1)', 5, 5]);
        // The step before the drag can still come back, and the canceled one cannot.
        m.redo();
        expect(m.now()[0]).toBe('=SUM(C1,1)');
        m.redo();
        expect(m.now()[0]).toBe('=SUM(C1,1)');
        m.undo();
        expect(m.now()).toEqual(['=SUM(,1)', 5, 5]);
        m.undo();
        expect(m.now()[0]).toBe('');
      });

    test('a canceled drag alone leaves nothing to redo', async () => {
      const m = await open(where, '=SUM(');
      press(m, 'B1');
      drag(m, 'B3');
      key(m.field, 'Escape');
      expect([m.redo(), m.now()[0]]).toEqual([true, '=SUM(']);
    });

    test('a drag back to the text of its press is no step', async () => {
      const m = await open(where, '=SUM(B1)');
      m.field.setSelectionRange(5, 7);
      sweep(m, 'B1', 'B3', 'B1');
      expect(m.now()[0]).toBe('=SUM(B1)');
      expect([m.undo(), m.now()[0]]).toEqual([false, '']);
    });

    test('text typed during a drag comes after its step', async () => {
      const m = await open(where, '=SUM(');
      press(m, 'B1');
      drag(m, 'B3');
      m.list.enter(m.field, ',');
      drag(m, 'C5');
      release(m, 'C5');
      expect(m.now()[0]).toBe('=SUM(B1:B3,');
      expect([m.undo(), m.now()[0]]).toEqual([false, '=SUM(B1:B3']);
      expect([m.undo(), m.now()[0]]).toEqual([true, '=SUM(']);
    });

    test('a step that the browser joins to the typing before it stays one step', async () => {
      const m = await open(where, '=SUM(', true);
      sweep(m, 'B1', 'B2', 'B3');
      m.undo();
      expect(m.now()).toEqual(['=SUM(', 5, 5]);
      m.redo();
      expect(m.now()[0]).toBe('=SUM(B1:B3');
      m.undo();
      click(m, 'C1');
      expect(m.now()[0]).toBe('=SUM(C1');
      m.undo();
      m.undo();
      expect(m.now()[0]).toBe('');
    });

    test('an undo from the menu of the browser selects the reference again', async () => {
      const m = await open(where, '=SUM(B1:B4)');
      m.field.setSelectionRange(8, 10);
      sweep(m, 'B5', 'B6');
      m.list.step('undo');
      expect(m.now()).toEqual(['=SUM(B1:B4)', 8, 10]);
      m.list.step('redo');
      const picked = m.now();
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B4)', 8, 10]);
      m.redo();
      expect(m.now()).toEqual(picked);
    });

    test('text typed in another field of the page never changes', async () => {
      const m = await open(where, '=SUM(');
      sweep(m, 'B1', 'B3');
      const other = m.doc.createElement('textarea');
      m.doc.body.append(other);
      other.focus();
      m.list.enter(other, 'B9');
      m.field.focus();
      expect([m.redo(), m.undo(), m.now()[0]]).toEqual([true, true, '=SUM(']);
      expect(m.undo()).toBe(true);
      expect([m.redo(), m.now()[0]]).toEqual([true, '=SUM(B1:B3']);
      // New typing has its own steps, down to the other field.
      m.list.enter(m.field, ')');
      expect([m.undo(), m.now()[0]]).toEqual([false, '=SUM(B1:B3']);
      expect([m.undo(), m.undo(), other.value]).toEqual([true, true, 'B9']);
      expect(m.doc.activeElement).toBe(m.field);
    });

    test('the keyboard in the other field of the edit undoes nothing of this one', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B1');
      const other = where === 'cell' ? m.bar : m.input;
      other.focus();
      expect([m.undo(other), m.redo(other)]).toEqual([true, true]);
      expect([draft(m), m.doc.activeElement === other]).toEqual(['=SUM(B1', true]);
      m.field.focus();
      expect([m.undo(), m.now()[0]]).toEqual([true, '=SUM(']);
    });

    test('a history key of an input method stays with it', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B1');
      const init = { ctrlKey: true, isComposing: true };
      expect(key(m.field, 'z', init).defaultPrevented).toBe(false);
      expect(m.now()[0]).toBe('=SUM(B1');
    });

    test('without the commands of the browser, the steps set the text', async () => {
      const m = await openDraft(where, '=SUM(,1)', { typing: false });
      const undo = () => key(m.field, 'z', { ctrlKey: true }).defaultPrevented;
      const redo = () => key(m.field, 'y', { ctrlKey: true }).defaultPrevented;
      m.field.setSelectionRange(5, 5);
      sweep(m, 'B1', 'B2', 'B3');
      expect([undo(), draft(m), ...caret(m.field)]).toEqual([true, '=SUM(,1)', 5, 5]);
      expect([undo(), draft(m)]).toEqual([true, '=SUM(,1)']);
      expect([redo(), draft(m)]).toEqual([true, '=SUM(B1:B3,1)']);
      expect([redo(), undo(), draft(m)]).toEqual([true, true, '=SUM(,1)']);
      type(m.field, '2');
      expect(undo()).toBe(false);
    });
  });

const F4 = (m: Mounted & { field: Field }) => key(m.field, 'F4').defaultPrevented;

for (const where of ['cell', 'bar'] as const)
  for (const joins of [false, true])
    describe(`F4 and the list in the ${where}${joins ? ', with joined entries' : ''}`, () => {
      test('text typed after the undo of F4 goes after the picked reference', async () => {
        const m = await open(where, '=', joins);
        click(m, 'B1');
        expect([F4(m), m.now()]).toEqual([true, ['=$B$1', 5, 5]]);
        expect([m.undo(), m.now()]).toEqual([true, ['=B1', 3, 3]]);
        m.list.enter(m.field, '+C1');
        expect(m.now()[0]).toBe('=B1+C1');
        if (where === 'cell') key(m.field, 'Enter');
        else expect(m.editor.commitEdit('down').ok).toBe(true);
        expect(m.editor.snapshot().editing).toBe(false);
        expect(content(m, 'D1')).toBe('=B1+C1');
      });

      for (const times of [2, 4])
        test(`${times} presses of F4 are ${times} steps, each with its caret`, async () => {
          const m = await open(where, '=', joins);
          click(m, 'B1');
          const texts = ['=B1', '=$B$1', '=B$1', '=$B1', '=B1'].slice(0, times + 1);
          for (const text of texts.slice(1)) expect([F4(m), m.now()[0]]).toEqual([true, text]);
          const at = (text: string) => [true, [text, text.length, text.length]];
          for (let round = 0; round < 2; round += 1) {
            for (const text of texts.slice(0, -1).reverse())
              expect([m.undo(), m.now()]).toEqual(at(text) as never);
            for (const text of texts.slice(1))
              expect([m.redo(), m.now()]).toEqual(at(text) as never);
          }
          m.undo();
          m.list.enter(m.field, '+C1');
          expect(m.now()[0]).toBe(`${texts.at(-2)}+C1`);
          // The new text ends the redo.
          m.redo();
          expect(m.now()[0]).toBe(`${texts.at(-2)}+C1`);
        });

      test('a click after the undo or the redo of F4 replaces the reference', async () => {
        const m = await open(where, '=', joins);
        click(m, 'B1');
        F4(m);
        F4(m);
        m.undo();
        m.undo();
        click(m, 'C2');
        expect([m.now(), m.editor.snapshot().editing]).toEqual([['=C2', 3, 3], true]);
        m.undo();
        expect(m.now()).toEqual(['=B1', 3, 3]);
        F4(m);
        m.undo();
        m.redo();
        expect(m.now()).toEqual(['=$B$1', 5, 5]);
        click(m, 'C3');
        expect([m.now()[0], m.editor.snapshot().editing]).toEqual(['=$C$3', true]);
        m.undo();
        expect(m.now()).toEqual(['=$B$1', 5, 5]);
        m.undo();
        m.undo();
        expect(m.now()).toEqual(['=', 1, 1]);
      });

      test('undo of a completed name leaves the typed part with no selection', async () => {
        for (const k of ['Tab', 'Enter']) {
          const m = await open(where, '=su', joins);
          expect(options(m).length).toBeGreaterThan(0);
          expect([key(m.field, k).defaultPrevented, m.now()]).toEqual([true, ['=SUM(', 5, 5]]);
          expect([m.undo(), m.now()]).toEqual([true, ['=su', 3, 3]]);
          expect([m.redo(), m.now()]).toEqual([true, ['=SUM(', 5, 5]]);
          m.undo();
          m.list.enter(m.field, 'm(');
          expect(m.now()[0]).toBe('=sum(');
          click(m, 'B1');
          expect(m.now()[0]).toBe('=sum(B1');
        }
      });
    });

for (const where of ['cell', 'bar'] as const)
  describe(`the steps of F4 and the list in the ${where}`, () => {
    test('undo of F4 selects what the user selected, and leaves the rest', async () => {
      const m = await open(where, '=SUM(B1:B4,C1)');
      m.field.setSelectionRange(5, 10);
      F4(m);
      expect(m.now()).toEqual(['=SUM($B$1:$B$4,C1)', 14, 14]);
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B4,C1)', 5, 10]);
      // A caret in the middle of a reference comes back too.
      m.field.setSelectionRange(12, 12);
      F4(m);
      expect(m.now()[0]).toBe('=SUM(B1:B4,$C$1)');
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B4,C1)', 12, 12]);
    });

    test('typing between the steps stays with the browser', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      F4(m);
      m.list.enter(m.field, '+');
      click(m, 'C1');
      F4(m);
      m.list.enter(m.field, '*2');
      const texts = ['=', '=B1', '=$B$1', '=$B$1+', '=$B$1+C1', '=$B$1+$C$1', '=$B$1+$C$1*2'];
      const taken = [false, true, true, false, true, true];
      const back = texts.slice(0, -1).map(() => [m.undo(), m.now()[0]]);
      expect(back).toEqual(taken.map((own, i) => [own, texts.at(-2 - i)!]));
      const again = texts.slice(1).map(() => [m.redo(), m.now()[0]]);
      expect(again).toEqual([...taken].reverse().map((own, i) => [own, texts[i + 1]!]));
    });

    test('the reference is live again when the browser undoes the typing after it', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      m.list.enter(m.field, '+');
      click(m, 'C1');
      m.undo();
      expect([m.undo(), m.now()]).toEqual([false, ['=B1', 3, 3]]);
      click(m, 'C4');
      expect([m.now()[0], m.editor.snapshot().editing]).toEqual(['=C4', true]);
    });

    test('an undo from the menu of the browser puts the caret back', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      F4(m);
      m.list.step('undo');
      expect(m.now()).toEqual(['=B1', 3, 3]);
      m.list.step('redo');
      expect(m.now()).toEqual(['=$B$1', 5, 5]);
      m.list.step('undo');
      click(m, 'C2');
      expect(m.now()[0]).toBe('=C2');
    });

    test('F4 during a drag is a step after the drag', async () => {
      const m = await open(where, '=SUM(');
      press(m, 'B1');
      drag(m, 'B3');
      F4(m);
      release(m, 'B3');
      expect(m.now()[0]).toBe('=SUM($B$1:$B$3');
      m.undo();
      expect(m.now()).toEqual(['=SUM(B1:B3', 10, 10]);
      m.undo();
      expect(m.now()).toEqual(['=SUM(', 5, 5]);
    });

    test('F4 without the commands of the browser has the same steps', async () => {
      const m = await openDraft(where, '=', { typing: false });
      const undo = () => key(m.field, 'z', { ctrlKey: true }).defaultPrevented;
      const redo = () => key(m.field, 'y', { ctrlKey: true }).defaultPrevented;
      click(m, 'B1');
      F4(m);
      F4(m);
      expect([undo(), draft(m), ...caret(m.field)]).toEqual([true, '=$B$1', 5, 5]);
      expect([undo(), draft(m), ...caret(m.field)]).toEqual([true, '=B1', 3, 3]);
      expect([redo(), draft(m), ...caret(m.field)]).toEqual([true, '=$B$1', 5, 5]);
      undo();
      type(m.field, '+C1');
      expect(draft(m)).toBe('=B1+C1');
    });

    test('an input method keeps F4 and the history keys, and its text has its own step', async () => {
      const m = await open(where, '=');
      click(m, 'B1');
      F4(m);
      for (const [k, init] of [
        ['F4', { isComposing: true }],
        ['z', { ctrlKey: true, isComposing: true }],
      ] as const)
        expect(key(m.field, k, init).defaultPrevented).toBe(false);
      expect(m.now()[0]).toBe('=$B$1');
      m.list.enter(m.field, '&"日本😀"');
      expect([m.undo(), m.now()]).toEqual([false, ['=$B$1', 5, 5]]);
      m.redo();
      expect(m.now()[0]).toBe('=$B$1&"日本😀"');
      m.undo();
      expect([m.undo(), m.now()]).toEqual([true, ['=B1', 3, 3]]);
    });

    test('undo of a name completed inside a formula keeps the text around it', async () => {
      const m = await open(where, '=1++C1');
      m.field.setSelectionRange(3, 3);
      m.list.enter(m.field, 'su');
      key(m.field, 'Tab');
      expect(m.now()).toEqual(['=1+SUM(+C1', 7, 7]);
      expect([m.undo(), m.now()]).toEqual([true, ['=1+su+C1', 5, 5]]);
      expect([m.undo(), m.now()[0]]).toEqual([false, '=1++C1']);
    });
  });

for (const where of ['cell', 'bar'] as const)
  test(`a sum of two picked cells keeps both after F4 and its undo in the ${where}`, async () => {
    const rows = Array.from({ length: 16 }, (_, i) =>
      row(
        i + 1,
        [...'DEFG'].map((col) => c(`${col}${i + 1}`, i + 1))
      )
    ).join('');
    const mounted = await mount({ sheets: [{ name: 'Pay', headings: true, rows }] });
    const field = where === 'cell' ? mounted.input : mounted.bar;
    const m = { ...mounted, field };
    m.editor.select({ row: 14, col: 6 });
    flushEditor(m.editor);
    const list = undoList(m.doc);
    if (where === 'cell') m.editor.beginEdit('', 'enter');
    else {
      field.focus();
      field.setSelectionRange(0, field.value.length);
    }
    list.enter(field, '=');
    click(m, 'D15');
    F4(m);
    expect(key(field, 'z', { ctrlKey: true }).defaultPrevented).toBe(true);
    expect([draft(m), ...caret(field)]).toEqual(['=D15', 4, 4]);
    list.enter(field, '+E15');
    if (where === 'cell') key(field, 'Enter');
    else expect(m.editor.commitEdit('down').ok).toBe(true);
    expect(content(m, 'G15')).toBe('=D15+E15');
  });

test('F4 on a stored formula in the bar goes back to it, and stays in the edit', async () => {
  const m = await mount();
  m.editor.enterValue('=B1*2', D1);
  m.editor.select(D1);
  flushEditor(m.editor);
  undoList(m.doc);
  m.bar.focus();
  m.bar.setSelectionRange(3, 3);
  key(m.bar, 'F4');
  expect([draft(m), ...caret(m.bar)]).toEqual(['=$B$1*2', 5, 5]);
  const undo = () => key(m.bar, 'z', { ctrlKey: true }).defaultPrevented;
  expect([undo(), draft(m), ...caret(m.bar)]).toEqual([true, '=B1*2', 3, 3]);
  expect([undo(), draft(m)]).toEqual([true, '=B1*2']);
  key(m.bar, 'y', { ctrlKey: true });
  expect(draft(m)).toBe('=$B$1*2');
});

test('an edit has no step of the cell before it', async () => {
  const m = await open('cell', '=');
  click(m, 'B1');
  m.undo();
  m.redo();
  expect(m.editor.commitEdit().ok).toBe(true);
  m.editor.select({ row: 1, col: 3 });
  flushEditor(m.editor);
  m.editor.beginEdit('=', 'enter');
  expect([m.undo(), m.redo(), draft(m)]).toEqual([true, true, '=']);
  // The same text as at a step of the edit before.
  click(m, 'B1');
  m.undo();
  m.editor.cancelEdit();
  m.editor.beginEdit('=', 'enter');
  expect([m.redo(), draft(m)]).toEqual([true, '=']);
  m.editor.cancelEdit();
  expect([content(m, 'D1'), content(m, 'D2')]).toEqual(['=B1', '']);
});

test('a formula bar field keeps the stored formula as its first text', async () => {
  const m = await mount();
  m.editor.enterValue('=SUM(B1:B2)', D1);
  m.editor.select(D1);
  flushEditor(m.editor);
  const list = undoList(m.doc);
  const before = revision(m);
  m.bar.focus();
  m.bar.setSelectionRange(5, 10);
  sweep(m, 'C1', 'C2', 'C3');
  expect(draft(m)).toBe('=SUM(C1:C3)');
  const undo = () => key(m.bar, 'z', { ctrlKey: true }).defaultPrevented;
  expect([undo(), draft(m), ...caret(m.bar)]).toEqual([true, '=SUM(B1:B2)', 5, 10]);
  expect([undo(), draft(m), list.done.length]).toEqual([true, '=SUM(B1:B2)', 0]);
  expect(revision(m)).toBe(before);
  sweep(m, 'B1', 'B4');
  expect(draft(m)).toBe('=SUM(B1:B4)');
});

test('the steps are bounded, and the browser still undoes the older ones', async () => {
  const m = await open('cell', '=');
  for (let i = 0; i < MAX_PICK_STEPS + 2; i += 1) click(m, i % 2 ? 'B1' : 'C1');
  let taken = 0;
  while (m.undo()) taken += 1;
  expect([taken, m.now()[0]]).toEqual([MAX_PICK_STEPS, '=C1']);
  m.undo();
  expect(m.now()[0]).toBe('=');
});

test('two editors of one page keep their steps apart', async () => {
  const a = await open('bar', '=SUM(');
  click(a, 'B1');
  const b = await mount({ doc: a.doc, typing: false });
  b.editor.select(D1);
  flushEditor(b.editor);
  b.editor.beginEdit('=', 'enter');
  click(b, 'C2');
  expect(draft(b)).toBe('=C2');
  a.bar.focus();
  expect([a.undo(), draft(a), draft(b)]).toEqual([true, '=SUM(', '=C2']);
  b.input.focus();
  expect([a.undo(b.input), draft(a), draft(b)]).toEqual([true, '=SUM(', '=']);
});

describe('the undo key at the text that a formula opened with', () => {
  const undoKey = (field: HTMLTextAreaElement) => key(field, 'z', { ctrlKey: true });
  /** The browser's own undo of the field, back to `text`. */
  const undone = (field: HTMLTextAreaElement, text: string) => {
    field.value = text;
    field.setSelectionRange(text.length, text.length);
    const init = { bubbles: true, inputType: 'historyUndo' };
    field.dispatchEvent(new (win(field).InputEvent)('input', init));
  };

  test('the cell editor keeps the keyboard, the edit, and the store history', async () => {
    const m = await mount();
    m.editor.select(D1);
    flushEditor(m.editor);
    m.editor.beginEdit('=', 'enter');
    const before = revision(m);
    expect(undoKey(m.input).defaultPrevented).toBe(true);
    click(m, 'B2');
    // The pick is a step of the edit, not of the store.
    expect([undoKey(m.input).defaultPrevented, draft(m)]).toEqual([true, '=']);
    expect(undoKey(m.input).defaultPrevented).toBe(true);
    expect([draft(m), revision(m), m.doc.activeElement === m.input]).toEqual(['=', before, true]);
    type(m.input, 'B');
    expect(undoKey(m.input).defaultPrevented).toBe(false);
    key(m.input, 'Escape');
    expect(m.editor.snapshot().editing).toBe(false);
  });

  test('a formula bar field stops at the stored content', async () => {
    const m = await openDraft('bar', '=1+');
    expect(undoKey(m.bar).defaultPrevented).toBe(false);
    undone(m.bar, '');
    expect([undoKey(m.bar).defaultPrevented, draft(m)]).toEqual([true, '']);
  });

  test('a field that the keyboard comes to in an open edit undoes its own steps', async () => {
    const m = await openDraft('bar', '=1+');
    m.input.focus();
    m.bar.focus();
    expect(undoKey(m.bar).defaultPrevented).toBe(false);
  });
});
