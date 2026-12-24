// Formula steps in the toolbar use the same open edit as the keys.
import { afterEach, describe, expect, test } from 'bun:test';
import { MAX_PICK_STEPS } from '../formula-draft-history.ts';
import { runToolbarCommand, toolbarCommandState } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  caret,
  click,
  content,
  destroyEditors,
  draft,
  drag,
  D1,
  insert,
  key,
  mount,
  type Mounted,
  open,
  press,
  release,
  revision,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

for (const where of ['cell', 'bar'] as const) {
  describe(`formula toolbar history in the ${where}`, () => {
    for (const typing of [true, false]) {
      test(`one undo for a range, then redo and finish (insert command: ${typing})`, async () => {
        const m = await open(where, '=SUMIF(B2:B4,"Paid",', { typing });
        const before = revision(m);
        const saved = draft(m);
        press(m, 'C2');
        drag(m, 'C3');
        drag(m, 'C4');
        release(m, 'C4');
        expect(draft(m)).toBe(saved + 'C2:C4');
        expect(toolbarCommandState(m.editor.snapshot(), 'history.undo').enabled).toBe(true);
        expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
        expect(draft(m)).toBe(saved);
        expect(m.doc.activeElement).toBe(m.field);
        expect(revision(m)).toBe(before);
        expect(toolbarCommandState(m.editor.snapshot(), 'history.redo').enabled).toBe(true);
        // Another undo must not cancel the draft or undo a saved workbook change.
        expect(toolbarCommandState(m.editor.snapshot(), 'history.undo').enabled).toBe(false);
        expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(false);
        expect(draft(m)).toBe(saved);
        expect(revision(m)).toBe(before);
        expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
        expect(draft(m)).toBe(saved + 'C2:C4');
        expect(toolbarCommandState(m.editor.snapshot(), 'history.redo').enabled).toBe(false);
        expect(revision(m)).toBe(before);
        type(m.field, ')');
        expect(m.editor.commitEdit().ok).toBe(true);
        expect(content(m, 'D1')).toBe(saved + 'C2:C4)');
      });
    }

    test('text after a click has its own step even between two picks', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B2');
      type(m.field, ',');
      click(m, 'C3');
      type(m.field, ')+4');
      const before = revision(m);
      const steps = ['=SUM(B2,C3', '=SUM(B2', '=SUM('];
      for (const next of [steps[0], '=SUM(B2,', steps[1], steps[2]]) {
        expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
        expect(draft(m)).toBe(next);
      }
      for (const next of [steps[1], '=SUM(B2,', steps[0], '=SUM(B2,C3)+4']) {
        expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
        expect(draft(m)).toBe(next);
      }
      expect(revision(m)).toBe(before);
      expect(m.doc.activeElement).toBe(m.field);
    });

    test('keyboard undo enables toolbar redo and typing after undo removes the step', async () => {
      const m = await open(where, '=B2*');
      click(m, 'C3');
      key(m.field, 'F4');
      key(m.field, 'z', { ctrlKey: true });
      expect(draft(m)).toBe('=B2*C3');
      expect(toolbarCommandState(m.editor.snapshot(), 'history.redo').enabled).toBe(true);
      expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
      expect(draft(m)).toBe('=B2*$C$3');
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      expect(caret(m.field)).toEqual([6, 6]);
      type(m.field, '+B4');
      expect(draft(m)).toBe('=B2*C3+B4');
      expect(toolbarCommandState(m.editor.snapshot(), 'history.redo').enabled).toBe(false);
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      expect(m.editor.snapshot().editing).toBe(false);
      expect(m.editor.snapshot().canRedo).toBe(true);
    });
  });
}

type Field = HTMLTextAreaElement;
interface Entry {
  readonly field: Field;
  readonly from: readonly [text: string, start: number, end: number];
  readonly to: readonly [text: string, start: number, end: number];
}

/**
 * An open formula over a model of the undo list of a browser: one list for the page, with an entry
 * for each typed character and for each `insertText` command. happy-dom has no such list.
 */
async function openListed(where: 'cell' | 'bar', text: string) {
  return listed(await open(where, ''), text);
}

function listed(m: Awaited<ReturnType<typeof open>>, text: string) {
  const done: Entry[] = [];
  const undone: Entry[] = [];
  const say = (f: Field, inputType: string) =>
    f.dispatchEvent(new (win(f).InputEvent)('input', { bubbles: true, inputType }));
  const stateOf = (f: Field) => [f.value, f.selectionStart, f.selectionEnd] as const;
  const enter = (field: Field, typed: string) => {
    const from = stateOf(field);
    insert(field, typed);
    undone.length = 0;
    done.push({ field, from, to: stateOf(field) });
    say(field, 'insertText');
  };
  const step = (kind: 'undo' | 'redo'): boolean => {
    const undo = kind === 'undo';
    const entry = (undo ? done : undone).pop();
    if (!entry) return false;
    (undo ? undone : done).push(entry);
    const [value, start, end] = undo ? entry.from : entry.to;
    entry.field.focus();
    entry.field.value = value;
    entry.field.setSelectionRange(start, end);
    say(entry.field, undo ? 'historyUndo' : 'historyRedo');
    return true;
  };
  (m.doc as { execCommand: unknown }).execCommand = (command: string, _ui: boolean, t: string) => {
    if (command === 'undo' || command === 'redo') return step(command);
    if (command !== 'insertText') return false;
    enter(m.doc.activeElement as Field, t);
    return true;
  };
  const typeIn = (field: Field, chars: string) => [...chars].forEach((ch) => enter(field, ch));
  typeIn(m.field, text);
  /** Press a history key: the browser acts on it when the editor does not take it. */
  const pressKey = (kind: 'undo' | 'redo', field: Field) => {
    const init = { ctrlKey: true, shiftKey: kind === 'redo' };
    const taken = key(field, kind === 'redo' ? 'Z' : 'z', init).defaultPrevented;
    if (!taken) step(kind);
    return [taken, draft(m)];
  };
  return {
    ...m,
    done,
    undone,
    typeIn,
    type: (chars: string) => typeIn(m.field, chars),
    keyUndo: (field = m.field) => pressKey('undo', field),
    keyRedo: (field = m.field) => pressKey('redo', field),
  };
}

const can = (m: Mounted, kind: 'undo' | 'redo') =>
  toolbarCommandState(m.editor.snapshot(), `history.${kind}`).enabled;
const tool = (m: Mounted, kind: 'undo' | 'redo') => {
  expect(can(m, kind)).toBe(true);
  expect(runToolbarCommand(m.editor, `history.${kind}`).ok).toBe(true);
  return draft(m);
};

for (const where of ['cell', 'bar'] as const)
  describe(`toolbar redo of typing that a key undid in the ${where}`, () => {
    for (const times of [1, 2])
      test(`${times} undo keys after a pick have ${times} redo steps`, async () => {
        const m = await openListed(where, '=');
        const before = revision(m);
        click(m, 'B2');
        m.type('*2');
        expect(can(m, 'redo')).toBe(false);
        const texts = ['=B2*2', '=B2*', '=B2'].slice(0, times + 1);
        // The browser takes each key, and the toolbar redo goes through its list too.
        for (const text of texts.slice(1)) expect(m.keyUndo()).toEqual([false, text]);
        for (const text of texts.slice(0, -1).reverse()) {
          expect(tool(m, 'redo')).toBe(text);
          expect(caret(m.field)).toEqual([text.length, text.length]);
        }
        expect([can(m, 'redo'), m.done.length, m.undone.length]).toEqual([false, 4, 0]);
        expect([revision(m), m.doc.activeElement]).toEqual([before, m.field]);
        // The keys still have each character, and the two kinds of redo mix.
        expect([m.keyUndo(), m.keyUndo()]).toEqual([
          [false, '=B2*'],
          [false, '=B2'],
        ]);
        expect(tool(m, 'redo')).toBe('=B2*');
        expect(m.keyRedo()).toEqual([false, '=B2*2']);
        expect(can(m, 'redo')).toBe(false);
        expect([m.keyUndo(), m.keyUndo(), m.keyUndo()]).toEqual([
          [false, '=B2*'],
          [false, '=B2'],
          [true, '='],
        ]);
        expect([m.editor.snapshot().editing, can(m, 'undo')]).toEqual([true, false]);
      });

    test('typing between picks comes back in order, and the keys keep their steps', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('+1+');
      click(m, 'C3');
      key(m.field, 'F4');
      m.type('*2');
      const texts = ['=', '=B2', '=B2+', '=B2+1', '=B2+1+', '=B2+1+C3', '=B2+1+$C$3'];
      texts.push('=B2+1+$C$3*', '=B2+1+$C$3*2');
      const own = [true, false, false, false, true, true, false, false];
      const back = () => texts.slice(1).map(() => m.keyUndo());
      const undone = texts.slice(0, -1).map((text, i) => [own[i]!, text]);
      expect(back()).toEqual([...undone].reverse());
      for (const text of texts.slice(1)) expect(tool(m, 'redo')).toBe(text);
      expect(can(m, 'redo')).toBe(false);
      expect(back()).toEqual([...undone].reverse());
      const redone = texts.slice(1).map((text, i) => [own[i]!, text]);
      expect(texts.slice(1).map(() => m.keyRedo())).toEqual(redone);
      expect(can(m, 'redo')).toBe(false);
    });

    test('typing after a completed name comes back', async () => {
      const m = await openListed(where, '=su');
      expect(key(m.field, 'Tab').defaultPrevented).toBe(true);
      expect(draft(m)).toBe('=SUM(');
      m.type('1)');
      m.keyUndo();
      expect(m.keyUndo()).toEqual([false, '=SUM(']);
      expect([tool(m, 'redo'), tool(m, 'redo')]).toEqual(['=SUM(1', '=SUM(1)']);
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=SUM(1)');
    });

    test('a toolbar undo after a key undo keeps the rest of the redo', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('*23');
      m.keyUndo();
      expect([tool(m, 'undo'), tool(m, 'undo')]).toEqual(['=B2', '=']);
      expect([can(m, 'undo'), m.editor.snapshot().editing]).toEqual([false, true]);
      expect([tool(m, 'redo'), tool(m, 'redo'), tool(m, 'redo')]).toEqual([
        '=B2',
        '=B2*2',
        '=B2*23',
      ]);
      expect(can(m, 'redo')).toBe(false);
      expect(tool(m, 'undo')).toBe('=B2*2');
    });

    test('new typing, a pick, and a new edit end the redo', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('*2');
      m.keyUndo();
      m.type('3');
      expect([draft(m), can(m, 'redo')]).toEqual(['=B2*3', false]);
      m.keyUndo();
      expect(can(m, 'redo')).toBe(true);
      click(m, 'C3');
      expect([draft(m), can(m, 'redo')]).toEqual(['=B2*C3', false]);
      m.type('+1');
      m.keyUndo();
      const text = draft(m)!;
      m.editor.cancelEdit();
      m.editor.beginEdit(text, 'enter');
      expect([draft(m), can(m, 'redo')]).toEqual([text, false]);
      expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(false);
      expect(draft(m)).toBe(text);
    });

    test('text that the user typed in another field of the page never changes', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('*2');
      m.keyUndo();
      m.keyUndo();
      const other = m.doc.createElement('textarea');
      m.doc.body.append(other);
      other.focus();
      m.typeIn(other, 'B9');
      expect([tool(m, 'redo'), tool(m, 'redo')]).toEqual(['=B2*', '=B2*2']);
      expect([other.value, m.doc.activeElement, can(m, 'redo')]).toEqual(['B9', m.field, false]);
      // The keys undo the new entries, and stop before the other field.
      expect([m.keyUndo()[1], m.keyUndo()[1], m.keyUndo()[1], other.value]).toEqual([
        '=B2*',
        '=B2',
        '=',
        'B9',
      ]);
      // An undone entry of the other field does not come back through the toolbar.
      m.type('4');
      other.focus();
      m.typeIn(other, 'x');
      m.doc.execCommand('undo');
      expect(other.value).toBe('B9');
      expect([can(m, 'redo'), draft(m)]).toEqual([false, '=4']);
    });

    test('an undo to a text of an earlier step still redoes the typing', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.field.setSelectionRange(1, 3);
      m.type('7');
      m.field.setSelectionRange(1, 2);
      m.typeIn(m.field, '8');
      m.field.setSelectionRange(1, 2);
      (m.doc as Document).execCommand('insertText', false, '');
      expect(draft(m)).toBe('=');
      m.type('9');
      expect(m.keyUndo()).toEqual([false, '=']);
      expect(tool(m, 'redo')).toBe('=9');
      m.keyUndo();
      expect(m.keyUndo()).toEqual([false, '=8']);
      expect([tool(m, 'redo'), tool(m, 'redo')]).toEqual(['=', '=9']);
    });

    test('the caret is where the browser puts it, also between equal characters', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('+1');
      m.field.setSelectionRange(4, 4);
      m.type('1');
      m.keyUndo();
      expect(tool(m, 'redo')).toBe('=B2+11');
      expect(caret(m.field)).toEqual([5, 5]);
    });

    test('a canceled drag stays out of the redo', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('+4');
      m.keyUndo();
      press(m, 'C3');
      drag(m, 'C4');
      key(m.field, 'Escape');
      expect([draft(m), can(m, 'redo')]).toEqual(['=B2+', true]);
      expect(tool(m, 'redo')).toBe('=B2+4');
      expect(can(m, 'redo')).toBe(false);
    });

    test('a browser with no redo command gets the text as new typing', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      m.type('*2');
      m.keyUndo();
      const run = m.doc.execCommand.bind(m.doc);
      (m.doc as { execCommand: unknown }).execCommand = (c: string, ui: boolean, t: string) =>
        c === 'redo' ? false : run(c, ui, t);
      expect(tool(m, 'redo')).toBe('=B2*2');
      expect(m.keyUndo()).toEqual([false, '=B2*']);
    });

    test('the redo steps are bounded, and the pick keeps its undo', async () => {
      const m = await openListed(where, '=');
      click(m, 'B2');
      const text = `*${'1'.repeat(MAX_PICK_STEPS + 9)}`;
      m.type(text);
      for (let i = 0; i < text.length; i += 1) m.keyUndo();
      expect(draft(m)).toBe('=B2');
      let steps = 0;
      for (; can(m, 'redo'); steps += 1) tool(m, 'redo');
      expect([steps, draft(m)]).toEqual([
        MAX_PICK_STEPS - 1,
        `=B2${text.slice(0, MAX_PICK_STEPS - 1)}`,
      ]);
      // The browser still has the rest.
      while (m.undone.length > 0) m.keyRedo();
      expect(draft(m)).toBe(`=B2${text}`);
      expect([tool(m, 'undo'), tool(m, 'undo')]).toEqual(['=B2', '=']);
    });
  });

const D2 = { row: 1, col: 3 };
/** The value 7 is in D2, as the last change of the workbook, before the formula opens in D1. */
async function openAfterValue(where: 'cell' | 'bar', text: string) {
  const mounted = await mount();
  expect(mounted.editor.enterValue('7', D2).ok).toBe(true);
  mounted.editor.select(D1);
  flushEditor(mounted.editor);
  const field = where === 'cell' ? mounted.input : mounted.bar;
  // The first key on the grid opens the cell editor with its character.
  if (where === 'cell') key(mounted.scroller, text[0]!);
  else field.focus();
  const m = listed({ ...mounted, field }, where === 'cell' ? text.slice(1) : text);
  expect([draft(m), m.doc.activeElement]).toEqual([text, field]);
  return { ...m, other: where === 'cell' ? m.bar : m.input };
}
/** Another undo keeps the draft `text` and the workbook. */
function stops(m: Mounted, text: string, before: number) {
  expect(can(m, 'undo')).toBe(false);
  expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(false);
  expect([draft(m), m.editor.snapshot().editing, revision(m)]).toEqual([text, true, before]);
}

for (const where of ['cell', 'bar'] as const)
  describe(`toolbar history of an open formula in the ${where}`, () => {
    const first = where === 'cell' ? '=' : '';

    test('a formula with no pick goes back to its first text and comes back', async () => {
      const m = await openAfterValue(where, '=F5+F6');
      const before = revision(m);
      for (let round = 0; round < 2; round += 1) {
        expect(tool(m, 'undo')).toBe(first);
        stops(m, first, before);
        expect(tool(m, 'redo')).toBe('=F5+F6');
        expect([can(m, 'redo'), caret(m.field)]).toEqual([false, [6, 6]]);
      }
      expect(m.editor.commitEdit().ok).toBe(true);
      expect([content(m, 'D1'), content(m, 'D2')]).toEqual(['=F5+F6', '7']);
    });

    test('typing that a key undid comes back with no pick', async () => {
      const m = await openAfterValue(where, '=F5+F6');
      const before = revision(m);
      expect([m.keyUndo(), m.keyUndo()]).toEqual([
        [false, '=F5+F'],
        [false, '=F5+'],
      ]);
      expect([tool(m, 'redo'), tool(m, 'redo'), can(m, 'redo')]).toEqual([
        '=F5+F',
        '=F5+F6',
        false,
      ]);
      m.keyUndo();
      expect([tool(m, 'undo'), tool(m, 'redo'), tool(m, 'redo')]).toEqual([
        first,
        '=F5+F',
        '=F5+F6',
      ]);
      // The toolbar took the run as one step, so the key takes it back as one.
      m.keyUndo();
      expect(m.keyUndo()).toEqual([true, first]);
      stops(m, first, before);
    });

    test('the keys alone go back to the first text, and the toolbar stays in the edit', async () => {
      const m = await openAfterValue(where, '=F5');
      const before = revision(m);
      while (draft(m) !== first) expect(m.keyUndo()[0]).toBe(false);
      stops(m, first, before);
      // The next key would undo a change of another field.
      expect(m.keyUndo()).toEqual([true, first]);
      const texts = where === 'cell' ? ['=F', '=F5'] : ['=', '=F', '=F5'];
      for (const text of texts) expect(tool(m, 'redo')).toBe(text);
      expect([can(m, 'redo'), content(m, 'D2')]).toEqual([false, '7']);
    });

    test('typing after the undo of the first pick has its own step', async () => {
      const m = await openAfterValue(where, '=1+');
      const before = revision(m);
      click(m, 'B2');
      expect(tool(m, 'undo')).toBe('=1+');
      stops(m, '=1+', before);
      m.type('5');
      expect([can(m, 'redo'), tool(m, 'undo')]).toEqual([false, '=1+']);
      stops(m, '=1+', before);
      expect(tool(m, 'redo')).toBe('=1+5');
    });

    test('text typed and deleted after a pick does not close the edit', async () => {
      const m = await openAfterValue(where, '=');
      const before = revision(m);
      click(m, 'B2');
      m.type('+');
      m.field.setSelectionRange(3, 4);
      m.doc.execCommand('insertText', false, '');
      expect(draft(m)).toBe('=B2');
      expect(tool(m, 'undo')).toBe('=');
      stops(m, '=', before);
      expect(tool(m, 'redo')).toBe('=B2');
    });

    test('the toolbar goes through the steps of both fields', async () => {
      const m = await openAfterValue(where, '=');
      const before = revision(m);
      click(m, 'B2');
      m.type('*2');
      m.other.focus();
      m.other.setSelectionRange(5, 5);
      m.typeIn(m.other, '+1');
      const texts = ['=', '=B2', '=B2*2', '=B2*2+1'];
      for (const text of texts.slice(0, -1).reverse()) expect(tool(m, 'undo')).toBe(text);
      stops(m, '=', before);
      for (const text of texts.slice(1)) expect(tool(m, 'redo')).toBe(text);
      expect([can(m, 'redo'), m.doc.activeElement]).toEqual([false, m.other]);
      expect(m.editor.commitEdit().ok).toBe(true);
      expect([content(m, 'D1'), content(m, 'D2')]).toEqual(['=B2*2+1', '7']);
    });

    test('the keys go on past the text that the keyboard came to', async () => {
      const m = await openAfterValue(where, '=');
      const before = revision(m);
      click(m, 'B2');
      m.type('*2');
      m.other.focus();
      m.other.setSelectionRange(5, 5);
      // With no change here, the keys still undo nothing of the other field.
      expect([m.keyUndo(m.other), m.keyRedo(m.other)]).toEqual([
        [true, '=B2*2'],
        [true, '=B2*2'],
      ]);
      m.typeIn(m.other, '+1');
      const back = [1, 2, 3, 4, 5].map(() => m.keyUndo(m.other));
      expect(back).toEqual([
        [false, '=B2*2+'],
        [false, '=B2*2'],
        [true, '=B2'],
        [true, '='],
        [true, '='],
      ]);
      expect([m.doc.activeElement, revision(m)]).toEqual([m.other, before]);
      const again = [1, 2, 3, 4].map(() => m.keyRedo(m.other)[1]);
      expect(again).toEqual(['=B2', '=B2*2', '=B2*2+', '=B2*2+1']);
      expect(content(m, 'D2')).toBe('7');
    });

    test('a pick in the other field keeps the steps before it', async () => {
      const m = await openAfterValue(where, '=');
      const before = revision(m);
      click(m, 'B2');
      m.type('*2');
      m.other.focus();
      m.other.setSelectionRange(5, 5);
      m.typeIn(m.other, '+');
      click(m, 'C3');
      const texts = ['=', '=B2', '=B2*2', '=B2*2+', '=B2*2+C3'];
      for (const text of texts.slice(0, -1).reverse()) expect(tool(m, 'undo')).toBe(text);
      stops(m, '=', before);
      for (const text of texts.slice(1)) expect(tool(m, 'redo')).toBe(text);
      // F4 as the first change after the keyboard comes back.
      m.field.focus();
      m.field.setSelectionRange(8, 8);
      key(m.field, 'F4');
      expect(draft(m)).toBe('=B2*2+$C$3');
      expect([tool(m, 'undo'), tool(m, 'undo')]).toEqual(['=B2*2+C3', '=B2*2+']);
    });

    test('typing in both fields with no pick has a step for each field', async () => {
      const m = await openAfterValue(where, '=F5');
      const before = revision(m);
      m.other.focus();
      m.other.setSelectionRange(3, 3);
      m.typeIn(m.other, '+F6');
      m.field.focus();
      m.field.setSelectionRange(6, 6);
      m.type('*2');
      const page = m.doc.createElement('textarea');
      m.doc.body.append(page);
      page.focus();
      m.typeIn(page, 'note');
      const texts = [first, '=F5', '=F5+F6', '=F5+F6*2'];
      for (const text of texts.slice(0, -1).reverse()) expect(tool(m, 'undo')).toBe(text);
      stops(m, first, before);
      for (const text of texts.slice(1)) expect(tool(m, 'redo')).toBe(text);
      expect(page.value).toBe('note');
    });

    test('a value keeps its undo: the edit closes, and the workbook stays', async () => {
      const m = await openAfterValue(where, 'note');
      const before = revision(m);
      m.keyUndo();
      expect([draft(m), can(m, 'undo'), can(m, 'redo')]).toEqual(['not', true, false]);
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      expect([m.editor.snapshot().editing, revision(m)]).toEqual([false, before]);
      expect([content(m, 'D1'), content(m, 'D2')]).toEqual(['', '7']);
    });

    test('a stored formula comes back with F2 or a press in the bar', async () => {
      const m = await mount();
      m.editor.enterValue('=B1*2', D1);
      m.editor.select(D1);
      flushEditor(m.editor);
      const before = revision(m);
      const field = where === 'cell' ? m.input : m.bar;
      if (where === 'cell') key(m.scroller, 'F2');
      else field.focus();
      field.setSelectionRange(5, 5);
      listed({ ...m, field }, '+B2');
      expect(draft(m)).toBe('=B1*2+B2');
      expect(tool(m, 'undo')).toBe('=B1*2');
      stops(m, '=B1*2', before);
      expect(tool(m, 'redo')).toBe('=B1*2+B2');
      m.editor.cancelEdit();
      // An edit with no change still closes, and undo steps the workbook once.
      m.editor.beginEdit();
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '']);
    });
  });
