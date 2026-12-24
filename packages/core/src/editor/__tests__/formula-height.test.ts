// The control of the height of the formula bar's content field (`formula-height.ts`): the keys, the
// drag and its cancel, the limit of the room, and the focus, the text, the selection and the scroll
// that they keep. happy-dom has no layout, so each page gives the sizes that the control reads.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { registerEditing } from '../editing-registry.ts';
import { pressFieldBox } from '../formula-field.ts';
import {
  FIRST_ROWS,
  ROW_PX,
  bindFormulaHeight,
  describeFormulaHeight,
  mostRows,
  stepFormulaHeight,
} from '../formula-height.ts';

const windows: Window[] = [];
afterEach(async () => {
  for (const win of windows.splice(0)) await win.happyDOM.close();
});

/** An editor whose grid is 400 pixels high beside one row: ten more rows fit. */
function page(room = 400) {
  const win = new Window({ width: 800, height: 600 });
  windows.push(win);
  const doc = win.document as unknown as Document;
  // A page of its own holds observers that the test runs.
  const observers: { run: () => void; seen: Element[] }[] = [];
  Object.assign(win, {
    ResizeObserver: class {
      readonly #entry: { run: () => void; seen: Element[] };
      constructor(run: () => void) {
        this.#entry = { run, seen: [] };
        observers.push(this.#entry);
      }
      observe(el: Element): void {
        this.#entry.seen.push(el);
      }
      unobserve(el: Element): void {
        this.#entry.seen = this.#entry.seen.filter((e) => e !== el);
      }
      disconnect(): void {
        this.#entry.seen = [];
      }
    },
  });
  doc.body.innerHTML =
    '<div class="xlsx-editor"><div class="xlsx-formula-bar"><div class="xlsx-cell-content-box">' +
    '<textarea class="xlsx-cell-content"></textarea>' +
    '<div class="xlsx-formula-height" tabindex="0"><span></span></div>' +
    '</div></div><div class="xlsx-surface"></div></div>';
  const $ = (selector: string) => doc.querySelector<HTMLElement>(selector)!;
  const [bar, box, handle] = [
    $('.xlsx-formula-bar'),
    $('.xlsx-cell-content-box'),
    $('.xlsx-formula-height'),
  ];
  const field = $('textarea') as HTMLTextAreaElement;
  const size = { room };
  const rows = () => Number(handle.getAttribute('aria-valuenow'));
  Object.defineProperty($('.xlsx-surface'), 'clientHeight', {
    // The grid gives its room to the rows, except while a drag holds it.
    get: () => size.room - (bar.hasAttribute('data-sizing') ? 0 : (rows() - 1) * ROW_PX),
  });
  let focuses = 0;
  const editor = { focus: () => void (focuses += 1) };
  bindFormulaHeight(editor, null, handle);
  describeFormulaHeight(handle, (count) => `${count} rows`);
  const send = (target: EventTarget, type: string, init: object = {}): Event => {
    const kind = type.startsWith('pointer')
      ? win.PointerEvent
      : type.startsWith('key')
        ? win.KeyboardEvent
        : win.MouseEvent;
    const event = new kind(type, { bubbles: true, cancelable: true, composed: true, ...init });
    target.dispatchEvent(event as unknown as Event);
    return event as unknown as Event;
  };
  const pointer = (type: string, clientY = 0, init: object = {}, target: EventTarget = handle) =>
    send(target, `pointer${type}`, {
      pointerId: 1,
      isPrimary: true,
      pointerType: 'mouse',
      button: 0,
      clientY,
      ...init,
    });
  const key = (name: string, init: object = {}, target: EventTarget = handle) =>
    send(target, 'keydown', { key: name, ...init });
  const step = (name: string, init: object = {}): { taken: boolean; prevented: boolean } => {
    let prevented = false;
    const taken = stepFormulaHeight(
      {
        key: name,
        ctrlKey: true,
        metaKey: false,
        altKey: false,
        shiftKey: false,
        preventDefault: () => void (prevented = true),
        ...init,
      },
      handle
    );
    return { taken, prevented };
  };
  const resized = () =>
    new Promise<void>((done) => {
      for (const { run } of observers) run();
      win.requestAnimationFrame(() => done());
    });
  return {
    doc,
    editor,
    bar,
    box,
    handle,
    mark: $('.xlsx-formula-height > span'),
    field,
    size,
    observers,
    rows,
    send,
    pointer,
    key,
    step,
    resized,
    focuses: () => focuses,
  };
}

describe('the limit', () => {
  test('leaves half of the grid and never less than its least height', () => {
    expect(mostRows(400)).toBe(11);
    expect(mostRows(200)).toBe(5);
    expect(mostRows(130)).toBe(1);
    expect(mostRows(0)).toBe(1);
  });

  test('a room for one row refuses every expansion and says so', async () => {
    const p = page(100);
    await p.resized();
    expect(p.handle.getAttribute('aria-disabled')).toBe('true');
    expect(p.step('ArrowDown')).toEqual({ taken: true, prevented: true });
    p.pointer('down', 0);
    p.pointer('move', 90);
    p.pointer('up', 90);
    expect(p.rows()).toBe(1);
    expect(p.box.hasAttribute('data-tall')).toBe(false);
  });

  test('a smaller window shows fewer rows, and the choice comes back with the room', async () => {
    const p = page();
    p.step('ArrowDown');
    expect(p.rows()).toBe(FIRST_ROWS);
    p.size.room = 180;
    await p.resized();
    expect(p.rows()).toBe(4);
    p.size.room = 100;
    await p.resized();
    expect(p.rows()).toBe(1);
    p.size.room = 400;
    await p.resized();
    expect(p.rows()).toBe(FIRST_ROWS);
    // One row that the user asks for in a small window stays.
    p.size.room = 100;
    await p.resized();
    p.step('ArrowUp');
    p.size.room = 400;
    await p.resized();
    expect(p.rows()).toBe(1);
  });

  test('follows a grid that the adapter attaches again', async () => {
    const p = page();
    await p.resized();
    const next = p.doc.createElement('div');
    next.className = 'xlsx-surface';
    p.doc.querySelector('.xlsx-surface')!.replaceWith(next);
    describeFormulaHeight(p.handle, String);
    expect(p.observers[0]!.seen).toContain(next);
    expect(p.observers[0]!.seen.length).toBe(2);
  });
});

describe('the keys', () => {
  test('Control with Down expands, and Control with Up goes back to one row', () => {
    const p = page();
    expect(p.step('ArrowDown')).toEqual({ taken: true, prevented: true });
    expect(p.rows()).toBe(FIRST_ROWS);
    expect(p.box.style.getPropertyValue('--xlsx-formula-rows')).toBe(String(FIRST_ROWS));
    expect(p.handle.getAttribute('aria-valuetext')).toBe('5 rows');
    expect(p.step('ArrowDown').taken).toBe(true);
    expect(p.rows()).toBe(FIRST_ROWS);
    p.step('ArrowUp');
    expect(p.rows()).toBe(1);
    expect(p.box.hasAttribute('data-tall')).toBe(false);
    expect(p.box.style.getPropertyValue('--xlsx-formula-rows')).toBe('');
  });

  test('another key or modifier is not one of them', () => {
    const p = page();
    for (const init of [
      { ctrlKey: false },
      { altKey: true },
      { shiftKey: true },
      { metaKey: true },
    ])
      expect(p.step('ArrowDown', init)).toEqual({ taken: false, prevented: false });
    expect(p.step('ArrowLeft').taken).toBe(false);
    expect(p.rows()).toBe(1);
  });

  test('the control sets the rows, and an expansion takes the last height', () => {
    const p = page();
    const after = (name: string) => {
      expect(p.key(name).defaultPrevented).toBe(true);
      return p.rows();
    };
    expect(after('ArrowDown')).toBe(2);
    expect(after('ArrowDown')).toBe(3);
    expect(after('Enter')).toBe(1);
    expect(after(' ')).toBe(3);
    expect(after('End')).toBe(11);
    expect(after('ArrowDown')).toBe(11);
    expect(after('Home')).toBe(1);
    expect(after('ArrowUp')).toBe(1);
    expect(p.key('a').defaultPrevented).toBe(false);
    expect(p.key('ArrowDown', { ctrlKey: true }).defaultPrevented).toBe(false);
  });

  test('Escape on the control goes back to the grid, or to the open edit', () => {
    const p = page();
    p.handle.focus();
    p.key('Escape');
    expect(p.focuses()).toBe(1);
    registerEditing(p.editor, { editing: true, input: null } as never);
    p.key('Escape');
    expect(p.focuses()).toBe(1);
    expect(p.doc.activeElement).toBe(p.field);
  });
});

describe('the drag', () => {
  test('shows whole rows over the grid, and the release keeps them', () => {
    const p = page();
    p.pointer('down', 100);
    p.pointer('move', 102);
    expect(p.bar.hasAttribute('data-sizing')).toBe(false);
    p.pointer('move', 100 + ROW_PX * 3 + 4);
    expect(p.rows()).toBe(4);
    expect(p.bar.hasAttribute('data-sizing')).toBe(true);
    // The bar gives back what the field gained, so the grid keeps its place.
    expect(p.bar.style.getPropertyValue('--xlsx-formula-hold')).toBe(`${-3 * ROW_PX}px`);
    p.pointer('move', 5000);
    expect(p.rows()).toBe(11);
    p.pointer('move', 100 + ROW_PX * 2);
    p.pointer('up', 100 + ROW_PX * 2);
    expect(p.rows()).toBe(3);
    expect(p.bar.hasAttribute('data-sizing')).toBe(false);
    expect(p.bar.style.getPropertyValue('--xlsx-formula-hold')).toBe('');
    p.step('ArrowUp');
    p.step('ArrowDown');
    expect(p.rows()).toBe(3);
  });

  test('Escape gives back the height and the scroll, and reaches nothing else', () => {
    const p = page();
    p.field.value = '=SUM(A1:B2)\n'.repeat(20);
    p.field.focus();
    p.field.setSelectionRange(5, 9, 'backward');
    p.step('ArrowDown');
    p.field.scrollTop = 40;
    let heard = 0;
    p.field.addEventListener('keydown', () => (heard += 1));
    p.pointer('down', 100);
    p.pointer('move', 0);
    expect(p.rows()).toBe(1);
    expect(p.key('Escape', {}, p.field).defaultPrevented).toBe(true);
    expect(heard).toBe(0);
    expect(p.rows()).toBe(FIRST_ROWS);
    expect(p.field.scrollTop).toBe(40);
    p.pointer('move', 200);
    p.pointer('up', 200);
    p.send(p.handle, 'click', { detail: 1 });
    expect(p.rows()).toBe(FIRST_ROWS);
    expect(p.doc.activeElement).toBe(p.field);
    const { selectionStart, selectionEnd, selectionDirection } = p.field;
    expect([selectionStart, selectionEnd, selectionDirection]).toEqual([5, 9, 'backward']);
    // The next Escape is the one of the edit again.
    p.key('Escape', {}, p.field);
    expect(heard).toBe(1);
  });

  test('a pointer that the browser takes, or a control that unmounts, cancels it', () => {
    const p = page();
    p.pointer('down', 0);
    p.pointer('move', 60);
    p.pointer('cancel', 60);
    expect(p.rows()).toBe(1);
    p.pointer('down', 0);
    p.pointer('move', 60);
    bindFormulaHeight(p.editor, p.handle, null);
    expect(p.rows()).toBe(1);
    expect(p.bar.hasAttribute('data-sizing')).toBe(false);
    p.pointer('down', 0);
    p.pointer('move', 60);
    expect(p.rows()).toBe(1);
    expect(p.step('ArrowDown').taken).toBe(false);
  });

  test('only the first pointer and the main button drag', () => {
    const p = page();
    p.pointer('down', 0, { button: 2 });
    p.pointer('move', 60);
    expect(p.rows()).toBe(1);
    p.pointer('down', 0);
    p.pointer('move', 60, { pointerId: 2 });
    p.pointer('up', 60, { pointerId: 2 });
    expect(p.rows()).toBe(1);
    p.pointer('move', 60);
    expect(p.rows()).toBe(4);
  });
});

describe('the press', () => {
  /** A press and its click. The capture gives the click to the control. */
  const click = (p: ReturnType<typeof page>, on: HTMLElement, detail: number, init = {}) => {
    p.pointer('down', 0, init, on);
    p.pointer('up', 0, init, on);
    p.send(p.handle, 'click', { detail });
  };

  test('one press on the mark toggles, and the lower border needs two', () => {
    const p = page();
    click(p, p.mark, 1);
    expect(p.rows()).toBe(FIRST_ROWS);
    click(p, p.mark, 1);
    expect(p.rows()).toBe(1);
    click(p, p.handle, 1);
    expect(p.rows()).toBe(1);
    click(p, p.handle, 2);
    expect(p.rows()).toBe(FIRST_ROWS);
    click(p, p.handle, 1, { pointerType: 'touch' });
    expect(p.rows()).toBe(1);
    // Assistive technology sends a click alone.
    p.send(p.handle, 'click', { detail: 0 });
    expect(p.rows()).toBe(FIRST_ROWS);
  });

  test('on the control keeps the caret, and beside the text of a tall field only focuses', () => {
    const p = page();
    p.field.value = 'one two';
    p.field.setSelectionRange(2, 2);
    const press = (target: EventTarget) => {
      let prevented = false;
      const e = { target, button: 0, shiftKey: false, preventDefault: () => (prevented = true) };
      pressFieldBox(p.field, e as never);
      return prevented;
    };
    expect(press(p.mark)).toBe(true);
    expect(p.doc.activeElement).not.toBe(p.field);
    p.step('ArrowDown');
    expect(press(p.box)).toBe(true);
    expect(p.doc.activeElement).toBe(p.field);
    expect(p.field.selectionStart).toBe(2);
  });
});

test('the rows belong to the editor, so a new control shows them again', () => {
  const p = page();
  p.key('ArrowDown');
  p.key('ArrowDown');
  bindFormulaHeight(p.editor, p.handle, null);
  p.box.removeAttribute('data-tall');
  bindFormulaHeight(p.editor, null, p.handle);
  expect(p.rows()).toBe(3);
  expect(p.box.hasAttribute('data-tall')).toBe(true);
  bindFormulaHeight({}, p.handle, p.handle);
  expect(p.rows()).toBe(1);
});
