// The refusal of an edit stays in the part of the window that shows (`refusal-lift.ts`): an
// on-screen keyboard and the end of the window can hide the status strip below the grid. The
// standard does not describe a status message, so this file holds the rule. happy-dom lays nothing
// out and has no keyboard, so each test gives the boxes and the visual viewport by hand. A check on
// a touch device must confirm the size that a real keyboard leaves.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { keepRefusalInView, refusalTop } from '../refusal-lift.ts';

const span = (top: number, height: number) => ({ top, bottom: top + height });

describe('refusalTop', () => {
  const box = span(700, 28);
  const room = { top: 100, bottom: 400 };
  for (const [when, want, at, area, editor] of [
    ['it stays when it shows', 700, box, { top: 100, bottom: 728 }, null],
    ['half a pixel is rounding', 700, box, { top: 100, bottom: 727.6 }, null],
    ['it ends where the visible part ends', 372, box, room, null],
    ['an editor above it does not count', 372, box, room, span(300, 24)],
    ['an editor that touches it does not count', 372, box, room, span(348, 24)],
    ['it goes above an editor in its place', 352, box, room, span(380, 24)],
    ['two lines go above it too', 334, span(700, 46), room, span(380, 24)],
    ['with no room above, it goes below the editor', 390, box, room, span(110, 280)],
    ['it stays inside the grid', 100, box, { top: 100, bottom: 110 }, null],
    ['it never goes down', 60, span(60, 28), { top: 100, bottom: 80 }, null],
  ] as const)
    test(when, () => expect(refusalTop(at, area, editor)).toBe(want));
});

const GRID = { top: 100, height: 600 };
const REFUSAL = 28;

/** A grid with a refusal below it (or above), an open cell editor, and a keyboard of `keyboard`. */
function mount({ above = false, viewport = true, height = 768 } = {}) {
  const win = new Window({ height });
  const frames: (() => void)[] = [];
  const listeners = new Set<string>();
  const watch = (name: string, target: EventTarget) => {
    const { addEventListener: add, removeEventListener: remove } = target;
    target.addEventListener = (type: string, ...rest: [never, never]) => {
      listeners.add(`${name} ${type}`);
      add.call(target, type, ...rest);
    };
    target.removeEventListener = (type: string, ...rest: [never, never]) => {
      listeners.delete(`${name} ${type}`);
      remove.call(target, type, ...rest);
    };
  };
  const seen = Object.assign(new win.EventTarget() as unknown as EventTarget, {
    offsetTop: 0,
    height,
  });
  const observed = new Set<Element>();
  let resized = () => {};
  Object.assign(win, {
    requestAnimationFrame: (run: () => void) => frames.push(run),
    cancelAnimationFrame: () => void frames.splice(0),
    ResizeObserver: class {
      constructor(run: () => void) {
        resized = run;
      }
      observe = (el: Element) => void observed.add(el);
      disconnect = () => observed.clear();
    },
  });
  Object.defineProperty(win, 'visualViewport', { value: viewport ? seen : null });
  const doc = win.document as unknown as Document;
  watch('viewport', seen);
  watch('document', doc);
  doc.body.innerHTML =
    '<div class="xlsx-editor"><div class="xlsx-canvas"><textarea class="xlsx-cell-editor" hidden>' +
    '</textarea></div><div class="xlsx-status-strip"><div class="xlsx-refusal">No</div></div></div>';
  const q = (s: string) => doc.querySelector(s) as HTMLElement;
  const [grid, strip, refusal, editor] = [
    q('.xlsx-canvas'),
    q('.xlsx-status-strip'),
    q('.xlsx-refusal'),
    q('.xlsx-cell-editor'),
  ];
  if (above) grid.before(strip);
  /** How far the page is scrolled, and the top of the cell editor in the window. */
  const at = { scroll: 0, editor: 300 };
  const rect = (el: HTMLElement, top: () => number, h: number) => {
    el.getBoundingClientRect = () => ({ ...span(top() - at.scroll, h), height: h }) as DOMRect;
  };
  rect(grid, () => GRID.top, GRID.height);
  rect(
    refusal,
    () =>
      (above ? GRID.top - REFUSAL : GRID.top + GRID.height) +
      (Number.parseFloat(refusal.style.top) || 0),
    REFUSAL
  );
  rect(editor, () => at.editor, 24);
  const settle = () => {
    for (let i = 0; i < 4; i += 1) for (const run of frames.splice(0)) run();
  };
  const send = (target: EventTarget, type: string) => {
    target.dispatchEvent(new win.Event(type) as unknown as Event);
    settle();
  };
  return {
    at,
    editor,
    refusal,
    listeners,
    observed,
    frames,
    settle,
    resize: () => (resized(), settle()),
    /** The keyboard leaves `px` pixels of the window, after the browser moved it by `offset`. */
    keyboard(px: number, offset = 0) {
      Object.assign(seen, { height: px, offsetTop: offset });
      send(seen, 'resize');
    },
    scroll(to: number) {
      at.scroll = to;
      send(doc, 'scroll');
    },
    top: () => refusal.getBoundingClientRect().top,
    lifted: () => refusal.hasAttribute('data-lifted'),
  };
}

describe('keepRefusalInView', () => {
  test('a keyboard moves the refusal up, and its end puts the refusal back', () => {
    const m = mount();
    const stop = keepRefusalInView(m.refusal);
    m.settle();
    expect([m.top(), m.lifted(), m.refusal.style.top]).toEqual([700, false, '']);
    m.keyboard(420);
    expect([m.top(), m.lifted()]).toEqual([420 - REFUSAL, true]);
    // The browser moves the visible part to the caret.
    m.keyboard(420, 60);
    expect(m.top()).toBe(480 - REFUSAL);
    m.keyboard(768);
    expect([m.top(), m.lifted(), m.refusal.style.top]).toEqual([700, false, '']);
    stop();
  });

  test('a keyboard that is open at the refusal counts at once', () => {
    const m = mount();
    m.keyboard(420);
    const stop = keepRefusalInView(m.refusal);
    expect(m.top()).toBe(420 - REFUSAL);
    stop();
  });

  test('it never covers the open cell editor, also when the editor moves or grows', () => {
    const m = mount();
    m.editor.hidden = false;
    m.at.editor = 400;
    const stop = keepRefusalInView(m.refusal);
    m.keyboard(420);
    expect(m.top()).toBe(400 - REFUSAL);
    // The grid scrolls under the editor.
    m.at.editor = 385;
    m.scroll(0);
    expect(m.top()).toBe(385 - REFUSAL);
    // An editor out of the window is not seen, and neither is a closed one.
    for (const name of ['data-offscreen', 'hidden']) {
      m.editor.setAttribute(name, '');
      m.resize();
      expect(m.top()).toBe(420 - REFUSAL);
      m.editor.removeAttribute(name);
      m.resize();
      expect(m.top()).toBe(385 - REFUSAL);
    }
    stop();
  });

  test('the end of the window hides a tall editor: a scroll of the page brings the strip back', () => {
    for (const viewport of [true, false]) {
      const m = mount({ viewport, height: 500 });
      const stop = keepRefusalInView(m.refusal);
      m.settle();
      expect(m.top()).toBe(500 - REFUSAL);
      m.scroll(300);
      expect([m.top(), m.lifted()]).toEqual([400, false]);
      // The editor is far below the window: the refusal stays inside its grid.
      m.scroll(-900);
      expect(m.top()).toBe(1000);
      stop();
    }
  });

  test('a strip above the grid keeps its place', () => {
    const m = mount({ above: true });
    const stop = keepRefusalInView(m.refusal);
    for (const height of [420, 80]) {
      m.keyboard(height);
      expect([m.top(), m.lifted()]).toEqual([GRID.top - REFUSAL, false]);
    }
    stop();
  });

  test('it ends with the refusal: no listener, no frame, and no style stays', () => {
    const m = mount();
    const stop = keepRefusalInView(m.refusal);
    expect([...m.listeners].sort()).toEqual([
      'document scroll',
      'viewport resize',
      'viewport scroll',
    ]);
    expect(m.observed.size).toBe(4);
    m.keyboard(420);
    m.resize();
    // The viewport unmounts between an event and its frame.
    m.keyboard(300);
    m.refusal.closest('.xlsx-editor')!.remove();
    stop();
    expect([m.listeners.size, m.observed.size, m.frames.length]).toEqual([0, 0, 0]);
    expect([m.refusal.style.top, m.lifted()]).toEqual(['', false]);
  });

  test('a strip outside an editor does nothing', () => {
    const m = mount();
    m.refusal.ownerDocument.body.append(m.refusal);
    const stop = keepRefusalInView(m.refusal);
    m.keyboard(420);
    expect(m.lifted()).toBe(false);
    stop();
  });
});
