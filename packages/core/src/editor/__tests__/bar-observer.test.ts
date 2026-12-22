// The watch of the toolbar and the menu bar, on a model of the frame of a browser: the animation
// frame callbacks run, then the size observers deliver. After the first round, a round delivers
// only to boxes that are deeper in the document than the shallowest box of the round before it.
// A box that waits then is "undelivered", and the browser reports an error on the window.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { observeMenuBar } from '../menu-arrangement.ts';
import { TOOLBAR_FIXED_ATTRIBUTE, observeToolbar } from '../toolbar-layout.ts';

function page(html: string) {
  const win = new Window();
  win.document.body.innerHTML = html;
  const frames = new Map<number, () => void>();
  const observers = new Set<Model>();
  const widths = new Map<Element, number>();
  let ids = 0;
  const depth = (el: Element): number => (el.parentElement ? 1 + depth(el.parentElement) : 0);

  class Model {
    readonly seen = new Map<Element, number | null>();
    constructor(readonly run: () => void) {
      observers.add(this);
    }
    observe(el: Element) {
      this.seen.set(el, null);
    }
    disconnect() {
      this.seen.clear();
    }
    waiting(): Element[] {
      return [...this.seen].filter(([el, w]) => w !== (widths.get(el) ?? 0)).map(([el]) => el);
    }
  }
  Object.assign(win, {
    ResizeObserver: Model,
    requestAnimationFrame: (run: () => void) => (frames.set(++ids, run), ids),
    cancelAnimationFrame: (id: number) => frames.delete(id),
  });

  /** Run one frame. Returns how many boxes stay undelivered: more than 0 is the window error. */
  const frame = (): number => {
    const due = [...frames.values()];
    frames.clear();
    for (const run of due) run();
    for (let above = -1; ;) {
      const round = [...observers].map((o) => ({
        o,
        boxes: o.waiting().filter((el) => depth(el) > above),
      }));
      const told = round.flatMap((r) => r.boxes);
      if (told.length === 0) break;
      above = Math.min(...told.map(depth));
      for (const { o, boxes } of round) {
        const live = boxes.filter((el) => o.seen.has(el));
        for (const el of live) o.seen.set(el, widths.get(el) ?? 0);
        if (live.length > 0) o.run();
      }
    }
    return [...observers].flatMap((o) => o.waiting()).length;
  };
  const find = (selector: string) => win.document.querySelector(selector) as unknown as HTMLElement;
  return { frame, find, widths, pending: () => frames.size };
}

const TOOLBAR =
  `<div id="bar"><div data-group="a"></div><div data-group="b"></div>` +
  `<div ${TOOLBAR_FIXED_ATTRIBUTE}></div></div>`;
const MENUS =
  `<div id="bar"><div role="menubar"><div data-menu="a"></div>` +
  `<div data-menu="b"></div></div></div>`;

describe.each([
  ['the toolbar', TOOLBAR, '[data-group="a"]', observeToolbar],
  ['the menu bar', MENUS, '[data-menu="a"]', observeMenuBar],
] as const)('the watch of %s', (_name, html, item, observe) => {
  /** A watch that starts again after each measure, as an adapter does when the fit changes. */
  function watched() {
    const p = page(html);
    const calls: number[] = [];
    let stop = () => {};
    const start = (): void => {
      stop = observe(p.find('#bar'), () => {
        calls.push(p.widths.get(p.find('#bar')) ?? 0);
        stop();
        if (calls.length < 20) start();
      });
    };
    start();
    return { ...p, calls, stop: () => stop() };
  }

  test('a new watch inside a notification leaves no box undelivered', () => {
    const p = watched();
    p.widths.set(p.find('#bar'), 1280);
    for (const width of [1280, 390, 1280, 390]) {
      p.widths.set(p.find('#bar'), width);
      expect(p.frame()).toBe(0);
      expect(p.calls.at(-1)).toBe(width);
    }
  });

  test('a change of one item alone leaves no box undelivered', () => {
    const p = watched();
    p.frame();
    for (const width of [120, 40]) {
      const before = p.calls.length;
      p.widths.set(p.find(item), width);
      expect(p.frame()).toBe(0);
      expect(p.calls.length).toBeGreaterThan(before);
    }
  });

  test('a size that changes before the watch starts is reported', () => {
    const p = page(html);
    let calls = 0;
    const stop = observe(p.find('#bar'), () => (calls += 1));
    p.widths.set(p.find('#bar'), 390);
    p.frame();
    expect(calls).toBe(1);
    p.frame();
    expect(calls).toBe(1);
    stop();
  });

  test('a stop before the watch starts leaves no frame and reports nothing', () => {
    const p = page(html);
    let calls = 0;
    observe(p.find('#bar'), () => (calls += 1))();
    expect(p.pending()).toBe(0);
    p.widths.set(p.find('#bar'), 390);
    p.frame();
    expect(calls).toBe(0);
  });
});
