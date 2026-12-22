// A model of the frame of a browser for the bar watch probe, over the global DOM of its process,
// which has no layout. The probe sets the width of the bar and of its items. A frame runs only
// when the probe asks for it: the animation frame callbacks run, then the size observers deliver
// in rounds. After the first round, a round delivers only to boxes that are deeper in the
// document than the shallowest box of the round before it. A box that waits after the last round
// is undelivered: a browser reports that as an error on the window. Each delivery ends with the
// microtasks, as in a browser, so an adapter that renders in a microtask renders between rounds.

import { ITEM_WIDTH, type Fault } from './cases.ts';
import type { Bar } from './subjects.ts';

const BOX: Record<Bar, string> = {
  toolbar: '[role="toolbar"]',
  menu: ':has(> [role="menubar"])',
};
const ITEMS: Record<Bar, string> = {
  toolbar: ':scope > [data-group]',
  menu: ':scope > [role="menubar"] > [data-menu]',
};
const MORE: Record<Bar, string> = {
  toolbar: ':scope > .xlsx-toolbar-more',
  menu: ':scope > [role="menubar"] > [data-menu-more]',
};

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
const microtasks = async () => {
  for (let i = 0; i < 20; i++) await Promise.resolve();
};
const depth = (el: Element): number => (el.parentElement ? 1 + depth(el.parentElement) : 0);

export function installPage(bar: Bar, fault: Fault | null) {
  const view = document.defaultView as unknown as Record<string, unknown>;
  const frames = new Map<number, (time: number) => void>();
  const observers = new Set<Model>();
  const special = new Map<string, number>();
  let width = 0;
  let ids = 0;
  let watches = 0;

  const box = () => document.querySelector<HTMLElement>(BOX[bar]);
  const items = () => [...(box()?.querySelectorAll<HTMLElement>(ITEMS[bar]) ?? [])];
  const nameOf = (el: Element) => el.getAttribute('data-group') ?? el.getAttribute('data-menu');
  // A detached box keeps its marks, so a watch that outlives its bar still counts.
  const ofBar = (el: Element) => el.matches(BOX[bar]) || nameOf(el) !== null;
  const widthOf = (el: Element): number => {
    if (!el.isConnected) return 0;
    if (el.matches(BOX[bar])) return width;
    const name = nameOf(el);
    return name === null ? 0 : (special.get(name) ?? ITEM_WIDTH);
  };

  class Model {
    readonly seen = new Map<Element, number>();
    constructor(readonly run: ResizeObserverCallback) {
      observers.add(this);
    }
    observe(el: Element) {
      if (ofBar(el)) watches += 1;
      this.seen.set(el, 0);
    }
    unobserve(el: Element) {
      this.seen.delete(el);
    }
    disconnect() {
      if (fault !== 'keepWatch') this.seen.clear();
    }
    waiting(): Element[] {
      return [...this.seen].filter(([el, w]) => w !== widthOf(el)).map(([el]) => el);
    }
  }

  const proto = HTMLElement.prototype;
  const clientWidth = Object.getOwnPropertyDescriptor(proto, 'clientWidth');
  const rect = Object.getOwnPropertyDescriptor(proto, 'getBoundingClientRect');
  const measure = proto.getBoundingClientRect;
  Object.defineProperty(proto, 'clientWidth', {
    configurable: true,
    get(this: HTMLElement) {
      return this.matches(BOX[bar]) ? width : 0;
    },
  });
  proto.getBoundingClientRect = function (this: HTMLElement) {
    return nameOf(this) === null ? measure.call(this) : new DOMRect(0, 0, widthOf(this), 20);
  };
  const names = ['ResizeObserver', 'requestAnimationFrame', 'cancelAnimationFrame'];
  const original = names.map((n) => view[n]);
  view.ResizeObserver = Model;
  view.requestAnimationFrame = (run: (time: number) => void) => {
    ids += 1;
    // Only a bar asks for a frame from `observeBarBoxes`. The grid keeps its own frames.
    if (fault === 'early' && new Error().stack?.includes('observeBarBoxes')) run(0);
    else frames.set(ids, run);
    return ids;
  };
  view.cancelAnimationFrame = (id: number) => {
    if (fault !== 'keepFrame') frames.delete(id);
  };

  let undelivered = 0;
  /** Run one frame. Returns whether it ran or delivered anything. */
  async function frame(): Promise<boolean> {
    const due = [...frames.values()];
    frames.clear();
    for (const run of due) run(performance.now());
    await microtasks();
    let busy = due.length > 0;
    for (let above = -1; ;) {
      const round = [...observers].map((o) => ({
        o,
        boxes: o.waiting().filter((el) => depth(el) > above),
      }));
      const told = round.flatMap((r) => r.boxes);
      if (told.length === 0) break;
      busy = true;
      above = Math.min(...told.map(depth));
      for (const { o, boxes } of round) {
        const live = boxes.filter((el) => o.seen.has(el));
        for (const el of live) o.seen.set(el, widthOf(el));
        if (live.length === 0) continue;
        o.run([], o as unknown as ResizeObserver);
        await microtasks();
      }
    }
    undelivered += [...observers].flatMap((o) => o.waiting()).length;
    // An adapter that renders in a task renders after the frame.
    await sleep(5);
    return busy;
  }

  return {
    frame,
    /** Run frames until three in a row do nothing. Returns the undelivered boxes of all. */
    async settle(): Promise<number | 'unsettled'> {
      undelivered = 0;
      for (let i = 0, quiet = 0; i < 80; i++) {
        quiet = (await frame()) ? 0 : quiet + 1;
        if (quiet === 3) return undelivered;
      }
      return 'unsettled';
    },
    resize(next: number) {
      width = next;
    },
    /** Give the item at `index` another width, as when its font loads. */
    resizeItem(index: number, next: number) {
      const name = nameOf(items()[index] ?? document.body);
      if (name === null) throw new Error('no item');
      special.set(name, next);
    },
    items: () => items().length,
    more: () => !!box()?.querySelector(MORE[bar]),
    /** The watches of a box of a bar that are live now. Two watches of one box count as two. */
    watched: () => [...observers].flatMap((o) => [...o.seen.keys()].filter(ofBar)).length,
    /** The boxes of a bar that a size observer started to watch since the start. */
    started: () => watches,
    restore() {
      names.forEach((n, i) => (view[n] = original[i]));
      if (clientWidth) Object.defineProperty(proto, 'clientWidth', clientWidth);
      else Reflect.deleteProperty(proto, 'clientWidth');
      if (rect) Object.defineProperty(proto, 'getBoundingClientRect', rect);
      else Reflect.deleteProperty(proto, 'getBoundingClientRect');
    },
  };
}
export type Page = ReturnType<typeof installPage>;
