// A model of the parts of a browser page that the content field reads, over the global DOM of the
// probe process, which has no layout. The field has a fixed line height, width and padding, and
// each letter has one width. `dir="auto"` takes the direction of the first letter, as in a
// browser. The model also counts the `selectionchange` listeners that the formula bar adds to the
// document and their calls, and holds the faults of the harness (`cases.ts`).

import { LETTER, LINE, PAD, WIDTH, type Fault, type Place } from './cases.ts';

const FIELD = 'textarea.xlsx-cell-content';
const RIGHT_TO_LEFT = /^[^A-Za-z]*[\u0591-\u07ff]/;

type Listener = (event: Event) => void;

/**
 * Whether the formula bar of an adapter itself adds a listener now. The engine adds others for the
 * same field (`formula-draft.ts`), which are not the subject of these checks.
 */
const byBar = (): boolean => {
  const frames = (new Error().stack ?? '').split('\n').slice(1);
  return /[\\/]FormulaBar\.tsx/.test(frames.find((frame) => !frame.includes('page.ts')) ?? '');
};

/** Install the model. `deaf` is the type of the event that the fault `deaf` keeps from the bar. */
export function installPage(fault: Fault | null, deaf: string) {
  const view = document.defaultView as unknown as Window & typeof globalThis;
  const undo: (() => void)[] = [];
  /** Put `next` over the property `key` of `on`, and remember what was there. */
  const put = (on: object, key: string, next: PropertyDescriptor) => {
    const own = Object.getOwnPropertyDescriptor(on, key);
    Object.defineProperty(on, key, { configurable: true, ...next });
    undo.push(() => {
      if (own) Object.defineProperty(on, key, own);
      else Reflect.deleteProperty(on, key);
    });
  };

  // The style and the width of the field. The document sets no style of its own here.
  const styleOf = view.getComputedStyle;
  put(view, 'getComputedStyle', {
    writable: true,
    value: (el: Element, pseudo?: string | null) => {
      const style = styleOf.call(view, el, pseudo);
      if (!el.matches(FIELD)) return style;
      const auto = el.getAttribute('dir') === 'auto';
      const rtl = fault !== 'ltr' && auto && RIGHT_TO_LEFT.test((el as HTMLTextAreaElement).value);
      const own: Record<string, string> = {
        lineHeight: `${LINE}px`,
        paddingLeft: `${PAD}px`,
        paddingRight: `${PAD}px`,
        direction: rtl ? 'rtl' : 'ltr',
        font: '13px sans-serif',
      };
      return new Proxy(style, {
        get(target, key) {
          if (typeof key === 'string' && key in own) return own[key];
          const value: unknown = Reflect.get(target, key, target);
          return typeof value === 'function' ? value.bind(target) : value;
        },
      });
    },
  });
  put(view.HTMLTextAreaElement.prototype, 'clientWidth', {
    get(this: HTMLElement) {
      return this.matches(FIELD) ? WIDTH : 0;
    },
  });
  // The field scrolls to its longest line, with the padding on both sides of it.
  put(view.HTMLTextAreaElement.prototype, 'scrollWidth', {
    get(this: HTMLTextAreaElement) {
      if (!this.matches(FIELD)) return 0;
      const longest = Math.max(...this.value.split('\n').map((line) => line.length));
      return Math.max(WIDTH, longest * LETTER + 2 * PAD);
    },
  });
  // The field measures its text with a canvas that never gets a size. The grid gives each canvas
  // a size before it paints, and this document has no context for it.
  const contextOf = view.HTMLCanvasElement.prototype.getContext;
  put(view.HTMLCanvasElement.prototype, 'getContext', {
    writable: true,
    value(this: HTMLCanvasElement, ...args: [string]) {
      if (this.hasAttribute('width')) return contextOf.apply(this, args as never);
      return { font: '', measureText: (text: string) => ({ width: text.length * LETTER }) };
    },
  });

  // The focus. The probe reads it past the fault.
  const active = Object.getOwnPropertyDescriptor(view.ShadowRoot.prototype, 'activeElement')!;
  if (fault === 'hostFocus') put(view.ShadowRoot.prototype, 'activeElement', { get: () => null });
  const focusedIn = (root: Node): Element | null =>
    root instanceof view.ShadowRoot
      ? (active.get!.call(root) as Element | null)
      : document.activeElement;

  // The `selectionchange` listeners of the document that the bar adds.
  const kept = new Map<Listener, Listener>();
  let calls = 0;
  const add = document.addEventListener.bind(document);
  const remove = document.removeEventListener.bind(document);
  put(document, 'addEventListener', {
    writable: true,
    value: (type: string, run: Listener, options?: AddEventListenerOptions) => {
      if (type !== 'selectionchange' || !byBar()) return add(type, run, options);
      if (kept.has(run)) return;
      const heard: Listener = (event) => {
        calls += 1;
        run(event);
      };
      kept.set(run, heard);
      add(type, heard, options);
    },
  });
  put(document, 'removeEventListener', {
    writable: true,
    value: (type: string, run: Listener, options?: EventListenerOptions) => {
      if (type !== 'selectionchange') return remove(type, run, options);
      const heard = kept.get(run);
      if (!heard) return remove(type, run, options);
      if (fault === 'keep') return;
      kept.delete(run);
      remove(type, heard, options);
    },
  });
  undo.push(() => {
    for (const heard of kept.values()) remove('selectionchange', heard);
    kept.clear();
  });

  if (fault === 'deaf') {
    const stop = (event: Event) => event.stopImmediatePropagation();
    view.addEventListener(deaf, stop, true);
    undo.push(() => view.removeEventListener(deaf, stop, true));
  }

  return {
    /** Send a mouse event to `el`. It crosses a shadow root, as the event of a real press does. */
    mouse(type: 'mousedown' | 'mouseup', el: Element, init: MouseEventInit = {}) {
      el.dispatchEvent(
        new view.MouseEvent(type, { bubbles: true, cancelable: true, composed: true, ...init })
      );
    },
    /** Tell the document that a selection changed. Returns the calls of the bar's listeners. */
    selectionChange(): number {
      const before = calls;
      document.dispatchEvent(new view.Event('selectionchange'));
      return calls - before;
    },
    /** The live `selectionchange` listeners of the bar. */
    listening: () => kept.size,
    place(field: HTMLTextAreaElement): Place {
      return {
        keyboard: focusedIn(field.getRootNode()) === field,
        caret: [
          field.selectionStart,
          field.selectionEnd,
          field.selectionDirection as Place['caret'][2],
        ],
        top: field.scrollTop,
        left: field.scrollLeft,
        readOnly: field.readOnly,
      };
    },
    restore() {
      for (const run of undo.reverse()) run();
    },
  };
}
export type Page = ReturnType<typeof installPage>;
