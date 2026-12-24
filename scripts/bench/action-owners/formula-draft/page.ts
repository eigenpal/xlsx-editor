// A model of the parts of a browser page that an open formula edit reads, over the global DOM of
// the probe process, which has no layout: the size of the grid, the place of the formula bar's
// field, a width for each letter of the marked text, and typing with an undo step of the field.
// It also counts one kind of listener (`listeners.ts`), with the faults of the harness.

import type { Fault } from './cases.ts';
import { watchListeners, type Watched } from './listeners.ts';

const FIELD = 'textarea.xlsx-cell-content';
/** The size of the grid, and the width of a letter and the height of a line, in CSS pixels. */
const GRID = { clientWidth: 900, clientHeight: 400 };
export const LETTER = 10;
export const LINE = 20;

export function installPage(fault: Fault | null, watched: Watched) {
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

  // ---------------------------------------------------------------- the layout
  let top = 100;
  let reads = 0;
  let measured = 0;
  const box = (left: number, y: number, width: number, height: number) =>
    new DOMRect(left, y, width, height);
  for (const [key, size] of Object.entries(GRID))
    put(HTMLElement.prototype, key, {
      get(this: HTMLElement) {
        return this.classList.contains('xlsx-scroller') ? size : 0;
      },
    });
  const boxOf = Element.prototype.getBoundingClientRect;
  put(Element.prototype, 'getBoundingClientRect', {
    writable: true,
    value(this: Element) {
      if (this.matches(FIELD)) {
        measured += 1;
        return box(100, top, 300, LINE);
      }
      if (!this.classList.contains('xlsx-formula-ink-view')) return boxOf.call(this);
      return box(0, 0, 100 * LETTER, LINE);
    },
  });
  put(Element.prototype, 'getClientRects', {
    writable: true,
    value(this: Element) {
      if (!this.classList.contains('xlsx-formula-ink-mark')) return [];
      reads += 1;
      let start = 0;
      for (let at = this.previousSibling; at; at = at.previousSibling)
        start += at.textContent?.length ?? 0;
      return [box(start * LETTER, 0, (this.textContent?.length ?? 0) * LETTER, LINE)];
    },
  });

  // ---------------------------------------------------------------- the typing
  const setValue = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!;
  const input = (el: HTMLTextAreaElement, inputType: string) =>
    el.dispatchEvent(new InputEvent('input', { bubbles: true, composed: true, inputType }));
  /** Put `text` over the selection, past the value that a framework tracks on the element. */
  const insert = (el: HTMLTextAreaElement, text: string) => {
    const { value, selectionStart: from, selectionEnd: to } = el;
    setValue.call(el, value.slice(0, from) + text + value.slice(to));
    el.setSelectionRange(from + text.length, from + text.length);
    input(el, 'insertText');
  };
  put(document, 'execCommand', {
    writable: true,
    value: (command: string, _ui: boolean, text: string) => {
      const el = document.activeElement;
      if (command !== 'insertText' || !(el instanceof HTMLTextAreaElement) || el.readOnly)
        return false;
      insert(el, text);
      return true;
    },
  });

  const listeners = watchListeners(document, watched, fault);
  undo.push(listeners.restore);

  /** Whether the last event reached the document: nothing on its way stopped it. */
  let reached = false;
  const arrive = () => void (reached = true);
  const SENT = ['pointerdown', 'mousedown', 'dblclick', 'keydown'] as const;
  for (const type of SENT) document.addEventListener(type, arrive);
  undo.push(() => {
    for (const type of SENT) document.removeEventListener(type, arrive);
  });

  return {
    /** Send `event`. Whether a listener took its default action, and whether it reached the page. */
    send(target: EventTarget, event: Event) {
      reached = false;
      target.dispatchEvent(event);
      return { taken: event.defaultPrevented, reached };
    },
    insert,
    /** The browser's own undo of the field, back to `text`. */
    undoTo(el: HTMLTextAreaElement, text: string) {
      setValue.call(el, text);
      el.setSelectionRange(text.length, text.length);
      input(el, 'historyUndo');
    },
    /** Move the formula bar in the window. */
    moveField: (to: number) => void (top = to),
    /** The live listeners of the watched kind, and how often one of them ran. */
    live: listeners.live,
    heard: listeners.heard,
    /** How often the boxes of a mark, and the box of the field, were read. */
    markReads: () => reads,
    fieldReads: () => measured,
    restore() {
      for (const run of undo.reverse()) run();
    },
  };
}
export type Page = ReturnType<typeof installPage>;
