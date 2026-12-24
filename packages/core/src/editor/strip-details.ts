// The full text of the messages in the status strip. Directly below the grid, where the default
// layouts have it, the strip keeps one height, also while it is empty: one line, or two in a narrow
// editor (`editor.css`). So a message that comes, changes, or goes never changes the height of the
// grid. The grid then has no reason to scroll, and a click after an entry is on the cell that the
// user aimed at, also in the last visible row.
//
// A text that does not fit is cut at the end of the strip, and a second message can show its short
// text. A warning about old results or the connection (`data-pinned`) always keeps a place in the
// strip, also beside a long refusal: when a text is cut, it shows its short text there. When every
// text fits beside the button, it keeps its full text, also beside another short one
// (`data-cut="short"`).
//
// The strip then shows a button. It opens the full texts over the grid, from the strip up, and the
// grid keeps its height and its scroll. The user opened them, so they cover no cell by surprise.
// They never cover the active cell or its open cell editor: they end above that cell, or get shorter
// and scroll. A press or a key outside them, a scroll of the page or the grid, or Escape closes
// them, and a press on a cell still selects that cell. A press on the button, or on the empty strip,
// leaves the keyboard on the grid. F6 reaches the button (`chrome-focus.ts`), also from a refused
// cell edit.
//
// A strip at another place, such as above the grid in a layout of a host, takes the height of its
// messages and shows each one in full. It never needs the button.
//
// The adapters render the button (`StatusMessage`), hidden. This module alone changes `hidden` and
// `aria-expanded` on it, and `data-cut`, `data-open`, and the inline style on the strip. It reads
// the layout of the messages only, never of the cells, and only when a message or the size of the
// grid changes. The standard does not describe a status message: `strip-details.test.ts` and
// `scripts/verify-demo-status-strip.ts` hold this rule.

import { keepGridFocus } from './chrome-focus.ts';
import { focusSurface, type listener } from './grid-surface.ts';
import { visibleArea, windowScale } from './host-frame.ts';
import { hostDocumentOf, hostWindowOf, isElementNode } from './host-realm.ts';
import {
  listenForOutsidePress,
  listenForPopupEscape,
  listenForPopupFocusLeave,
} from './popup-escape.ts';

/** A vertical span, in window pixels. */
interface Span {
  readonly top: number;
  readonly bottom: number;
}

/** The strip that keeps its height: `editor.css` has the same selector. */
const KEPT = '.xlsx-canvas ~ .xlsx-status-strip';
const MORE = '.xlsx-status-more';
/** The keys that are a modifier alone. They do nothing to the grid. */
const MODIFIERS = new Set(['Shift', 'Control', 'Alt', 'AltGraph', 'Meta', 'CapsLock']);

/**
 * Where the full texts end, and how high they are, in window pixels. `height` is what they need,
 * `room` goes from the top of the grid to the end of the strip, and `cell` is the active cell or its
 * open cell editor.
 */
export function detailsPlace(
  height: number,
  room: Span,
  cell: Span | null
): { readonly bottom: number; readonly height: number } {
  const size = Math.min(height, room.bottom - room.top);
  if (
    !cell ||
    cell.bottom <= room.bottom - size ||
    cell.top >= room.bottom ||
    cell.bottom <= room.top
  )
    return { bottom: room.bottom, height: size };
  const under = room.bottom - cell.bottom;
  const over = cell.top - room.top;
  return over >= size || over > under
    ? { bottom: cell.top, height: Math.min(size, over) }
    : { bottom: room.bottom, height: Math.min(size, under) };
}

/**
 * Marks a closed strip with `data-cut` when a shown message is cut or shows its short text, and
 * says whether it did. The value is `short` when no text is cut, also beside the button.
 * `scripts/verify-status-notices.ts` runs this function in a page, so it uses no name of the module.
 */
export function markCut(strip: HTMLElement): boolean {
  const cutOff = (el: HTMLElement): boolean =>
    el.scrollHeight > el.clientHeight + 1 || el.scrollWidth > el.clientWidth + 1;
  const messages = strip.querySelectorAll<HTMLElement>('.xlsx-refusal, .xlsx-notice');
  const shown = [...messages].filter((el) => el.textContent !== '');
  const anyCut = (): boolean => shown.length > 0 && (cutOff(strip) || shown.some(cutOff));
  // The button takes room only when a message is cut without it.
  strip.removeAttribute('data-cut');
  const cut = anyCut();
  if (!cut && !shown.some((el) => el.hasAttribute('data-short'))) return false;
  // The mark makes the room of the button, so the texts are measured again with it.
  strip.setAttribute('data-cut', cut ? '' : 'short');
  if (!cut && anyCut()) strip.setAttribute('data-cut', '');
  return true;
}

/** The button of one strip, and its open texts. */
class StripDetails {
  /** Ends the listeners of the open texts. */
  #shut: (() => void) | null = null;
  readonly #changes: MutationObserver | null;

  constructor(
    readonly strip: HTMLElement,
    private readonly canvas: HTMLElement,
    private readonly scroller: HTMLElement,
    private readonly input: () => HTMLTextAreaElement | null,
    private readonly onOpen?: () => void
  ) {
    const { MutationObserver: Changes } = hostWindowOf(strip);
    this.#changes = typeof Changes === 'function' ? new Changes(() => this.check()) : null;
    this.#changes?.observe(strip, {
      childList: true,
      characterData: true,
      subtree: true,
      // A refusal over the grid shows in full (`refusal-lift.ts`), and back in the strip it can be cut.
      attributeFilter: ['data-short', 'data-lifted'],
    });
    this.check();
  }

  get #more(): HTMLElement | null {
    return this.strip.querySelector<HTMLElement>(MORE);
  }

  /** Show the button when a message is cut, and place open texts again. */
  check(): void {
    const more = this.#more;
    if (!more) return this.close();
    const { strip } = this;
    const open = this.#shut !== null;
    if (open) this.#fold();
    const cut = markCut(strip);
    if (!cut) {
      this.close();
      // The keyboard never stays on a button that goes.
      const root = more.getRootNode() as Document | ShadowRoot;
      if (root.activeElement === more) focusSurface(this.input() ?? this.scroller);
    }
    if (more.hidden === cut) more.hidden = !cut;
    if (open && cut) this.#unfold();
  }

  toggle(): void {
    if (this.#shut) this.close();
    else this.#open();
  }

  close(): void {
    if (!this.#shut) return;
    this.#shut();
    this.#shut = null;
    this.#fold();
    this.#more?.setAttribute('aria-expanded', 'false');
  }

  dispose(): void {
    this.close();
    this.#changes?.disconnect();
  }

  #open(): void {
    this.onOpen?.();
    const { strip } = this;
    const doc = hostDocumentOf(strip);
    const inside = (node: EventTarget | null) => isElementNode(node) && strip.contains(node);
    const close = () => this.close();
    // The active cell can move under the texts with the next key, and with a scroll.
    const onKey = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape' && !MODIFIERS.has(e.key) && !inside(e.target)) close();
    };
    const onScroll = (e: Event): void => {
      if (!inside(e.target)) close();
    };
    doc.addEventListener('keydown', onKey, true);
    doc.addEventListener('scroll', onScroll, { capture: true, passive: true });
    const contains = (node: Node): boolean => strip.contains(node);
    const ends = [
      listenForOutsidePress({ popup: strip, close }),
      listenForPopupEscape({ popup: strip, contains, close }),
      listenForPopupFocusLeave({ popup: strip, contains, close }),
    ];
    this.#shut = () => {
      doc.removeEventListener('keydown', onKey, true);
      doc.removeEventListener('scroll', onScroll, { capture: true });
      for (const end of ends) end();
    };
    this.#unfold();
    this.#more?.setAttribute('aria-expanded', 'true');
  }

  /** The strip goes back to its own height and place. */
  #fold(): void {
    const { strip } = this;
    strip.removeAttribute('data-open');
    for (const name of ['height', 'margin-top', 'top', 'overflow-y'])
      strip.style.removeProperty(name);
    strip.scrollTop = 0;
  }

  /**
   * The strip grows up over the grid. A negative margin takes back what it grows, so it keeps its
   * place in the layout, and the grid keeps its height.
   */
  #unfold(): void {
    const { strip } = this;
    const kept = strip.offsetHeight;
    const scale = windowScale(strip).y;
    const { bottom } = strip.getBoundingClientRect();
    strip.setAttribute('data-open', '');
    const need = strip.scrollHeight + (strip.offsetHeight - strip.clientHeight);
    const top = Math.max(visibleArea(strip).top, this.canvas.getBoundingClientRect().top);
    const place = detailsPlace(need * scale, { top, bottom }, this.#cell());
    const height = place.height / scale;
    strip.style.height = `${height}px`;
    strip.style.marginTop = `${kept - height}px`;
    if (place.bottom !== bottom) strip.style.top = `${(place.bottom - bottom) / scale}px`;
    if (height < need) strip.style.overflowY = 'auto';
  }

  /** The active cell as the grid shows it, or its open cell editor. */
  #cell(): Span | null {
    const input = this.input();
    const seen = input && !input.hidden && !input.hasAttribute('data-offscreen') ? [input] : [];
    const boxes = [...seen, ...this.canvas.querySelectorAll('.xlsx-active-cell')].map((el) =>
      el.getBoundingClientRect()
    );
    if (boxes.length === 0) return null;
    return {
      top: Math.min(...boxes.map((b) => b.top)),
      bottom: Math.max(...boxes.map((b) => b.bottom)),
    };
  }
}

/**
 * Keep the messages of the strip directly below the grid of `scroller` readable, until `cleanups`
 * run. `input` is the cell editor's input, when one is open.
 */
export function bindStripDetails(
  on: ReturnType<typeof listener>,
  cleanups: (() => void)[],
  scroller: HTMLElement,
  input: () => HTMLTextAreaElement | null,
  onOpen?: () => void
): void {
  const canvas = scroller.closest<HTMLElement>('.xlsx-canvas');
  const box = canvas?.parentElement;
  if (!canvas || !box) return;
  let details: StripDetails | null = null;
  // The adapter mounts the strip when a workbook is ready, and takes it out when it closes. The grid
  // then shows or hides, so its size changes too.
  const look = (): void => {
    const strip = [...box.children].find((el) => el.matches(KEPT)) as HTMLElement | undefined;
    if (details?.strip === strip) return;
    details?.dispose();
    details = strip ? new StripDetails(strip, canvas, scroller, input, onOpen) : null;
  };
  const win = hostWindowOf(canvas);
  const siblings =
    typeof win.MutationObserver === 'function' ? new win.MutationObserver(look) : null;
  siblings?.observe(box, { childList: true });
  // The strip is as wide as the grid. Its own size does not count: open texts change it.
  const sizes =
    typeof win.ResizeObserver === 'function'
      ? new win.ResizeObserver(() => {
          look();
          details?.check();
        })
      : null;
  sizes?.observe(canvas);
  look();
  const isMore = (e: MouseEvent): boolean =>
    isElementNode(e.target) && !!details?.strip.contains(e.target.closest(MORE));
  on(box, 'mousedown', (e) => {
    // The empty strip is no message: a press on it leaves the keyboard where it is.
    if (isMore(e) || (details && e.target === details.strip)) keepGridFocus(e);
  });
  on(box, 'click', (e) => {
    if (isMore(e)) details?.toggle();
  });
  cleanups.push(() => {
    siblings?.disconnect();
    sizes?.disconnect();
    details?.dispose();
    details = null;
  });
}
