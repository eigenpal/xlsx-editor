// The height of the formula bar's content field: one row, or several rows with the text wrapped.
//
// THE CONTROL is one element after the text area, which each adapter renders in the box of the
// field: a `separator` with a value, as WAI-ARIA has it for a movable border. It holds the lower
// border of the box, which a pointer drags, and a visible mark at the end of the first row, which a
// press toggles and a drag moves too. With the keyboard on it, the arrow keys set the rows, Home and
// End go to the limits, Enter and Space toggle, and Escape goes back to the edit or the grid.
//
// THE KEYS of the field are Control with Down to show more rows and Control with Up to show one.
// The draft of an open formula takes its keys first (`formula-draft.ts`), so after a pick they move
// the picked reference to the edge of the data, and while an input method composes they are its own.
//
// A DRAG shows each new height at once, over the grid: the bar keeps its room until the release, so
// the grid does not lay out again, and a drag that Escape or the browser cancels leaves its scroll
// as it was. The press reads the sizes once; each move after it is arithmetic. No press here takes
// the keyboard, so the text, its caret, its selection and an open edit stay.
//
// THE LIMIT leaves at least half of the grid, and never less than `GRID_ROOM`. A window that gets
// smaller shows fewer rows, and the rows that the user chose come back with the room.
//
// The rows belong to the view of one editor: no file holds them. The standard does not say how an
// editor shows a formula (`x:f`), so `__tests__/formula-height.test.ts` holds these rules.

import { editingOf } from './editing-registry.ts';
import { TALL, focused, isTall, keepScroll, showCaret, take } from './formula-field.ts';
import { capturePointer, listener } from './grid-surface.ts';
import { windowScale } from './host-frame.ts';
import { hostTimers, hostWindowOf } from './host-realm.ts';

/** The height of one more row, in layout pixels: the line of a tall field in `editor.css`. */
export const ROW_PX = 20;
/** The rows of the first expansion. */
export const FIRST_ROWS = 5;
/** The least height that the grid keeps beside a tall field, in layout pixels. */
export const GRID_ROOM = 120;
/** A press that moves less than this, in window pixels, is no drag. */
const SLOP = 3;

/** The attribute of a bar while a drag shows another height, and its lengths (`editor.css`). */
const SIZING = 'data-sizing';
const ROWS = '--xlsx-formula-rows';
const HOLD = '--xlsx-formula-hold';

/** The most rows of a field above a grid that is `room` layout pixels high beside one row. */
export const mostRows = (room: number): number =>
  1 + Math.max(0, Math.floor(Math.min(room / 2, room - GRID_ROOM) / ROW_PX));

/** What the user chose for the bars of one editor. */
interface Choice {
  tall: boolean;
  rows: number;
}
const choices = new WeakMap<object, Choice>();

interface Drag {
  readonly id: number;
  readonly from: number;
  /** Window pixels for one row. */
  readonly step: number;
  /** The rows and the scroll at the press. */
  readonly rows: number;
  readonly top: number;
  readonly left: number;
  moved: boolean;
  readonly off: () => void;
}

/** The part of a key event that `stepFormulaHeight` reads. @internal */
export interface FormulaHeightKey {
  readonly key: string;
  readonly ctrlKey: boolean;
  readonly metaKey: boolean;
  readonly altKey: boolean;
  readonly shiftKey: boolean;
  preventDefault(): void;
}

/** The control of one content field. */
class FormulaHeight {
  readonly #editor: object;
  readonly #handle: HTMLElement;
  readonly #choice: Choice;
  readonly #offs: (() => void)[] = [];
  readonly #timers = hostTimers(() => this.#handle);
  #words: (rows: number) => string = String;
  /** The rows that show, and the most rows at the last read of the room. */
  #rows = 1;
  #most = FIRST_ROWS;
  #drag: Drag | null = null;
  /** Whether the last press was on the mark, or of a pointer that has no double click. */
  #toggles = false;
  #sizes: ResizeObserver | null = null;
  /** The grid whose size `#sizes` follows. */
  #seen: HTMLElement | null = null;
  /** The click that ends a drag toggles nothing. */
  #dragged = false;

  constructor(editor: object, handle: HTMLElement) {
    this.#editor = editor;
    this.#handle = handle;
    const choice = choices.get(editor) ?? { tall: false, rows: FIRST_ROWS };
    choices.set(editor, choice);
    this.#choice = choice;
    const on = listener(this.#offs);
    on(handle, 'pointerdown', (e) => this.#down(e));
    on(handle, 'pointermove', (e) => this.#move(e));
    on(handle, 'pointerup', (e) => this.#up(e));
    on(handle, 'pointercancel', (e) => this.#lost(e));
    on(handle, 'lostpointercapture', (e) => this.#lost(e));
    on(handle, 'click', (e) => this.#click(e));
    on(handle, 'keydown', (e) => this.#key(e));
    this.#follow();
    this.#most = Math.max(FIRST_ROWS, choice.rows);
    if (choice.tall) this.#most = this.#measure();
    this.#show(this.#chosen);
  }

  get #box(): HTMLElement | null {
    return this.#handle.parentElement;
  }

  get #field(): HTMLTextAreaElement | null {
    return this.#box?.querySelector('textarea') ?? null;
  }

  get #surface(): HTMLElement | null {
    return (
      this.#handle.closest('.xlsx-editor')?.querySelector<HTMLElement>('.xlsx-surface') ?? null
    );
  }

  /** The rows to show for the choice of the user in the room of now. */
  get #chosen(): number {
    return this.#choice.tall ? Math.max(1, Math.min(this.#choice.rows, this.#most)) : 1;
  }

  /** The most rows that fit. A bar with no grid beside it keeps the last limit. */
  #measure(): number {
    const height = this.#surface?.clientHeight ?? 0;
    return height > 0 ? mostRows(height + (this.#rows - 1) * ROW_PX) : this.#most;
  }

  /**
   * Follow the size of the editor and of the grid that shows. An adapter can make the control before
   * it stands in the editor, and attach a grid after it, so each `describe` tries again.
   */
  #follow(): void {
    this.#sizes ??= this.#observer();
    if (!this.#sizes || this.#seen?.isConnected) return;
    if (this.#seen) this.#sizes.unobserve(this.#seen);
    this.#seen = this.#surface;
    if (this.#seen) this.#sizes.observe(this.#seen);
  }

  #observer(): ResizeObserver | null {
    const root = this.#handle.closest('.xlsx-editor');
    const Sizes = hostWindowOf(this.#handle).ResizeObserver;
    if (!root || typeof Sizes !== 'function') return null;
    let frame: number | null = null;
    const sizes = new Sizes(() => {
      this.#follow();
      // Another height in this callback would change an observed size again in the same frame.
      frame ??= this.#timers.requestAnimationFrame(() => {
        frame = null;
        this.#fit();
      });
    });
    sizes.observe(root);
    this.#offs.push(() => {
      sizes.disconnect();
      this.#timers.cancelAnimationFrame(frame);
    });
    return sizes;
  }

  /** Show the chosen rows in a room that changed. A drag keeps the limit of its press. */
  #fit(): void {
    if (this.#drag) return;
    const most = this.#measure();
    if (most === this.#most) return;
    this.#most = most;
    const rows = this.#chosen;
    const changed = rows !== this.#rows;
    this.#show(rows);
    if (changed) this.#reveal();
  }

  /** Say the rows with `words`, in the language of now. */
  describe(words: (rows: number) => string): void {
    this.#words = words;
    this.#follow();
    this.#tell();
  }

  #tell(): void {
    const set = (name: string, value: string): void => {
      if (this.#handle.getAttribute(name) !== value) this.#handle.setAttribute(name, value);
    };
    set('aria-valuemin', '1');
    set('aria-valuemax', String(Math.max(this.#most, this.#rows)));
    set('aria-valuenow', String(this.#rows));
    set('aria-valuetext', this.#words(this.#rows));
    set('aria-disabled', String(this.#most < 2));
  }

  /** Show `rows` rows. */
  #show(rows: number): void {
    const box = this.#box;
    this.#rows = rows;
    if (box) {
      box.toggleAttribute(TALL, rows > 1);
      if (rows > 1) box.style.setProperty(ROWS, String(rows));
      else box.style.removeProperty(ROWS);
    }
    this.#tell();
  }

  /** Show the caret of the field again after a new height, or the start of a text with no caret. */
  #reveal(): void {
    const field = this.#field;
    if (!field) return;
    const edits = editingOf(this.#editor);
    if (field.hasAttribute('data-stands-in') && edits?.input) showCaret(field, edits.input, true);
    else if (focused(field) || (edits?.editing && focused(this.#handle)))
      showCaret(field, field, true);
    else {
      field.scrollTop = 0;
      field.scrollLeft = 0;
    }
  }

  /** Show `rows` rows and keep them as the choice of the user. One row keeps the last height. */
  #choose(rows: number): void {
    const next = Math.max(1, Math.min(rows, this.#most));
    this.#choice.tall = next > 1;
    if (next > 1) this.#choice.rows = next;
    if (next === this.#rows) return this.#tell();
    this.#show(next);
    this.#reveal();
  }

  /** Show several rows, as many as the last time, or one row, also when a larger room comes back. */
  expand(tall: boolean): void {
    if (this.#drag || (tall && this.#rows > 1)) return;
    if (tall) this.#most = this.#measure();
    this.#choose(tall ? this.#choice.rows : 1);
  }

  #down(e: PointerEvent): void {
    // The capture makes the control the target of the click, so the press keeps where it was.
    this.#toggles = e.target !== this.#handle || e.pointerType !== 'mouse';
    this.#dragged = false;
    if (this.#drag || !e.isPrimary || e.button !== 0) return;
    const [handle, field] = [this.#handle, this.#field];
    this.#most = this.#measure();
    this.#tell();
    if (!field || this.#most < 2) return;
    const doc = handle.ownerDocument;
    const onKey = (k: KeyboardEvent): void => {
      if (k.key !== 'Escape') return;
      take(k);
      this.#end(false);
    };
    doc.addEventListener('keydown', onKey, true);
    this.#drag = {
      id: e.pointerId,
      from: e.clientY,
      step: ROW_PX * windowScale(field).y,
      rows: this.#rows,
      top: field.scrollTop,
      left: field.scrollLeft,
      moved: false,
      off: () => doc.removeEventListener('keydown', onKey, true),
    };
    capturePointer(handle, e.pointerId);
  }

  #move(e: PointerEvent): void {
    const drag = this.#drag;
    if (!drag || e.pointerId !== drag.id) return;
    const by = e.clientY - drag.from;
    if (!drag.moved && Math.abs(by) <= SLOP) return;
    const bar = this.#bar;
    if (!drag.moved) bar?.toggleAttribute(SIZING, true);
    drag.moved = true;
    const rows = Math.max(1, Math.min(drag.rows + Math.round(by / drag.step), this.#most));
    if (rows === this.#rows) return;
    // The bar keeps the room of the press: the grid stays where it is until the release.
    bar?.style.setProperty(HOLD, `${(drag.rows - rows) * ROW_PX}px`);
    this.#show(rows);
    this.#reveal();
  }

  get #bar(): HTMLElement | null {
    return this.#handle.closest<HTMLElement>('.xlsx-formula-bar');
  }

  #up(e: PointerEvent): void {
    if (e.pointerId === this.#drag?.id) this.#end(true);
  }

  #lost(e: PointerEvent): void {
    if (e.pointerId === this.#drag?.id) this.#end(false);
  }

  /** End the drag, and keep its height or go back to the height and the scroll of the press. */
  #end(keep: boolean): void {
    const drag = this.#drag;
    if (!drag) return;
    this.#drag = null;
    drag.off();
    this.#dragged = drag.moved || !keep;
    const bar = this.#bar;
    bar?.removeAttribute(SIZING);
    bar?.style.removeProperty(HOLD);
    if (!drag.moved) return;
    if (keep) return this.#choose(this.#rows);
    const field = this.#field;
    this.#show(drag.rows);
    if (!field) return;
    field.scrollTop = drag.top;
    field.scrollLeft = drag.left;
    if (isTall(field)) keepScroll(field);
  }

  /**
   * A click on the mark toggles the height. The border is close to the text, so a mouse must click
   * it twice. A click of assistive technology counts no clicks.
   */
  #click(e: MouseEvent): void {
    const dragged = this.#dragged && e.detail > 0;
    this.#dragged = false;
    if (dragged) return;
    if (this.#toggles || e.detail % 2 === 0) this.expand(this.#rows < 2);
  }

  #key(e: KeyboardEvent): void {
    if (e.ctrlKey || e.metaKey || e.altKey || e.shiftKey || this.#drag) return;
    if (e.key === 'Escape') {
      take(e);
      const editing = editingOf(this.#editor)?.editing;
      if (editing) this.#field?.focus({ preventScroll: true });
      else (this.#editor as { focus?: () => void }).focus?.();
      return;
    }
    const to = {
      ArrowDown: () => this.#rows + 1,
      ArrowUp: () => this.#rows - 1,
      Home: () => 1,
      End: () => this.#most,
      Enter: () => (this.#rows > 1 ? 1 : this.#choice.rows),
      ' ': () => (this.#rows > 1 ? 1 : this.#choice.rows),
    }[e.key];
    if (!to) return;
    take(e);
    this.#most = this.#measure();
    this.#choose(to());
  }

  destroy(): void {
    this.#end(false);
    for (const off of this.#offs) off();
  }
}

const controls = new WeakMap<HTMLElement, FormulaHeight>();

/**
 * Make `next` the control of the height of the content field beside it, in place of `last`. For the
 * adapters: give the element at each mount, and null at its unmount. @internal
 */
export function bindFormulaHeight(
  editor: object | null | undefined,
  last: HTMLElement | null,
  next: HTMLElement | null
): void {
  if (last) {
    controls.get(last)?.destroy();
    controls.delete(last);
  }
  if (editor && next) controls.set(next, new FormulaHeight(editor, next));
}

/** Say the shown rows to assistive technology with `words`, after each render. @internal */
export function describeFormulaHeight(
  control: HTMLElement | null,
  words: (rows: number) => string
): void {
  if (control) controls.get(control)?.describe(words);
}

/**
 * Control with Down shows more rows of the content field, and Control with Up shows one. True when
 * the key was one of them. Call it for a key that no composition and no open pick took. @internal
 */
export function stepFormulaHeight(e: FormulaHeightKey, control: HTMLElement | null): boolean {
  const down = e.key === 'ArrowDown';
  if (!e.ctrlKey || e.metaKey || e.altKey || e.shiftKey || !(down || e.key === 'ArrowUp'))
    return false;
  const height = control && controls.get(control);
  if (!height) return false;
  e.preventDefault();
  height.expand(down);
  return true;
}
