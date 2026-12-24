// The popup of a formula that the user types: the list of function names that complete the text,
// or the signature of the function around the caret, or the card that offers a correction. This
// module only shows them. The caller finds the choices, handles the keys, and writes the text.
//
// FOCUS: the keyboard and the caret stay in the text area. The list is a `listbox` that the text
// area controls, and `aria-activedescendant` names the active row. A press on the popup prevents
// the default of `mousedown`, so it moves neither the focus nor the caret. The popup can stand at
// another text area than the one with the keyboard, which then shows the same text
// (`formula-stand-in.ts`): the attributes go on the one with the keyboard.
//
// CHOICE: only `step` and a press choose a row. The pointer over a row only marks that row: the
// active row, which the keys of the caller take, stays the same. The rows with `advice` only guess
// what the user means: they stand together under it, and none is active before the user steps to it.
//
// PLACE: the popup is a manual popover in the top layer where the browser has one, so no scroll
// box of the grid or of the host clips it (`placeContextMenu` does the same). It stands below the
// text area, or above it when the space below is too small and the space above is larger. The
// document and the window come from the text area at use time (`host-realm.ts`).
//
// The help beside a cell could cover the cell that an arrow key just picked. So it takes the first
// side that leaves the picked cells clear, and stays on that side for the next keys while it can.
//
// The argument help of the formula bar stands in the free end of the field, after the formula. So
// it covers no command, no column heading, and no cell, and nothing moves. A formula that leaves
// no room there puts the one-line help in the empty strip under the grid if it fits there.
// A message always takes that strip back. The fallback is below the field, clear of the commands.
//
// With the words of `formula-menu-help.ts`, the popup also tells what the function does. Then the
// help of the bar has more than one line, and it stands below the end of the field. It becomes the
// one line in the field again when the user picks cells or hides the words. A popup that is too
// tall for the space leaves out the description and the example first.
//
// Names and signatures reach the page as text only, never as HTML.

import { describeField, isTall } from './formula-field.ts';
import { FormulaHelpPane, type FormulaMenuHelp } from './formula-menu-help.ts';
import { isWholeName, MAX_NAME_CHOICES } from './formula-names.ts';
import { MAX_SUGGESTIONS, type FormulaHint as FormulaSignature } from './formula-suggest.ts';
import { visibleArea, windowScale, type VisibleArea } from './host-frame.ts';
import { hostWindowOf, isElementNode } from './host-realm.ts';

/** One function that can complete the typed text. */
interface FormulaChoice {
  readonly name: string;
  readonly signature: string;
  /** What the rows with this text are, when they do not complete the typed text. */
  readonly advice?: string;
}

/** A correction that the user can take or hide (`formula-closing-offer.ts`), in shown words. */
interface FormulaOffer {
  /** The accessible name of the card. */
  readonly label: string;
  readonly action: string;
  /** The end of the formula, and the characters that the action adds after it. */
  readonly end: string;
  readonly added: string;
  readonly keys: string;
  readonly hide: string;
  /** What the status tells when the card opens. */
  readonly announced: string;
  take(): void;
  dismiss(): void;
}

/** The most rows that the list shows. The caller puts the best choices first. @internal */
export const FORMULA_MENU_ROWS = MAX_SUGGESTIONS + MAX_NAME_CHOICES;

/** The most arguments that a signature shows: a call can have 255 of them. @internal */
export const FORMULA_MENU_ARGS = 12;

/** The margin to each edge of the visible area, the gap to the text area, and the width limit. */
const MARGIN = 8;
const GAP = 4;
const MAX_WIDTH = 420;
// A short window can fit two columns of text and two rows of choices plus the keys.
const COLUMNS_WIDTH = 600;
const MIN_COLUMNS_WIDTH = 520;
const MIN_COLUMNS_HEIGHT = 92;
// With room for at least three choices, let the list scroll before removing its description.
const MIN_STACK_HEIGHT = 206;
/** The room for the next characters, between a formula and the help in the same field. */
const TYPING_ROOM = 24;

/** The attributes of the text area that change its place without a scroll or a new size. */
const PLACE_ATTRIBUTES = ['style', 'class', 'hidden', 'data-offscreen'];

/** The part that two areas share. Its size is negative or zero when they share none. */
const shared = (a: VisibleArea, b: VisibleArea): VisibleArea => ({
  left: Math.max(a.left, b.left),
  top: Math.max(a.top, b.top),
  right: Math.min(a.right, b.right),
  bottom: Math.min(a.bottom, b.bottom),
});

/** Where the popup of a cell stands: at the cell, or past the cell and the picked cells. */
type MenuSide = 'right' | 'left' | 'below' | 'above' | 'under' | 'over';

/** A place of the popup, in window px. */
interface MenuPlace {
  readonly left: number;
  readonly top: number;
  readonly maxHeight: number;
  /** The side that keeps the picked cells clear. */
  readonly side?: MenuSide;
}

/** What a place of the popup depends on, in window px. */
interface PlaceInput {
  readonly anchor: VisibleArea;
  readonly area: VisibleArea;
  readonly width: number;
  readonly height: number;
  readonly rtl: boolean;
  readonly position?: 'cell' | 'bar' | 'bar-hint';
  /** For `bar-hint`: the length that the formula takes from the start edge of the field. */
  readonly used?: number;
  /** For `cell`: the picked cells, and the side of the last place that kept such cells free. */
  readonly clear?: VisibleArea | null;
  readonly side?: MenuSide | undefined;
}

/**
 * The first place around the cell `anchor` that leaves the picked cells `clear` free, or undefined.
 * With no such place at the cell, the popup goes past the picked cells, and moves as they grow.
 * The side of the last place comes first, so the popup does not move with each key.
 */
function clearPlace(
  { anchor, area, width, height, rtl, side }: PlaceInput,
  clear: VisibleArea
): MenuPlace | undefined {
  const start = rtl ? anchor.right - width : anchor.left;
  const across = Math.max(area.left + MARGIN, Math.min(start, area.right - MARGIN - width));
  const down = Math.max(area.top + MARGIN, Math.min(anchor.top, area.bottom - MARGIN - height));
  const maxHeight = Math.max(0, area.bottom - area.top - 2 * MARGIN);
  const right: MenuPlace = { side: 'right', left: anchor.right + GAP, top: down, maxHeight };
  const left: MenuPlace = { side: 'left', left: anchor.left - GAP - width, top: down, maxHeight };
  const places: MenuPlace[] = [
    ...(rtl ? [left, right] : [right, left]),
    { side: 'below', left: across, top: anchor.bottom + GAP, maxHeight },
    { side: 'above', left: across, top: anchor.top - GAP - height, maxHeight },
    {
      side: 'under',
      left: across,
      top: Math.max(anchor.bottom, clear.bottom) + GAP,
      maxHeight,
    },
    {
      side: 'over',
      left: across,
      top: Math.min(anchor.top, clear.top) - GAP - height,
      maxHeight,
    },
  ];
  const free = ({ left: x, top: y }: MenuPlace): boolean => {
    const over = shared(clear, { left: x, top: y, right: x + width, bottom: y + height });
    return (
      x >= area.left + MARGIN &&
      x + width <= area.right - MARGIN &&
      y >= area.top + MARGIN &&
      y + height <= area.bottom - MARGIN &&
      (over.right <= over.left || over.bottom <= over.top)
    );
  };
  return places.find((place) => place.side === side && free(place)) ?? places.find(free);
}

/**
 * Keep the input column clear for range selection when the menu fits beside the cell.
 * Put argument help of the formula bar in the free end of the field, or below that end.
 * Otherwise use the space below or above the field. With `clear`, take a place that leaves those
 * cells free, when there is one. All distances are in window px. @internal
 */
export function formulaMenuPlacement(input: PlaceInput): MenuPlace {
  const { anchor, area, width, height } = input;
  if (input.position === 'cell') {
    const free = input.clear && clearPlace(input, input.clear);
    if (free) return free;
    const right = anchor.right + GAP;
    const left = anchor.left - GAP - width;
    const fitsRight = right + width <= area.right - MARGIN;
    const fitsLeft = left >= area.left + MARGIN;
    if (fitsRight || fitsLeft) {
      return {
        left: fitsRight && (!input.rtl || !fitsLeft) ? right : left,
        top: Math.max(area.top + MARGIN, Math.min(anchor.top, area.bottom - MARGIN - height)),
        maxHeight: Math.max(0, area.bottom - area.top - 2 * MARGIN),
      };
    }
  }
  const hint = input.position === 'bar-hint';
  const tall = anchor.bottom - anchor.top;
  const free = anchor.right - anchor.left - (input.used ?? Infinity) - TYPING_ROOM - GAP;
  // The help is at the end of the field, away from the start of the formula.
  if (hint && width <= free && height <= tall) {
    return {
      left: input.rtl ? anchor.left + GAP : anchor.right - GAP - width,
      top: anchor.top + (tall - height) / 2,
      maxHeight: tall,
    };
  }
  const below = area.bottom - MARGIN - anchor.bottom - GAP;
  const above = anchor.top - GAP - area.top - MARGIN;
  const up = height > below && above > below;
  const maxHeight = Math.max(0, up ? above : below);
  const start = input.rtl !== hint ? anchor.right - width : anchor.left;
  return {
    left: Math.max(area.left + MARGIN, Math.min(start, area.right - MARGIN - width)),
    top: up ? anchor.top - GAP - Math.min(height, maxHeight) : anchor.bottom + GAP,
    maxHeight,
  };
}

// Only the standard layout reserves space for messages when there is no message.
function hintStrip(grid?: HTMLElement): Element | undefined {
  const strip = grid?.closest('.xlsx-canvas')?.nextElementSibling;
  return strip?.classList.contains('xlsx-status-strip') ? strip : undefined;
}

/** Keep the column headings visible during a range pick in a narrow formula bar. */
function stripPlace(
  grid: HTMLElement | undefined,
  bounds: DOMRect,
  area: VisibleArea,
  panel: DOMRect
): MenuPlace | undefined {
  const strip = hintStrip(grid);
  if (!strip || strip.hasAttribute('data-open') || strip.hasAttribute('data-cut')) return;
  for (const child of strip.children) {
    if (child.hasAttribute('hidden')) continue;
    if (!child.classList.contains('xlsx-notice') || child.hasChildNodes()) return;
  }
  const free = shared(shared(strip.getBoundingClientRect(), visibleArea(strip)), area);
  const top = Math.max(bounds.bottom, free.top);
  const height = free.bottom - top;
  if (height < panel.height || free.right - free.left < panel.width) return;
  return {
    left: free.left + (free.right - free.left - panel.width) / 2,
    top: top + (height - panel.height) / 2,
    maxHeight: height,
  };
}

/** The arguments to show: all of them, or the ones around the active one with a mark at a cut. */
function shownArguments(hint: FormulaSignature): { text: string; active: boolean }[] {
  const { args, active } = hint;
  const last = Math.max(0, args.length - FORMULA_MENU_ARGS);
  const from = Math.max(0, Math.min(active - Math.floor(FORMULA_MENU_ARGS / 2), last));
  const shown = args
    .slice(from, from + FORMULA_MENU_ARGS)
    .map((text, i) => ({ text, active: from + i === active }));
  if (from > 0) shown.unshift({ text: '…', active: false });
  if (from < last) shown.push({ text: '…', active: false });
  return shown;
}

const sameChoices = (
  a: readonly FormulaChoice[],
  b: readonly FormulaChoice[],
  key: keyof FormulaChoice
): boolean => a.length === b.length && a.every((choice, i) => choice[key] === b[i]![key]);

const SVG = 'http://www.w3.org/2000/svg';
const CLOSE_PATH =
  'm256-200-56-56 224-224-224-224 56-56 224 224 224-224 56 56-224 224 224 224-56 56-224-224-224 224Z';

let menuId = 0;

/** What the menu holds while it is open. */
interface OpenMenu {
  /** The text area that the popup stands at. */
  readonly input: HTMLTextAreaElement;
  /** The text area with the keyboard, which takes the attributes. */
  readonly typed: HTMLTextAreaElement;
  readonly grid: HTMLElement | undefined;
  readonly host: Node;
  readonly panel: HTMLElement;
  /** Tells the active argument to assistive technology. It stays in the popup in both views. */
  readonly status: HTMLElement;
  /** An unseen copy of the formula: a text area does not tell the length of its text. */
  readonly ruler: HTMLElement;
  readonly stops: (() => void)[];
  /** The attributes that the menu set on the text area, with the values before. */
  readonly claims: Map<string, { readonly before: string | null; readonly set: string }>;
  frame: number;
}

/** The popup of one formula field at a time: a list of functions, or one signature. @internal */
export class FormulaMenu {
  readonly #id = `xlsx-formula-menu-${++menuId}`;
  #open: OpenMenu | null = null;
  #choices: readonly FormulaChoice[] = [];
  #rows: HTMLElement[] = [];
  #list: HTMLElement | null = null;
  #signature: HTMLElement | null = null;
  #signatureKey = '';
  /** The card of an offer, and what it shows. */
  #card: { readonly element: HTMLElement; readonly key: string; offer: FormulaOffer } | null = null;
  /** What the status tells: `#argument`, or a change of the help. */
  #announced = '';
  /** The active argument with its note, or no text with a list. */
  #argument = '';
  /** The index of the active row, or -1 for none. */
  #active = 0;
  /** The text of the field at the last call that showed the list. */
  #text = '';
  #away = false;
  /** The picked cells that the popup leaves free, and the side where it did so last. */
  #clear: (() => VisibleArea | null) | undefined;
  #side: MenuSide | undefined;
  /** The row under the pointer. It is a mark only, and never the choice of the user. */
  #hovered: HTMLElement | null = null;
  #choose: (index: number) => void = () => {};
  readonly #help = new FormulaHelpPane(this.#id);
  /** Show the same content again, for a change of the help. */
  #again: () => void = () => {};

  /**
   * Show `choices` under `input`, or the signature `hint` when there are no choices. With neither,
   * the menu closes. A call with the same content keeps the elements and the active row, but new
   * text that is the whole name of the first row makes that row active. New text also ends a move to
   * a row with `advice`. Rows with `advice` come last, and all have the same. `label` is the accessible
   * name of the popup, and `choose` gets the index of a row that the user presses. The list has at
   * most `FORMULA_MENU_ROWS` rows. `typed` is the text area with the keyboard, when `input` only
   * shows its text. The popup leaves the picked cells from `clear` in view. `help` has the words
   * below the list or the signature.
   */
  show(
    input: HTMLTextAreaElement,
    choices: readonly FormulaChoice[],
    hint: FormulaSignature | null,
    label: string,
    choose: (index: number) => void,
    grid?: HTMLElement,
    clear?: () => VisibleArea | null,
    typed: HTMLTextAreaElement = input,
    help?: FormulaMenuHelp
  ): void {
    if ((choices.length === 0 && !hint) || !input.isConnected) {
      this.clear();
      return;
    }
    const open = this.#mount(input, typed, grid);
    this.#dropCard(open);
    this.#choose = choose;
    this.#clear = clear;
    this.#again = () => this.show(input, choices, hint, label, choose, grid, clear, typed, help);
    const rows = choices.length > 0 ? Math.min(choices.length, FORMULA_MENU_ROWS) : null;
    const note = this.#help.show(open.status, help, rows);
    open.panel.toggleAttribute('data-hint', rows === null);
    if (rows !== null) this.#showList(open, choices, label);
    else if (hint) this.#showSignature(open, hint, label, note);
    this.#place();
  }

  /** Show the card of `offer` at `input`, in place of a list or a signature. See `show`. */
  offer(
    input: HTMLTextAreaElement,
    offer: FormulaOffer,
    grid?: HTMLElement,
    typed: HTMLTextAreaElement = input
  ): void {
    if (!input.isConnected) return this.clear();
    const open = this.#mount(input, typed, grid);
    this.#dropList(open);
    this.#dropSignature(open);
    this.#clear = undefined;
    this.#help.clear();
    this.#choose = this.#again = () => {};
    open.panel.removeAttribute('data-hint');
    this.#showCard(open, offer);
    this.#place();
  }

  /** Whether the card of an offer shows, and its field is in view. */
  get offering(): boolean {
    return this.#open !== null && this.#card !== null && !this.#away;
  }

  /** Arrows wrap. Page keys stop at each end and keep one row of context. */
  step(by: 1 | -1 | 'PageUp' | 'PageDown'): boolean {
    const count = this.#rows.length;
    const list = this.#list;
    if (!list || this.active() === null) return false;
    if (typeof by === 'number') {
      const from = this.#active < 0 && by < 0 ? 0 : this.#active;
      this.#activate((from + by + count) % count);
    } else {
      const direction = by === 'PageUp' ? -1 : 1;
      let index = this.#active;
      if (index < 0) index = direction < 0 ? count - 1 : 0;
      else {
        // Long signatures wrap. Stop before the next row would span more than the list.
        const origin = this.#rows[index]!;
        const edge = direction > 0 ? origin.offsetTop : origin.offsetTop + origin.offsetHeight;
        for (let i = index + direction; i >= 0 && i < count; i += direction) {
          const next = this.#rows[i]!;
          const end = direction > 0 ? next.offsetTop + next.offsetHeight : next.offsetTop;
          if (index !== this.#active && Math.abs(end - edge) > list.clientHeight) break;
          index = i;
        }
      }
      this.#activate(index);
    }
    const row = this.#rows[this.#active];
    if (row) {
      // Not `scrollIntoView`, which can also scroll the page of the host.
      const bottom = row.offsetTop + row.offsetHeight;
      if (row.offsetTop < list.scrollTop) list.scrollTop = row.offsetTop;
      else if (bottom > list.scrollTop + list.clientHeight)
        list.scrollTop = bottom - list.clientHeight;
    }
    return true;
  }

  /** Whether a press on Escape can close the argument hint. */
  get showsHint(): boolean {
    return this.#open !== null && !this.#away && this.#signature !== null;
  }

  /** The index of the active choice, -1 when the user must choose one first, or null with no list. */
  active(): number | null {
    return this.#open && !this.#away && this.#rows.length > 0 ? this.#active : null;
  }

  /**
   * Hide the words of the help, or show them again (F1). False when the popup has none, so the
   * browser keeps the key. A held key (`repeat`) changes nothing more.
   */
  toggleHelp(repeat = false): boolean {
    const open = this.#open;
    const words = this.#help.given?.words;
    if (!open || !words || this.#away) return false;
    if (repeat) return true;
    this.#help.hidden = !this.#help.hidden;
    this.#again();
    this.#announced = this.#help.hidden ? words.hidden : `${words.shown} ${this.#argument}`.trim();
    this.#soon(open);
    return true;
  }

  /** Close the popup, and give the text area its attributes back. */
  clear(): void {
    const open = this.#open;
    if (!open) return;
    this.#open = null;
    for (const stop of open.stops) stop();
    if (open.frame) hostWindowOf(open.panel).cancelAnimationFrame(open.frame);
    for (const name of [...open.claims.keys()]) release(open, name);
    this.#describe(open, false);
    open.panel.remove();
    this.#dropList(open);
    this.#dropSignature(open);
    this.#help.clear();
    this.#dropCard(open);
    this.#announced = '';
    this.#away = false;
    this.#choose = this.#again = () => {};
  }

  /** The open popup of `input`: the one that shows, or a new one. */
  #mount(
    input: HTMLTextAreaElement,
    typed: HTMLTextAreaElement,
    grid: HTMLElement | undefined
  ): OpenMenu {
    // The scope class gives the popup its tokens, also the ones of the dark theme.
    const host = input.closest('.xlsx-editor') ?? (input.parentNode as Node);
    const was = this.#open;
    if (
      was?.input === input &&
      was.typed === typed &&
      was.grid === grid &&
      was.host === host &&
      was.panel.parentNode === host
    ) {
      if (was.panel.ownerDocument === input.ownerDocument) return was;
    }
    this.clear();
    const doc = input.ownerDocument;
    const panel = doc.createElement('div');
    panel.className = 'xlsx-formula-menu';
    const status = doc.createElement('div');
    status.className = 'xlsx-live';
    status.setAttribute('role', 'status');
    const ruler = doc.createElement('div');
    ruler.className = 'xlsx-formula-menu-ruler';
    ruler.setAttribute('aria-hidden', 'true');
    panel.append(status, ruler);
    host.appendChild(panel);
    const layer = panel as HTMLElement & { showPopover?: () => void };
    if (typeof layer.showPopover === 'function') {
      try {
        panel.setAttribute('popover', 'manual');
        layer.showPopover();
      } catch {
        // A browser that refuses the top layer keeps the stacking order of the stylesheet.
        panel.removeAttribute('popover');
      }
    }
    const open: OpenMenu = {
      input,
      typed,
      grid,
      host,
      panel,
      status,
      ruler,
      stops: [],
      claims: new Map(),
      frame: 0,
    };
    this.#open = open;
    this.#listen(open);
    return open;
  }

  #listen(open: OpenMenu): void {
    const { input, panel, stops } = open;
    const view = hostWindowOf(input);
    const on = (
      target: EventTarget,
      type: string,
      run: (event: Event) => void,
      options?: AddEventListenerOptions
    ): void => {
      target.addEventListener(type, run, options);
      stops.push(() => target.removeEventListener(type, run, options));
    };
    // A press on the popup is not a press on the grid or on the chrome that holds the popup.
    on(panel, 'pointerdown', (event) => event.stopPropagation());
    on(panel, 'mousedown', (event) => {
      event.preventDefault();
      event.stopPropagation();
    });
    on(panel, 'click', (event) => {
      event.stopPropagation();
      if ((event as MouseEvent).button !== 0) return;
      if (this.#help.toggles(event)) return void this.toggleHelp();
      const index = this.#rowAt(event);
      if (index < 0) return;
      this.#activate(index);
      this.#choose(index);
    });
    on(panel, 'pointermove', (event) => {
      if ((event as PointerEvent).pointerType === 'touch') return;
      this.#hover(this.#rows[this.#rowAt(event)] ?? null);
    });
    on(panel, 'pointerleave', () => this.#hover(null));
    // A scroll event does not leave its shadow root, so each root around the text area listens.
    const soon = (): void => this.#soon(open);
    const passive = { capture: true, passive: true };
    for (let node: Node | null = input; node;) {
      const root: Node = node.getRootNode();
      on(root, 'scroll', soon, passive);
      node = (root as Partial<ShadowRoot>).host ?? null;
    }
    on(view, 'resize', soon);
    if (view.visualViewport) {
      on(view.visualViewport, 'resize', soon);
      on(view.visualViewport, 'scroll', soon);
    }
    // The cell editor grows with its text, and the grid moves it after a scroll.
    const strip = hintStrip(open.grid);
    if (typeof view.ResizeObserver === 'function') {
      const sizes = new view.ResizeObserver(() => this.#place());
      sizes.observe(input);
      if (open.grid) sizes.observe(open.grid);
      if (strip) sizes.observe(strip);
      stops.push(() => sizes.disconnect());
    }
    if (typeof view.MutationObserver === 'function') {
      const places = new view.MutationObserver(() => this.#place());
      places.observe(input, { attributes: true, attributeFilter: PLACE_ATTRIBUTES });
      if (strip)
        places.observe(strip, {
          childList: true,
          subtree: true,
          characterData: true,
          attributes: true,
          attributeFilter: ['data-open', 'data-cut', 'hidden'],
        });
      stops.push(() => places.disconnect());
    }
  }

  /** The index of the row that an event is on, or -1. */
  #rowAt(event: Event): number {
    const target = event.composedPath()[0] ?? event.target;
    return isElementNode(target) ? this.#rows.findIndex((row) => row.contains(target)) : -1;
  }

  #showList(open: OpenMenu, given: readonly FormulaChoice[], label: string): void {
    const choices = given.slice(0, FORMULA_MENU_ROWS);
    this.#dropSignature(open);
    this.#argument = '';
    const [first] = choices;
    // The keys take no row yet, so the text area names none: the status tells that there are some.
    const names = choices.map(({ name }) => name).join(', ');
    const announced = first?.advice === undefined ? '' : `${first.advice} ${names}`;
    if (announced === '' || announced !== this.#announced) open.status.textContent = '';
    this.#announced = announced;
    const doc = open.panel.ownerDocument;
    let list = this.#list;
    if (!list) {
      list = doc.createElement('div');
      list.id = `${this.#id}-list`;
      list.className = 'xlsx-formula-menu-list';
      list.setAttribute('role', 'listbox');
      open.panel.prepend(list);
      this.#list = list;
    }
    list.setAttribute('aria-label', label);
    const sameNames = sameChoices(this.#choices, choices, 'name');
    const same = sameNames && sameChoices(this.#choices, choices, 'signature');
    if (!same || !sameChoices(this.#choices, choices, 'advice')) {
      this.#rows = choices.map((choice, i) => {
        const row = doc.createElement('div');
        row.id = `${this.#id}-${i}`;
        row.className = 'xlsx-formula-menu-row';
        row.setAttribute('role', 'option');
        row.setAttribute('aria-selected', 'false');
        row.setAttribute('aria-posinset', String(i + 1));
        row.setAttribute('aria-setsize', String(choices.length));
        const text = doc.createElement('span');
        text.className = 'xlsx-formula-menu-text';
        // Formula text reads from left to right in every chrome.
        text.dir = 'ltr';
        const name = doc.createElement('span');
        name.className = 'xlsx-formula-menu-name';
        name.dir = 'auto';
        name.textContent = choice.name;
        // A signature can repeat the name, which the row already shows.
        const repeats = choice.signature.startsWith(`${choice.name}(`);
        const rest = repeats ? choice.signature.slice(choice.name.length) : ` ${choice.signature}`;
        text.append(name, rest);
        row.append(text);
        return row;
      });
      const sure = choices.filter(({ advice }) => advice === undefined).length;
      list.replaceChildren(...this.#rows.slice(0, sure));
      if (sure < choices.length) list.append(this.#group(doc, choices[sure]!.advice!, sure));
      this.#hovered = null;
      this.#choices = [...choices];
    }
    // A whole name that the user typed after a move to another row takes the place of that move.
    const { value, selectionEnd } = open.typed;
    const whole = value !== this.#text && isWholeName(value, selectionEnd, choices[0]!.name);
    const guessed = value !== this.#text && choices[this.#active]?.advice !== undefined;
    this.#text = value;
    if (!sameNames || whole || guessed) {
      this.#active = first?.advice === undefined ? 0 : -1;
      list.scrollTop = 0;
    }
    claim(open, 'aria-autocomplete', 'list');
    claim(open, 'aria-haspopup', 'listbox');
    claim(open, 'aria-controls', list.id);
    this.#activate(this.#active);
    if (announced !== open.status.textContent) this.#soon(open);
  }

  /** The rows from the index `from` in a group with the visible name `advice`. */
  #group(doc: Document, advice: string, from: number): HTMLElement {
    const group = doc.createElement('div');
    group.className = 'xlsx-formula-menu-group';
    group.setAttribute('role', 'group');
    const title = doc.createElement('div');
    title.id = `${this.#id}-advice`;
    title.className = 'xlsx-formula-menu-advice';
    title.setAttribute('role', 'presentation');
    title.textContent = advice;
    group.setAttribute('aria-labelledby', title.id);
    group.append(title, ...this.#rows.slice(from));
    return group;
  }

  #activate(index: number): void {
    this.#active = index;
    this.#rows.forEach((row, i) => {
      const selected = String(i === index);
      if (row.getAttribute('aria-selected') !== selected)
        row.setAttribute('aria-selected', selected);
      // The active row keeps its own background, also under the pointer.
      row.toggleAttribute('data-hover', row === this.#hovered && i !== index);
    });
    this.#help.activate(this.#rows, index);
    const row = this.#rows[index];
    if (!this.#open) return;
    if (row) claim(this.#open, 'aria-activedescendant', row.id);
    else release(this.#open, 'aria-activedescendant');
  }

  /** Mark the row under the pointer, or none. */
  #hover(row: HTMLElement | null): void {
    if (row === this.#hovered) return;
    this.#hovered = row;
    this.#activate(this.#active);
  }

  #showSignature(open: OpenMenu, hint: FormulaSignature, label: string, note: string): void {
    this.#dropList(open);
    const doc = open.panel.ownerDocument;
    let line = this.#signature;
    if (!line) {
      line = doc.createElement('div');
      line.id = `${this.#id}-signature`;
      line.className = 'xlsx-formula-menu-signature';
      line.dir = 'ltr';
      // The status tells the argument, and the text area names this line as its description.
      line.setAttribute('aria-hidden', 'true');
      open.panel.prepend(line);
      this.#signature = line;
    }
    open.status.setAttribute('aria-label', label);
    this.#describe(open, true);
    const shown = shownArguments(hint);
    const key = JSON.stringify([hint.name, shown, note]);
    if (key === this.#signatureKey) return;
    this.#signatureKey = key;
    const name = doc.createElement('span');
    name.className = 'xlsx-formula-menu-name';
    name.textContent = hint.name;
    const parts: (Node | string)[] = [name, '('];
    shown.forEach((arg, i) => {
      if (i > 0) parts.push(', ');
      if (!arg.active) {
        parts.push(arg.text);
        return;
      }
      const strong = doc.createElement('strong');
      strong.className = 'xlsx-formula-menu-argument';
      strong.textContent = arg.text;
      parts.push(strong);
    });
    line.replaceChildren(...parts, ')');
    const argument = shown.find((arg) => arg.active);
    const spoken = argument ? `${hint.name}: ${argument.text}` : (line.textContent ?? '');
    this.#announced = this.#argument = note ? `${spoken}. ${note}` : spoken;
    // A status speaks a change of its text, so the text comes after the empty status shows.
    this.#soon(open);
  }

  #showCard(open: OpenMenu, offer: FormulaOffer): void {
    const { action, end, added, keys, hide, label } = offer;
    const key = JSON.stringify([action, end, added, keys, hide, label]);
    if (this.#card?.key === key) this.#card.offer = offer;
    else {
      this.#dropCard(open);
      const doc = open.panel.ownerDocument;
      const part = (tag: string, name: string, ...content: (Node | string)[]): HTMLElement => {
        const el = doc.createElement(tag);
        el.className = `xlsx-formula-menu-${name}`;
        el.append(...content);
        return el;
      };
      const button = (name: string, ...content: (Node | string)[]): HTMLElement => {
        const el = part('button', name, ...content);
        el.setAttribute('type', 'button');
        // The keyboard stays in the text area, which has a key for each button.
        el.tabIndex = -1;
        return el;
      };
      const formula = part('span', 'offer-formula', end, part('strong', 'argument', added));
      // Formula text reads from left to right in every chrome. The action says it in words.
      formula.dir = 'ltr';
      formula.setAttribute('aria-hidden', 'true');
      const words = part('span', 'offer-action', action);
      const take = button('take', words, ' ', formula, ' ', part('kbd', 'keys', keys));
      take.id = `${this.#id}-take`;
      take.setAttribute('aria-keyshortcuts', 'Control+Enter Meta+Enter');
      const close = button('hide', closeIcon(doc));
      close.setAttribute('aria-label', hide);
      close.setAttribute('aria-keyshortcuts', 'Escape');
      close.title = hide;
      const element = part('div', 'offer', take, close);
      element.setAttribute('role', 'group');
      element.setAttribute('aria-label', label);
      open.panel.prepend(element);
      this.#card = { element, key, offer };
      // The buttons go with their card, and so do these listeners.
      take.addEventListener('click', () => this.#card?.offer.take());
      close.addEventListener('click', () => this.#card?.offer.dismiss());
      this.#announced = offer.announced;
    }
    // A framework can write the descriptions of an invalid field after this call: see `#soon`.
    describeField(open.typed, `${this.#id}-take`, true);
    this.#soon(open);
  }

  #dropCard(open: OpenMenu): void {
    if (!this.#card) return;
    this.#card.element.remove();
    this.#card = null;
    this.#announced = '';
    open.status.textContent = '';
    describeField(open.typed, `${this.#id}-take`, false);
  }

  #dropList(open: OpenMenu): void {
    this.#list?.remove();
    this.#list = null;
    this.#rows = [];
    this.#choices = [];
    this.#active = 0;
    this.#hovered = null;
    for (const name of ['autocomplete', 'haspopup', 'controls', 'activedescendant'])
      release(open, `aria-${name}`);
  }

  #dropSignature(open: OpenMenu): void {
    this.#signature?.remove();
    this.#signature = null;
    this.#signatureKey = '';
    open.status.removeAttribute('aria-label');
    this.#describe(open, false);
  }

  /** Add the signature to the descriptions of the text area, or take it out. Others can change. */
  #describe(open: OpenMenu, on: boolean): void {
    describeField(open.typed, `${this.#id}-signature`, on);
  }

  /** Place the popup and tell the active argument in the next frame, once for many events. */
  #soon(open: OpenMenu): void {
    if (open.frame || this.#open !== open) return;
    open.frame = hostWindowOf(open.panel).requestAnimationFrame(() => {
      open.frame = 0;
      if (this.#open !== open) return;
      this.#place();
      if (this.#card) describeField(open.typed, `${this.#id}-take`, true);
      if (open.status.textContent !== this.#announced) open.status.textContent = this.#announced;
    });
  }

  #place(): void {
    const open = this.#open;
    if (!open) return;
    const { input, panel } = open;
    if (!input.isConnected || !panel.isConnected || panel.ownerDocument !== input.ownerDocument) {
      this.clear();
      return;
    }
    const view = hostWindowOf(input);
    const box = input.getBoundingClientRect();
    const seen = shared(box, visibleArea(input));
    const laidOut = box.width > 0 && box.height > 0;
    // A cell editor whose cell is out of the window keeps the keyboard, unseen.
    this.#away =
      !!input.hidden ||
      input.hasAttribute('data-offscreen') ||
      (laidOut && (seen.right <= seen.left || seen.bottom <= seen.top));
    panel.toggleAttribute('data-away', this.#away);
    if (this.#away) return;
    let area = visibleArea(panel);
    const zoomed = view.visualViewport;
    // The part of the window that a pinch zoom or an on-screen keyboard leaves.
    if (zoomed && zoomed.width > 0 && zoomed.height > 0) {
      const { offsetLeft: left, offsetTop: top, width, height } = zoomed;
      area = shared(area, { left, top, right: left + width, bottom: top + height });
    }
    const windowArea = area;
    // Keep the sheet tabs clear when the list can fit beside the cell or below the bar.
    // A bar can also stand alone, or below a grid in a custom layout.
    const grid = open.grid?.getBoundingClientRect();
    if (
      grid &&
      grid.height > 0 &&
      grid.bottom >= seen.bottom &&
      grid.left < seen.right &&
      grid.right > seen.left
    )
      area = { ...area, bottom: Math.min(area.bottom, grid.bottom) };
    // The text area sets its direction from its own text: the chrome around it gives the side.
    const around = input.parentElement ?? (input.getRootNode() as Partial<ShadowRoot>).host;
    const { direction } = view.getComputedStyle(around ?? input);
    const rtl = direction === 'rtl';
    panel.dir = rtl ? 'rtl' : 'ltr';
    const position = input.classList.contains('xlsx-cell-editor')
      ? 'cell'
      : this.#list || this.#card
        ? 'bar'
        : 'bar-hint';
    // The help of the bar is one low line, so it fits in the field, except with its words.
    const low = position === 'bar-hint' && !this.#help.tall;
    panel.toggleAttribute('data-bar', low);
    panel.toggleAttribute('data-low', !this.#list && !this.#help.tall);
    panel.removeAttribute('data-short');
    panel.removeAttribute('data-columns');
    const scrollTop = this.#list?.scrollTop ?? 0;
    const { style } = panel;
    // Measure at the origin with no height limit. A host zoom scales the lengths of the popup,
    // and a host transform moves its origin when it is not in the top layer.
    style.maxHeight = '';
    style.left = '0px';
    style.top = '0px';
    const scale = windowScale(panel);
    const room = Math.max(0, (area.right - area.left - MARGIN * 2) / scale.x);
    style.maxWidth = `${low ? room : Math.min(MAX_WIDTH, room)}px`;
    let own = panel.getBoundingClientRect();
    const anchor = laidOut ? seen : box;
    let fromRight = rtl;
    let used: number | undefined;
    if (position === 'bar-hint') {
      // The formula starts at the side of its own direction, also in a chrome of the other one.
      const field = view.getComputedStyle(input);
      fromRight = field.direction === 'rtl';
      const cut = fromRight ? box.right - anchor.right : anchor.left - box.left;
      // The wrapped text of a tall field can fill its last row, so the help goes below it.
      if (!isTall(input)) used = this.#textWidth(open, field) - cut;
    }
    const clear = position === 'cell' ? this.#clear?.() : null;
    const placed = (): MenuPlace =>
      formulaMenuPlacement({
        anchor,
        area,
        width: own.width,
        height: own.height,
        rtl: fromRight,
        position,
        used,
        clear,
        side: this.#side,
      });
    let at = placed();
    // With too little space, the example goes first, and then the description.
    for (const short of ['example', 'all']) {
      if (!this.#help.tall || own.height <= at.maxHeight) break;
      if (short === 'all' && this.#list && at.maxHeight >= MIN_STACK_HEIGHT * scale.y) break;
      // A list below the bar can use the width of the window without covering the field.
      // Keep the description and scroll the choices separately. The sheet tabs stay clear.
      if (
        short === 'all' &&
        position === 'bar' &&
        room >= MIN_COLUMNS_WIDTH &&
        at.maxHeight >= MIN_COLUMNS_HEIGHT * scale.y
      ) {
        panel.setAttribute('data-columns', '');
        style.maxWidth = `${Math.min(room, COLUMNS_WIDTH)}px`;
      } else panel.setAttribute('data-short', short);
      own = panel.getBoundingClientRect();
      at = placed();
    }
    if (low && grid && (at.top < anchor.top || at.top + own.height > anchor.bottom)) {
      at = stripPlace(open.grid, grid, windowArea, own) ?? at;
    }
    this.#side = at.side;
    style.left = `${(at.left - own.left) / scale.x}px`;
    style.top = `${(at.top - own.top) / scale.y}px`;
    style.maxHeight = `${at.maxHeight / scale.y}px`;
    if (this.#list && this.#list.scrollTop !== scrollTop) this.#list.scrollTop = scrollTop;
  }

  /** The window px from the start edge of the text area to the end of its longest line. */
  #textWidth({ input, ruler }: OpenMenu, field: CSSStyleDeclaration): number {
    if (ruler.textContent !== input.value) ruler.textContent = input.value;
    const { style } = ruler;
    style.fontFamily = field.fontFamily;
    style.fontSize = field.fontSize;
    style.fontStyle = field.fontStyle;
    style.fontWeight = field.fontWeight;
    style.letterSpacing = field.letterSpacing;
    style.paddingInlineStart = field.paddingInlineStart;
    return ruler.getBoundingClientRect().width;
  }
}

/** A cross (Material Symbol path), in the color of its button. */
function closeIcon(doc: Document): SVGElement {
  const svg = doc.createElementNS(SVG, 'svg');
  svg.setAttribute('viewBox', '0 -960 960 960');
  svg.setAttribute('aria-hidden', 'true');
  const path = doc.createElementNS(SVG, 'path');
  path.setAttribute('d', CLOSE_PATH);
  svg.append(path);
  return svg;
}

/** Set an attribute of the text area, and keep the value that it had before the menu. */
function claim(open: OpenMenu, name: string, set: string): void {
  const { claims, typed } = open;
  const now = typed.getAttribute(name);
  const held = claims.get(name);
  // The owner of the text area can set the attribute while the menu is open: that value counts.
  claims.set(name, { before: held && now === held.set ? held.before : now, set });
  if (now !== set) typed.setAttribute(name, set);
}

/** Give an attribute its value back, unless its owner changed it while the menu was open. */
function release(open: OpenMenu, name: string): void {
  const { claims, typed } = open;
  const held = claims.get(name);
  claims.delete(name);
  if (!held || typed.getAttribute(name) !== held.set) return;
  if (held.before === null) typed.removeAttribute(name);
  else typed.setAttribute(name, held.before);
}
