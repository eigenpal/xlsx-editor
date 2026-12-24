// The colored marks under the references of an open formula, in the text area that the user types
// in. Each mark has the color of the outline of the same cells on the grid (`formula-outlines.ts`),
// so the text and the grid show which reference names which cells. A cell reference designates one
// or more cells, and an A1 reference is a run of the formula text (ECMA-376 Part 1, 18.17.2.3 and
// 18.17.2.3.1). The standard does not say how an editor marks a reference.
//
// The parenthesis beside the caret and its other one have a mark too, so the text shows which call
// or group a `)` ends (`formula-parentheses.ts`). One with no other has a different mark. These
// marks are no references: they have no color of a reference, no index, and no hover. They follow
// the caret of a field with the keyboard, and a selection has none.
//
// The text area stays as it is: its own text, selection, caret, undo and focus. The marks are in a
// layer after it that holds a transparent copy of the text in the same text style. The browser
// lays the copy out, so a mark follows a long line, a wrapped line, a tab and right-to-left text,
// and no character is measured. The layer is clipped to the inside of the text area. It is `inert`
// and hidden from assistive technology, takes no pointer and no focus, and does not print. A find
// in the page and a page translation skip it. The colors and the lines are in `editor.css`.
//
// The formula bar can show the text of a cell editor that is not seen (`formula-stand-in.ts`). The
// browser draws no caret in a field with no keyboard, so a second transparent copy of the text over
// the first one holds the caret, or the selected text, of the field that has it.
//
// The layer takes no pointer, so the text area reports a pointer over the text of a mark: the boxes
// that the browser gave the marked text tell which reference is there. They are read at most once
// in a frame, only while a pointer with no button down is over the text area, and never for a touch.
//
// A mark in a wrong place is worse than none. The marks are unseen while the text area holds
// another text, while it is unseen itself, when the size of the copy differs from the size of the
// text, and when the host rotates or skews the editor.
//
// The text comes from the draft, which can come from the file. It reaches the page as text nodes
// only, and each style value goes through one property of the style object, never as style text.

import { MAX_FORMULA_LENGTH } from '../store/formula/tokenizer.ts';
import {
  besideParenthesis,
  parenthesesAt,
  parenthesisPairs,
  type FormulaParenthesis,
  type ParenthesisPairs,
} from './formula-parentheses.ts';
import { windowScale } from './host-frame.ts';
import { hostWindowOf, type HostWindow } from './host-realm.ts';

/** The span of one reference in the text, in UTF-16 code units, and its color. */
interface InkReference {
  readonly start: number;
  /** The offset after its last character. */
  readonly end: number;
  /** The color of the reference, 0 to 5: the class `xlsx-formula-color-<n>` of `editor.css`. */
  readonly color: number;
}

/** The most references that get a mark, as on the grid. The active one always has a mark. */
const MAX_MARKS = 64;
const COLORS = 6;
/** The longest text that gets marks: the longest formula, with its `=`. */
const MAX_TEXT = MAX_FORMULA_LENGTH + 1;

/** The properties of the text area that decide where each character stands. */
const TEXT_STYLE = [
  'direction',
  'unicode-bidi',
  'font-family',
  'font-size',
  'font-style',
  'font-weight',
  'font-stretch',
  'font-kerning',
  'font-variant',
  'font-optical-sizing',
  'font-size-adjust',
  'font-feature-settings',
  'font-variation-settings',
  'text-rendering',
  'line-height',
  'letter-spacing',
  'word-spacing',
  'text-transform',
  'text-indent',
  'text-align',
  'tab-size',
  'white-space',
  'overflow-wrap',
  'word-break',
  'line-break',
  'hyphens',
  'padding-top',
  'padding-right',
  'padding-bottom',
  'padding-left',
] as const;

/** The attributes of the text area that can change its place or its text style. */
const PLACE_ATTRIBUTES = ['style', 'class', 'hidden', 'data-offscreen', 'dir', 'wrap'];

/** One mark: the index of its reference, its span in the text, and its classes. */
interface Mark {
  readonly index: number;
  readonly start: number;
  readonly end: number;
  readonly className: string;
}

/** The range cue at the caret, or the caret and selection of a field outside the view. */
interface ShownCaret {
  readonly mirror: boolean;
  readonly pick: boolean;
  readonly start: number;
  readonly end: number;
}

/** What the class holds while marks show on one text area. */
interface OpenInk {
  readonly input: HTMLTextAreaElement;
  readonly win: HostWindow;
  /** An empty box after the text area, so the layer scrolls and is clipped with it. */
  readonly anchor: HTMLElement;
  /** The box over the inside of the text area, which clips the marks. */
  readonly view: HTMLElement;
  /** The transparent copy: a text node, then a mark and a text node for each reference. */
  readonly copy: HTMLElement;
  readonly gaps: Text[];
  readonly spans: HTMLElement[];
  /** The marked parentheses, each with the rest of the text node that it is cut from. */
  readonly cuts: ChildNode[];
  /** The second copy, which holds the caret of another field, or null. */
  caret: HTMLElement | null;
  /** The style values that the class set last, by element and property. */
  readonly styles: Map<HTMLElement, Map<string, string>>;
  readonly stops: (() => void)[];
  /** The part of the place that the layout sizes, which are whole pixels, leave out. */
  extra: { readonly x: number; readonly y: number };
}

const px = (v: number): string => `${Math.round(v * 1000) / 1000}px`;

/** The references with a stronger mark, by index: one, more, or none. */
export type StrongMarks = number | readonly number[] | null;

/** The marks of `references`, in text order. One with a bad or overlapping span has none. */
function marksOf(
  references: readonly InkReference[],
  active: StrongMarks,
  length: number
): readonly Mark[] {
  const marks: Mark[] = [];
  const count = references.length;
  // The references are in text order, so an active one past the limit comes after the others.
  const strongs = new Set(typeof active === 'number' ? [active] : active);
  const last = Math.max(-1, ...strongs);
  const past = last >= MAX_MARKS && last < count;
  const shown = Math.min(count, past ? MAX_MARKS - 1 : MAX_MARKS);
  let from = 0;
  const add = (index: number): void => {
    const { start, end, color } = references[index]!;
    if (![start, end, color].every(Number.isInteger)) return;
    if (start < from || end <= start || end > length || color < 0 || color >= COLORS) return;
    const strong = strongs.has(index) ? ' xlsx-formula-ink-mark--active' : '';
    const className = `xlsx-formula-ink-mark${strong} xlsx-formula-color-${color}`;
    marks.push({ index, start, end, className });
    from = end;
  };
  for (let i = 0; i < shown; i += 1) add(i);
  if (past) add(last);
  return marks;
}

/** Whether two marks are of the same reference at the same place in the text. */
const sameReference = (a: Mark, b: Mark): boolean =>
  a.index === b.index && a.start === b.start && a.end === b.end;

const sameMarks = (a: readonly Mark[], b: readonly Mark[]): boolean =>
  a.length === b.length &&
  a.every((mark, i) => sameReference(mark, b[i]!) && mark.className === b[i]!.className);

const sameParentheses = (
  a: readonly FormulaParenthesis[],
  b: readonly FormulaParenthesis[]
): boolean =>
  a.length === b.length &&
  a.every(({ at, paired }, i) => at === b[i]!.at && paired === b[i]!.paired);

/** The offset of the caret of `input`, or null with no keyboard in it or with selected text. */
function caretOf(input: HTMLTextAreaElement): number | null {
  const { selectionStart: start, selectionEnd: end } = input;
  const focused = (input.getRootNode() as Document | ShadowRoot).activeElement === input;
  return focused && start === end ? start : null;
}

/** Whether the window point `x`, `y` is in `box`. */
const holdsPoint = (box: DOMRect, x: number, y: number): boolean =>
  x >= box.left && x < box.right && y >= box.top && y < box.bottom;

/** Set one style property, when it is not the value that was set last. */
function setStyle(open: OpenInk, el: HTMLElement, name: string, value: string): void {
  let set = open.styles.get(el);
  if (!set) open.styles.set(el, (set = new Map()));
  if (set.get(name) === value) return;
  set.set(name, value);
  el.style.setProperty(name, value);
}

/** The marks in the text of one formula field at a time. @internal */
export class FormulaInk {
  #open: OpenInk | null = null;
  #text = '';
  #marks: readonly Mark[] = [];
  #parentheses: readonly FormulaParenthesis[] = [];
  #caret: ShownCaret | null = null;
  /** The last text that was read for its parentheses: a caret that moves in it reads it once. */
  #read: { readonly text: string; readonly pairs: ParenthesisPairs } | null = null;
  /** Whether the marks are unseen because the text area holds another text. */
  #stale = false;
  readonly #onHover: ((index: number | null) => void) | undefined;
  /** The last window point of a pointer with no button down over the text area. */
  #at: { readonly x: number; readonly y: number } | null = null;
  /** The animation frame that finds the mark at `#at`, or 0. */
  #frame = 0;
  /** The mark under the pointer that `#onHover` heard of last. */
  #over: Mark | null = null;

  /**
   * `onHover` hears which reference has its text under the pointer: its index in the references of
   * the last `show`, or null for none. It is called on a change only, and always with null before
   * an index gets another meaning: when the text changes, and when the marks go. So it can be
   * called during `show` and `clear`.
   */
  constructor(onHover?: (index: number | null) => void) {
    this.#onHover = onHover;
  }

  /**
   * Mark `references` in the text that `input` holds now, and the parentheses at its caret, and
   * remove the previous marks. Give the references in text order, with offsets in `input.value`.
   * Each reference at an index of `active` gets a stronger mark. Call it after each change of the text,
   * the references, or the caret. A call with the same content does no work: the marks follow a
   * scroll, a new size, a new place, and a new text style by themselves. With nothing to mark, it
   * is `clear()`. `typed` is the field with the keyboard, when `input` only shows the same text: its
   * caret, or its selected text, then shows here. Until `input` holds that text, nothing shows.
   */
  show(
    input: HTMLTextAreaElement,
    references: readonly InkReference[],
    active: StrongMarks,
    typed: HTMLTextAreaElement = input,
    pick = false
  ): void {
    const text = input.value;
    if (typed.value !== text) {
      // The framework of the text area renders the new text later in the frame. The layer stays.
      if (this.#open?.input === input) this.#hideStale();
      else this.clear();
      return;
    }
    const usable = input.isConnected && input.parentNode && text.length <= MAX_TEXT;
    const marks = usable ? marksOf(references, active, text.length) : [];
    const parentheses = usable ? this.#parenthesesIn(typed, text, marks) : [];
    const { selectionStart: start, selectionEnd: end } = typed;
    const mirror = typed !== input;
    // The bracket and the words in the formula bar follow the same key action. A selected
    // reference has an outline instead. Never put a bracket on a second copy of the text.
    const point = pick && caretOf(typed) !== null;
    const caret = usable && (mirror || point) ? { start, end, mirror, pick: point } : null;
    if (marks.length === 0 && parentheses.length === 0 && !caret) {
      this.clear();
      return;
    }
    if (this.#open && !this.#holds(this.#open, input)) this.clear();
    const same =
      this.#open &&
      text === this.#text &&
      sameMarks(marks, this.#marks) &&
      sameParentheses(parentheses, this.#parentheses) &&
      caret?.start === this.#caret?.start &&
      caret?.end === this.#caret?.end &&
      caret?.pick === this.#caret?.pick &&
      caret?.mirror === this.#caret?.mirror;
    if (same && !this.#stale) return;
    const changed = text !== this.#text;
    const open = this.#open ?? this.#mount(input);
    if (!same) {
      this.#draw(open, text, marks, parentheses);
      this.#drawCaret(open, text, caret);
    }
    this.#align();
    // Another text moved under a pointer at rest: only the next move of the pointer points again.
    if (changed) this.#leave();
    else this.#keepOver();
  }

  /** Remove the marks, and stop each listener: the edit closed, or its text is no formula. */
  clear(): void {
    this.#read = null;
    const open = this.#open;
    if (!open) return;
    this.#open = null;
    this.#text = '';
    this.#marks = [];
    this.#parentheses = [];
    this.#caret = null;
    this.#stale = false;
    for (const stop of open.stops) stop();
    open.anchor.remove();
    this.#leave(open.win);
  }

  /** The parentheses to mark for the caret of `input`: none inside the mark of a reference. */
  #parenthesesIn(
    input: HTMLTextAreaElement,
    text: string,
    marks: readonly Mark[]
  ): readonly FormulaParenthesis[] {
    const caret = caretOf(input);
    if (caret === null || !besideParenthesis(text, caret)) return [];
    if (this.#read?.text !== text) this.#read = { text, pairs: parenthesisPairs(text) };
    const found = parenthesesAt(text, caret, this.#read.pairs);
    const marked = ({ at }: FormulaParenthesis): boolean =>
      marks.some(({ start, end }) => start <= at && at < end);
    return found.some(marked) ? [] : found;
  }

  /** Whether the layer is still beside `input`, in the window that its listeners belong to. */
  #holds(open: OpenInk, input: HTMLTextAreaElement): boolean {
    return (
      open.input === input &&
      input.isConnected &&
      open.anchor.parentNode === input.parentNode &&
      open.win === hostWindowOf(input)
    );
  }

  #mount(input: HTMLTextAreaElement): OpenInk {
    const doc = input.ownerDocument;
    const box = (name: string): HTMLElement => {
      const el = doc.createElement('div');
      el.className = name;
      return el;
    };
    const anchor = box('xlsx-formula-ink');
    anchor.setAttribute('aria-hidden', 'true');
    anchor.setAttribute('inert', '');
    anchor.setAttribute('translate', 'no');
    const view = box('xlsx-formula-ink-view');
    const copy = box('xlsx-formula-ink-text');
    view.append(copy);
    anchor.append(view);
    input.after(anchor);
    const open: OpenInk = {
      input,
      win: hostWindowOf(input),
      anchor,
      view,
      copy,
      gaps: [],
      spans: [],
      cuts: [],
      caret: null,
      styles: new Map(),
      stops: [],
      extra: { x: 0, y: 0 },
    };
    this.#open = open;
    this.#listen(open);
    return open;
  }

  #listen({ input, win, stops }: OpenInk): void {
    // The text can move under a pointer at rest, so each of these also looks for its mark again.
    const align = (): void => {
      this.#align();
      this.#aim();
    };
    const on = (target: EventTarget, type: string, run: (e: Event) => void): void => {
      target.addEventListener(type, run, { passive: true });
      stops.push(() => target.removeEventListener(type, run));
    };
    on(input, 'scroll', () => {
      this.#scroll();
      this.#aim();
    });
    if (this.#onHover) {
      on(input, 'pointermove', (e) => this.#move(e as PointerEvent));
      for (const type of ['pointerleave', 'pointercancel', 'blur'])
        on(input, type, () => this.#leave());
    }
    // The marks of the old text go at once, also when the caller reads the new text later.
    on(input, 'input', () => {
      if (input.value !== this.#text) this.#hideStale();
    });
    on(win, 'resize', align);
    // A font that loads late changes the text, and often not the size of the text area.
    const fonts = input.ownerDocument.fonts as FontFaceSet | undefined;
    if (typeof fonts?.addEventListener === 'function') on(fonts, 'loadingdone', align);
    if (typeof win.ResizeObserver === 'function') {
      const sizes = new win.ResizeObserver(align);
      sizes.observe(input);
      stops.push(() => sizes.disconnect());
    }
    // The grid moves the cell editor and sets its font after a scroll and a zoom.
    if (typeof win.MutationObserver === 'function') {
      const places = new win.MutationObserver(align);
      places.observe(input, { attributes: true, attributeFilter: PLACE_ATTRIBUTES });
      stops.push(() => places.disconnect());
    }
  }

  /** Put the text and its marks in the copy. A node that shows the same as before stays as it is. */
  #draw(
    { input, copy, gaps, spans, cuts }: OpenInk,
    text: string,
    marks: readonly Mark[],
    parentheses: readonly FormulaParenthesis[]
  ): void {
    const doc = input.ownerDocument;
    // The text node that a parenthesis was cut from gets its whole text back below.
    for (const node of cuts.splice(0)) node.remove();
    while (spans.length > marks.length) {
      spans.pop()!.remove();
      gaps.pop()!.remove();
    }
    if (gaps.length === 0) {
      gaps.push(doc.createTextNode(''));
      copy.append(gaps[0]!);
    }
    while (spans.length < marks.length) {
      const span = doc.createElement('span');
      const gap = doc.createTextNode('');
      copy.append(span, gap);
      spans.push(span);
      gaps.push(gap);
    }
    let from = 0;
    marks.forEach(({ start, end, className }, i) => {
      const gap = text.slice(from, start);
      const marked = text.slice(start, end);
      if (gaps[i]!.data !== gap) gaps[i]!.data = gap;
      const span = spans[i]!;
      if (span.textContent !== marked) span.textContent = marked;
      if (span.className !== className) span.className = className;
      from = end;
    });
    // A text area shows an empty line after a last line break, and a block of text does not. One
    // more line break gives the copy that line, and adds no line to another text.
    const rest = `${text.slice(from)}\n`;
    const last = gaps[marks.length]!;
    if (last.data !== rest) last.data = rest;
    // The last one first, so an offset in a text node stays right for the one before it.
    for (const { at, paired } of [...parentheses].reverse()) {
      const before = marks.filter((mark) => mark.end <= at).length;
      const gap = gaps[before]!;
      const cut = at - (marks[before - 1]?.end ?? 0);
      const span = doc.createElement('span');
      span.className = `xlsx-formula-ink-pair${paired ? '' : ' xlsx-formula-ink-pair--alone'}`;
      span.textContent = text[at]!;
      const tail = doc.createTextNode(gap.data.slice(cut + 1));
      gap.data = gap.data.slice(0, cut);
      gap.after(span, tail);
      cuts.push(span, tail);
    }
    this.#text = text;
    this.#marks = marks;
    this.#parentheses = parentheses;
  }

  /** Keep the bracket separate from the text marks. It must not blink with a mirrored caret. */
  #drawCaret(open: OpenInk, text: string, caret: ShownCaret | null): void {
    open.caret?.remove();
    [open.caret, this.#caret] = [null, caret];
    if (!caret) return;
    const doc = open.input.ownerDocument;
    const { start, end } = caret;
    const at = doc.createElement('span');
    if (caret.mirror) at.className = `xlsx-formula-ink-${start === end ? 'caret' : 'selection'}`;
    if (caret.pick) {
      at.classList.add('xlsx-formula-ink-point');
      // At the end of a long line the caret can reach the edge of the field.
      // Put the bracket on the side with text. Keep it after a new line.
      if (start > 0 && text[start - 1] !== '\n' && (end === text.length || text[end] === '\n'))
        at.classList.add('xlsx-formula-ink-point--end');
    }
    at.textContent = text.slice(start, end);
    open.caret = doc.createElement('div');
    open.caret.className = caret.mirror ? 'xlsx-formula-ink-over' : 'xlsx-formula-ink-key';
    open.caret.append(text.slice(0, start), at, `${text.slice(end)}\n`);
    open.copy.append(open.caret);
  }

  #hideStale(): void {
    this.#stale = true;
    if (this.#open) setStyle(this.#open, this.#open.view, 'visibility', 'hidden');
    this.#leave();
  }

  /** Follow a mouse or a pen. A touch has no hover, and a pressed button selects text. */
  #move(e: PointerEvent): void {
    if (e.pointerType === 'touch' || e.buttons !== 0) {
      this.#leave();
      return;
    }
    this.#at = { x: e.clientX, y: e.clientY };
    this.#aim();
  }

  /** Find the mark under the pointer in the next frame, once for all the changes before it. */
  #aim(): void {
    const open = this.#open;
    if (!open || !this.#at || this.#frame) return;
    this.#frame = open.win.requestAnimationFrame(() => {
      this.#frame = 0;
      this.#report(this.#markAt());
    });
  }

  /** The mark whose text is under the pointer, or null. */
  #markAt(): Mark | null {
    const [open, at] = [this.#open, this.#at];
    if (!open || !at || !this.#holds(open, open.input) || open.input.value !== this.#text)
      return null;
    if (open.view.style.visibility === 'hidden') return null;
    const holds = (box: DOMRect): boolean => holdsPoint(box, at.x, at.y);
    // A mark can be in the part of the text that the scroll put outside the text area.
    if (!holds(open.view.getBoundingClientRect())) return null;
    // A reference that wraps has a box on each of its lines.
    const i = open.spans.findIndex((span) => [...span.getClientRects()].some(holds));
    return this.#marks[i] ?? null;
  }

  /** The reference whose text is under the pointer. */
  get hovered(): number | null {
    return this.#over?.index ?? null;
  }

  /** A key puts the caret in control until the pointer moves over the text again. */
  useCaret(): void {
    if (this.#at) this.#leave();
  }

  /** No pointer is over the text area. `win`: the window of a layer that is closed already. */
  #leave(win = this.#open?.win): void {
    this.#at = null;
    if (this.#frame) win?.cancelAnimationFrame(this.#frame);
    this.#frame = 0;
    this.#report(null);
  }

  /** Keep the hover after a new `show` of the same text, when its reference is still the same. */
  #keepOver(): void {
    const over = this.#over;
    if (over) this.#report(this.#marks.find((mark) => sameReference(mark, over)) ?? null);
    this.#aim();
  }

  #report(mark: Mark | null): void {
    const was = this.#over?.index ?? null;
    const now = mark?.index ?? null;
    this.#over = mark;
    if (now !== was) this.#onHover?.(now);
  }

  #scroll(): void {
    const open = this.#open;
    if (!open) return;
    const { scrollLeft, scrollTop } = open.input;
    setStyle(open, open.copy, 'transform', `translate(${px(-scrollLeft)}, ${px(-scrollTop)})`);
  }

  /** Put the copy over the text with the text style of now, and show it when the two agree. */
  #align(): void {
    const open = this.#open;
    if (!open) return;
    const { input, win, anchor, view, copy } = open;
    if (!this.#holds(open, input)) {
      this.clear();
      return;
    }
    if (input.value !== this.#text) {
      this.#hideStale();
      return;
    }
    this.#stale = false;
    // Every read of the text area comes before the first write, so its layout is read once.
    const style = win.getComputedStyle(input);
    const seen = style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0';
    if (!seen) {
      setStyle(open, view, 'visibility', 'hidden');
      return;
    }
    const looks = TEXT_STYLE.map((name) => [name, style.getPropertyValue(name)] as const);
    const zIndex = style.zIndex;
    const pad = (a: string, b: string): number => (parseFloat(a) || 0) + (parseFloat(b) || 0);
    // The copy can leave out the padding at the end of a text that is too long for its box.
    const slackX = pad(style.paddingLeft, style.paddingRight) + 2;
    const slackY = pad(style.paddingTop, style.paddingBottom) + 2;
    const { scrollWidth, scrollHeight, clientLeft, clientTop, clientWidth, clientHeight } = input;
    const field = input.getBoundingClientRect();
    const scale = windowScale(input);
    // The layout sizes are whole pixels. The box gives the fraction, which decides a line wrap.
    const fraction = field.width / scale.x - input.offsetWidth;
    const base = {
      x: input.offsetLeft - anchor.offsetLeft + clientLeft,
      y: input.offsetTop - anchor.offsetTop + clientTop,
    };

    const place = (): void => {
      setStyle(open, view, 'left', px(base.x + open.extra.x));
      setStyle(open, view, 'top', px(base.y + open.extra.y));
    };
    setStyle(open, anchor, 'z-index', zIndex);
    setStyle(open, view, 'width', px(clientWidth + fraction));
    setStyle(open, view, 'height', px(clientHeight));
    open.caret?.toggleAttribute('data-overflow', scrollWidth > clientWidth);
    for (const [name, value] of looks) setStyle(open, copy, name, value);
    this.#scroll();
    place();

    // One layout of the layer: where it stands, and whether its text has the size of the field's.
    const layer = view.getBoundingClientRect();
    open.extra = {
      x: open.extra.x + (field.left - layer.left) / scale.x + clientLeft,
      y: open.extra.y + (field.top - layer.top) / scale.y + clientTop,
    };
    const agrees =
      Math.abs(scale.x / scale.y - 1) < 0.1 &&
      Math.abs(copy.scrollWidth - scrollWidth) <= slackX &&
      Math.abs(copy.scrollHeight - scrollHeight) <= slackY;
    place();
    setStyle(open, view, 'visibility', agrees ? '' : 'hidden');
  }
}
