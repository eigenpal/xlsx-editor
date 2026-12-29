// The cell editor: a text input over the active cell, the editing projection of task 7.2.
//
// It is only a projection of one cell of one revision. It holds the text that the user types,
// and on commit it hands the text to the editor, which turns it into one store transaction or a
// typed refusal. A refused commit keeps the editor open with the text, so an edit is never
// dropped without a word (AGENTS.md, "Editing projections").
//
// Keys: Enter commits and moves down (Shift+Enter up), Tab commits and moves right (Shift+Tab
// left), Escape cancels, Alt+Enter adds a line break. An edit that started by typing commits and
// moves on an arrow key; an edit that started with F2 moves the caret, and F2 switches between
// the two, as Control+E does in a formula. In a formula that waits for a reference, the arrow key of
// a typed edit picks a cell first, and that of an F2 edit does so after a typed operator
// (`formula-arrows.ts`). In an open list of functions and names, Left and Right move the caret, and
// no arrow key commits before the text changes (`keepCaret`). After a commit refused the text of a
// formula, an arrow key that picks no cell also moves the caret until the text changes. A correction
// inside the text keeps the caret through the change, as with F2. While an
// input method composes, no key commits or cancels.
// The history keys (`historyShortcutOf`) belong to the input's own undo: they never reach the store
// history, and never cancel or close the edit. A first character that the editor sets has no undo step.
//
// The editor covers the whole edited cell, also when the cell is partly out of the window. When
// the cell scrolls out of the window, the editor stays focused with its text but is not seen
// (`data-offscreen`). The next key in it scrolls the cell back into view first; a key that
// would commit does only that, so an edit never commits to a cell that the user cannot see.
// A window too small to show any part of the cell lets the key act. So does another sheet, which
// shows while the user picks its cells for a formula: a formula bar then shows the text and the
// caret (`formula-stand-in.ts`), and the commit shows the sheet of the cell first.
//
// The field never passes the end of the window: the caret would leave it, and the browser would
// scroll the stage to it, away from the headings. Text that needs more room asks for it
// (`CellEditorHooks.grow`), and scrolls inside the field when there is no more.
//
// The input element comes from the document of the stage it is mounted in (`host-realm.ts`).

import type { GridRange } from '../contracts/index.ts';
import { focusCutMessage } from './chrome-focus.ts';
import { formulaKeyOf } from './field-keys.ts';
import { historyShortcutOf } from './history-shortcut.ts';
import { afterCommand } from './command-boundary.ts';
import { showCaretLine } from './formula-field.ts';
import { MODIFIERS } from './grid-exit.ts';
import type { StageBox } from './grid-surface.ts';
import { rangeRect, type ViewState } from './view-map.ts';
import { fieldRoom, type EditField } from './window-keep.ts';

/** How an edit started: by typing (arrows commit) or with F2 (arrows move the caret). */
export type CellEditMode = 'enter' | 'edit';

/**
 * Where `commitEdit` moves the active cell after the commit: as Enter (`down`), Shift+Enter
 * (`up`), Tab (`right`), and Shift+Tab (`left`).
 *
 * @public
 */
export type EditMove = 'down' | 'up' | 'right' | 'left';

/**
 * The options of `setEditText`.
 *
 * @public
 */
export interface EditTextOptions {
  /**
   * Whether an input method composes in the field that calls `setEditText`. While it is true,
   * each command that would commit the open edit is refused with `composing`.
   */
  readonly composing?: boolean;
}

/** The row and column step of each `EditMove`, with no prototype to read through. */
const EDIT_MOVES: Readonly<Record<EditMove, readonly [number, number]>> = Object.assign(
  Object.create(null) as Record<EditMove, readonly [number, number]>,
  { down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1] } as const
);

/** The row and column step of `move`. Throws a `TypeError` for a value that is not an `EditMove`. */
export function editMoveStep(move: EditMove): readonly [number, number] {
  const step = typeof move === 'string' ? EDIT_MOVES[move] : undefined;
  if (!step) throw new TypeError(`Not an edit move: ${String(move)}`);
  return step;
}

/**
 * Whether a touch that the browser sent to `input` is on the grid beside it. A finger covers more
 * than one point, so a browser can send a tap to a text field near it. The event keeps the point
 * of the tap, and the element at that point is what the user sees there. A tap outside the grid
 * stays with the field, as the browser decides. A mouse has one point, so its target is exact.
 *
 * The cell under the tap becomes the active cell (`x:selection/@activeCell`, `CT_Selection`,
 * ECMA-376 Part 1, 18.3.1.78). The standard does not describe a pointer: `tap-beside.test.ts`
 * holds the rule.
 */
function tapsBeside(e: PointerEvent, input: HTMLElement, stage: HTMLElement): boolean {
  if (e.pointerType !== 'touch') return false;
  const root = input.getRootNode() as Document | ShadowRoot;
  const seen = root.elementFromPoint(e.clientX, e.clientY);
  return seen !== null && seen !== input && stage.contains(seen);
}

/**
 * The most UTF-16 code units of a cell's text that a content field holds. Each layout of a page
 * reads the whole text of its fields, so a longer text shows shortened and read-only there.
 *
 * @public
 */
export const MAX_CONTENT_FIELD_CHARS = 65_536;

/**
 * The start of `text` that a content field holds, with no half of a surrogate pair at its end.
 * A result that is shorter than `text` is only for reading: the edit keeps the complete text.
 *
 * @public
 */
export function contentFieldText(text: string): string {
  if (text.length <= MAX_CONTENT_FIELD_CHARS) return text;
  const last = text.charCodeAt(MAX_CONTENT_FIELD_CHARS - 1);
  const halfPair = last >= 0xd800 && last <= 0xdbff;
  return text.slice(0, halfPair ? MAX_CONTENT_FIELD_CHARS - 1 : MAX_CONTENT_FIELD_CHARS);
}

/**
 * An open cell edit as a delayed command sees it (`delayed-command.ts`): the edit by identity,
 * so an edit that a cancel ended is not the next edit with the same text; the count of the
 * changes of its text and composition; and its text with the selected range of the input.
 */
export interface EditTextMark {
  /** The open edit, by identity. */
  readonly edit: object;
  /** The count of the changes of the cell editor (`CellEditor.changes`). */
  readonly changes: number;
  /** The text of the edit. */
  readonly text: string;
  /** The selected range of the text, in UTF-16 code units: the caret when they are equal. */
  readonly start: number;
  readonly end: number;
}

/** What the cell editor asks of the editor. */
export interface CellEditorHooks {
  /** The command boundary that owns this input for its entire lifetime. */
  readonly owner?: object;
  /**
   * Commit the text, then move the active cell by `move`. `inRange` (Enter and Tab) moves the
   * active cell inside a multi-cell selection and keeps it, as without an edit. Returns false
   * when refused.
   */
  commit(text: string, move: readonly [number, number] | null, inRange?: boolean): boolean;
  cancel(): void;
  /** The text of the editor changed (`typed`: by an input event), or its composition did. */
  change(typed: boolean): void;
  /** Scroll the edited cell into view: the editor is out of the window. */
  reveal(): void;
  /** Paint again: the text needs more room, which a scroll can give (`CellEditor.grown`). */
  grow?(): void;
}

/** A box in the stage, in CSS pixels. */
export interface EditorBox {
  readonly left: number;
  readonly top: number;
  /** The size of the whole cell. */
  readonly width: number;
  readonly height: number;
  /** The font size of the text, in CSS pixels. */
  readonly fontSize: number;
  /** The CSS font family list of the text. */
  readonly fontFamily: string;
  /** The size from the start of the cell to the end of the window: the limit of the field. */
  readonly maxWidth: number;
  readonly maxHeight: number;
  /** Frozen rows or columns leave no room for this cell, even after a scroll. */
  readonly covered: boolean;
  /** Whether a scroll of the grid can raise each limit (`fieldRoom`). */
  readonly moreX: boolean;
  readonly moreY: boolean;
}

/** The height of a field of one line past its text: its padding and border in `editor.css`. */
const FIELD_EDGE_PX = 6;
/** The `line-height` of the field in `editor.css`. */
const FIELD_LINE = 1.2;

/** The box of an editor over the whole of `range` in the window of `map`, in the font of a cell. */
export function editorBox(
  map: ViewState,
  range: GridRange,
  box: StageBox,
  font: { readonly family: string; readonly sizePt: number }
): EditorBox {
  const rect = rangeRect(map, range);
  const room = fieldRoom(map, range, rect);
  const fontSize = font.sizePt * box.scale;
  return {
    left: box.headWidth + rect.x * box.scale,
    top: box.headHeight + rect.y * box.scale,
    width: rect.width * box.scale,
    height: rect.height * box.scale,
    fontSize,
    fontFamily: font.family,
    maxWidth: room.width * box.scale,
    // A row can be lower than its field: one line always shows whole, as a low row needs.
    maxHeight: Math.max(room.height * box.scale, fontSize * FIELD_LINE + FIELD_EDGE_PX),
    covered: room.covered,
    moreX: room.moreX,
    moreY: room.moreY,
  };
}

/** The row and column step of each arrow key. Read it with `Object.hasOwn`. */
export const ARROWS: Readonly<Record<string, readonly [number, number]>> = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
};

let reasonId = 0;

export class CellEditor implements EditField {
  #reason: HTMLSpanElement | undefined;
  readonly input: HTMLTextAreaElement;
  #mode: CellEditMode = 'enter';
  /** The text in which the arrow keys move the caret for now (`keepCaret`), or null. */
  #caretIn: string | null = null;
  #composing = false;
  #open = false;
  #offscreen = false;
  #covered = false;
  /** The box of the last placement of the open edit in the window. */
  #box: EditorBox | undefined;
  #grown = { x: false, y: false };
  /**
   * The count of the changes of the text, the composition, and the opening of the editor: a
   * delayed command compares it, so a change and its undo between the issue and the end of the
   * command still count (`delayed-command.ts`).
   */
  #changes = 0;
  readonly #hooks: CellEditorHooks;
  readonly #off: (() => void)[] = [];

  constructor(stage: HTMLElement, label: string, hooks: CellEditorHooks) {
    this.#hooks = hooks;
    const input = stage.ownerDocument.createElement('textarea');
    input.className = 'xlsx-cell-editor';
    input.name = 'xlsx-cell-editor';
    input.rows = 1;
    input.hidden = true;
    input.spellcheck = false;
    // The text sets its own direction from its first strong character (`dir="auto"`): a text or
    // a formula whose first letter is of a right-to-left script edits right to left, and one
    // whose first letter is of another script edits left to right. The grid stays left to right.
    input.dir = 'auto';
    input.setAttribute('autocomplete', 'off');
    input.setAttribute('autocapitalize', 'off');
    input.setAttribute('aria-label', label);
    stage.append(input);
    this.input = input;
    const on = <K extends keyof HTMLElementEventMap>(
      type: K,
      fn: (e: HTMLElementEventMap[K]) => void
    ) => {
      input.addEventListener(type, fn);
      this.#off.push(() => input.removeEventListener(type, fn));
    };
    on('keydown', (e) => this.#onKey(e));
    on('input', () => {
      this.clearReason();
      this.#changes += 1;
      this.#textTyped();
    });
    on('compositionstart', () => {
      this.#changes += 1;
      this.#composing = true;
      this.#hooks.change(false);
    });
    on('compositionend', () => {
      this.#changes += 1;
      this.#composing = false;
      this.#hooks.change(false);
    });
    // A press inside the editor places the caret; the grid must not take it as a cell press. A tap
    // on a cell beside the editor is a press on that cell, so the grid takes it.
    on('pointerdown', (e) => {
      if (!tapsBeside(e, input, stage)) e.stopPropagation();
    });
  }

  /** Associate the refusal with the field that still holds the user's draft. */
  describeRefusal(text: string): void {
    if (!this.#open) return;
    if (!this.#reason) {
      const reason = this.input.ownerDocument.createElement('span');
      reason.hidden = true;
      reason.id = `xlsx-cell-refusal-${++reasonId}`;
      this.input.after(reason);
      this.#reason = reason;
    }
    this.#reason.textContent = text;
    this.input.setAttribute('aria-invalid', 'true');
    this.input.setAttribute('aria-describedby', this.#reason.id);
  }

  /** The refusal does not show any more, or the text changed: the field has no reason. */
  clearReason(): void {
    if (!this.#reason) return;
    this.input.removeAttribute('aria-invalid');
    this.input.removeAttribute('aria-describedby');
    this.#reason.remove();
    this.#reason = undefined;
  }

  get isOpen(): boolean {
    return this.#open;
  }

  get mode(): CellEditMode {
    return this.#caretIn === this.input.value ? 'edit' : this.#mode;
  }

  /**
   * Let the arrow keys move the caret, as after F2, until the text changes or F2. The user walks
   * through the text from an open list, so the key that leaves the list does not commit the edit, or
   * corrects a formula that a commit refused.
   */
  keepCaret(): void {
    this.#caretIn = this.input.value;
  }

  /** An in-place correction can take several keystrokes, such as putting quotes around a value. */
  correctText(): void {
    this.#mode = 'edit';
    this.#caretIn = null;
  }

  get value(): string {
    return this.input.value;
  }

  /** The count of the changes of the editor (`#changes`). */
  get changes(): number {
    return this.#changes;
  }

  /** The mark of the edit `edit` that this editor shows (`EditTextMark`). */
  mark(edit: object): EditTextMark {
    const { value, selectionStart, selectionEnd } = this.input;
    const start = selectionStart ?? value.length;
    return { edit, changes: this.#changes, text: value, start, end: selectionEnd ?? start };
  }

  /** Whether the edited cell is out of the window, so the editor is not seen. */
  get offscreen(): boolean {
    return this.#offscreen;
  }

  /** A frozen pane keeps the open cell outside the window at every scroll position. */
  get covered(): boolean {
    return this.#covered;
  }

  /** An input method composes in the editor: the composed text belongs to it. */
  get composing(): boolean {
    return this.#composing;
  }

  /**
   * Show the editor with `text` and the caret at the end. With `focus`, it takes the keyboard;
   * without, the keyboard stays where it is, as when the formula bar opens the edit.
   */
  open(text: string, mode: CellEditMode, focus = true): void {
    this.#changes += 1;
    this.#open = true;
    this.#mode = mode;
    this.#caretIn = null;
    this.#composing = false;
    this.#box = undefined;
    this.#grown = { x: false, y: false };
    this.input.value = text;
    this.input.hidden = false;
    if (focus) this.input.focus({ preventScroll: true });
    this.input.setSelectionRange(text.length, text.length);
  }

  /**
   * Replace the text of the open editor, as the formula bar types it. `composed`: the bar starts
   * or ends a composition, which is a change of the edit also when the text stays the same, as
   * the composition events of the input are (`#changes`).
   */
  setText(text: string, composed = false): void {
    if (!this.#open) return;
    if (composed || this.input.value !== text) this.#changes += 1;
    if (this.input.value !== text) {
      this.clearReason();
      this.#caretIn = null;
      this.input.value = text;
    }
  }

  /**
   * Put the editor over the cell, up to the end of the window, or keep it unseen when the cell is
   * out of the window. A field that opens, comes back into the window, or gets less room than
   * before, scrolls its text to the caret: the browser does so only when the caret moves.
   */
  place(box: EditorBox, visible: boolean): void {
    const s = this.input.style;
    s.left = `${box.left}px`;
    s.top = `${box.top}px`;
    // `min-width` wins over `max-width` in CSS, so a cell past the window takes the limit too.
    const limit = (size: number, most: number) =>
      Math.max(0, visible ? Math.min(size, most) : size);
    s.minWidth = `${limit(box.width, box.maxWidth)}px`;
    s.minHeight = `${limit(box.height, box.maxHeight)}px`;
    s.maxWidth = visible ? `${box.maxWidth}px` : '';
    s.maxHeight = visible ? `${box.maxHeight}px` : '';
    s.fontSize = `${box.fontSize}px`;
    s.fontFamily = box.fontFamily;
    const back = this.#offscreen;
    this.#offscreen = !visible;
    this.#covered = !visible && box.covered;
    this.input.toggleAttribute('data-offscreen', !visible);
    this.#grown = { x: false, y: false };
    if (!visible) return;
    const was = this.#box;
    this.#box = box;
    // An unseen field has no limit, so the browser cut its scroll: a field that is back needs it
    // again, also at the same limit. Each axis looks at its own limit, so a scroll of the rows
    // never moves the text along its line.
    const fresh = !was || back;
    const lessX = fresh || box.maxWidth < was.maxWidth;
    const lessY = fresh || box.maxHeight < was.maxHeight;
    if (!(lessX && this.#hidden('x') > 0) && !(lessY && this.#hidden('y') > 0)) return;
    showCaretLine(this.input, true);
    // A scroll that takes room from the open field is the user's: only the opening asks for more.
    if (!was) this.#askRoom();
  }

  /** Another sheet shows: the editor keeps the keyboard and its text, and its next place is new. */
  unseen(): void {
    this.#offscreen = true;
    this.#covered = false;
    this.#grown = { x: false, y: false };
    this.input.toggleAttribute('data-offscreen', true);
  }

  /** The pixels of the text that a field at the limit of its box hides on one axis. */
  #hidden(axis: 'x' | 'y'): number {
    const el = this.input;
    const [size, most, text, shown] =
      axis === 'x'
        ? [el.offsetWidth, this.#box?.maxWidth ?? 0, el.scrollWidth, el.clientWidth]
        : [el.offsetHeight, this.#box?.maxHeight ?? 0, el.scrollHeight, el.clientHeight];
    // The browser rounds each size. A field below its limit hides text only in a browser that
    // does not size it to its text, where more room does not help.
    return size >= most - 1 && text > shown + 1 ? text - shown : 0;
  }

  get naturalWidth(): number {
    return this.input.offsetWidth + this.#hidden('x');
  }

  get naturalHeight(): number {
    return this.input.offsetHeight + this.#hidden('y');
  }

  get grown(): { readonly x: boolean; readonly y: boolean } {
    return this.#grown;
  }

  /** Ask for a paint that gives hidden text more room, when a scroll can and the user types here. */
  #askRoom(): void {
    const box = this.#box;
    const root = this.input.getRootNode() as Document | ShadowRoot;
    if (!box || this.#offscreen || root.activeElement !== this.input) return;
    const x = box.moreX && this.#hidden('x') > 0;
    const y = box.moreY && this.#hidden('y') > 0;
    if (!x && !y) return;
    this.#grown = { x, y };
    this.#hooks.grow?.();
  }

  /** The user typed: ask for room before the listeners change the page, then tell them. */
  #textTyped(): void {
    this.#caretIn = null;
    this.#askRoom();
    this.#hooks.change(true);
  }

  /**
   * Close the editor. An input with the keyboard that hides fires `blur` and `focusout` at once,
   * which can run host code during the current command. Hide the input when
   * that command returns (`afterCommand`), and only when no later edit opened it again.
   */
  close(): void {
    this.clearReason();
    const { owner } = this.#hooks;
    this.#changes += 1;
    this.#open = false;
    this.#composing = false;
    this.#offscreen = false;
    this.#covered = false;
    this.#caretIn = null;
    this.input.removeAttribute('data-offscreen');
    this.input.value = '';
    const root = this.input.getRootNode() as Document | ShadowRoot;
    if (!owner || root.activeElement !== this.input) {
      this.input.hidden = true;
      return;
    }
    const changes = this.#changes;
    afterCommand(owner, () => {
      if (!this.#open && this.#changes === changes) this.input.hidden = true;
    });
  }

  dispose(): void {
    for (const off of this.#off.splice(0)) off();
    this.clearReason();
    this.input.remove();
  }

  #onKey(e: KeyboardEvent): void {
    // F6 and Shift+F6 commit the edit and pass to the adapter, which moves the keyboard to the
    // next region. A refused commit keeps the edit open and the key, but F6 goes to the button of a
    // reason that is cut (`focusCutMessage`).
    const f6 = e.key === 'F6' && !e.altKey && !e.ctrlKey && !e.metaKey;
    if (f6 && this.#open && !e.isComposing && !this.#composing) {
      if (this.#hooks.commit(this.input.value, null)) return;
      if (!e.shiftKey && focusCutMessage(this.input)) e.preventDefault();
    }
    // The grid's own keys never see a key typed in the editor.
    e.stopPropagation();
    if (!this.#open) return;
    // An unseen editor first brings its cell back into view; a key that commits does no more.
    // A window with no room for the cell cannot show it, and does not hold the key back. A modifier
    // key alone scrolls nothing: the user holds it for a press on the cells that show.
    if (this.#offscreen && !MODIFIERS.has(e.key)) {
      this.#hooks.reveal();
      if (!this.#offscreen && !e.isComposing && !this.#composing && this.#commits(e)) {
        e.preventDefault();
        return;
      }
    }
    if (e.isComposing || this.#composing || e.keyCode === 229) return;
    // The history keys belong to the input's own undo while the editor is open: they never
    // step the store history, and never cancel or close the edit.
    if (historyShortcutOf(e)) return;
    const back = e.shiftKey;
    switch (e.key) {
      case 'Enter':
        e.preventDefault();
        if (e.altKey) {
          this.#insertBreak();
          return;
        }
        this.#hooks.commit(this.input.value, [back ? -1 : 1, 0], true);
        return;
      case 'Tab':
        e.preventDefault();
        this.#hooks.commit(this.input.value, [0, back ? -1 : 1], true);
        return;
      case 'Escape':
        e.preventDefault();
        this.#hooks.cancel();
        return;
      case 'F2':
        this.#switchMode(e);
        return;
    }
    // Control+E is F2 in a formula only. In other text it stays a key of the browser.
    const asks = formulaKeyOf(e);
    if (asks === 'switch' && this.input.value.startsWith('=')) return this.#switchMode(e);
    const arrow = this.#arrowCommit(e);
    if (arrow) {
      e.preventDefault();
      this.#hooks.commit(this.input.value, arrow);
    }
  }

  /** The arrow keys commit, or move the caret: the other one of the two. */
  #switchMode(e: KeyboardEvent): void {
    e.preventDefault();
    this.#mode = this.mode === 'enter' ? 'edit' : 'enter';
    this.#caretIn = null;
  }

  /** The move of an arrow key that commits (an edit that started by typing), or null. */
  #arrowCommit(e: KeyboardEvent): readonly [number, number] | null {
    const arrow = Object.hasOwn(ARROWS, e.key) ? ARROWS[e.key]! : null;
    return arrow && this.mode === 'enter' && !e.shiftKey && !e.ctrlKey && !e.metaKey ? arrow : null;
  }

  /**
   * Insert a line break at the caret. `insertText` is the path that the input's own undo
   * records; where the document has no such command or refuses it, the text is set directly,
   * and that break has no undo step in the input.
   */
  #insertBreak(): void {
    const doc = this.input.ownerDocument as Document & {
      execCommand?: (command: string, ui: boolean, value: string) => boolean;
    };
    let done = false;
    try {
      done = typeof doc.execCommand === 'function' && doc.execCommand('insertText', false, '\n');
    } catch {
      done = false;
    }
    if (done) return;
    this.input.setRangeText('\n', this.input.selectionStart, this.input.selectionEnd, 'end');
    this.#textTyped();
  }

  /** Whether a key commits the edit: Enter (not Alt+Enter), Tab, or an arrow that commits. */
  #commits(e: KeyboardEvent): boolean {
    if (e.key === 'Enter') return !e.altKey;
    return e.key === 'Tab' || this.#arrowCommit(e) !== null;
  }
}
