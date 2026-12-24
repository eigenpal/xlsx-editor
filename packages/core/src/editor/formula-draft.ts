// The cell editor and formula bar share a draft. Only a commit writes `x:f` in one transaction
// (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40). A pick on another sheet names that sheet
// (18.17.2.3). The formula bar keeps the original cell and its draft (`formula-stand-in.ts`).
// See `x:selection/@activeCell` (`CT_Selection`, 18.3.1.78). For pointer gestures, see
// `formula-draft.test.ts` and `formula-other-sheet.test.ts`.
//
// Reference colors link the text to the grid. F4 changes the `$` markers. A stored formula
// also shows its references. A press then selects a cell unless it adds a new argument.
// A pick intercepts a press before the grid can move focus. Shift extends the previous pick.
// The platform modifier adds an argument or explains the refusal (`formula-press.ts`).
// A drag always starts from the original text. Cancel, lost capture, a revision, a sheet
// change or removal of the surface restores that text. See `formula-drag.ts` for scrolling.
// Each pick, F4, completion or run of arrow keys takes one undo step. See `formula-cue.ts`
// for the current key action. A press after a syntax error can fill a missing operand.
// Only the focused field takes text. Outside a command, `typeOver` sends an input event.
// Inside a command, set the text directly so a late render cannot reset it.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import type { CellEditing } from './cell-editing.ts';
import { composesKey } from './field-keys.ts';
import { FormulaArrows, markedPick, pickKeyOf } from './formula-arrows.ts';
import { FormulaCue } from './formula-cue.ts';
import { isWhole, OfferedChoices, showChoices } from './formula-choices.ts';
import {
  FormulaDraftHistory,
  liveAt,
  PickOwner,
  typeOver,
  type Draft,
  type EnterText,
  type HistoryKind,
  type LiveReference,
} from './formula-draft-history.ts';
import {
  dragTarget,
  noteScroll,
  REPEAT_MS,
  scrollShowing,
  startDrag,
  type FormulaDrag as Drag,
} from './formula-drag.ts';
import {
  followFormulaField,
  focused,
  showCaretLine,
  showSelectionEnd,
  take,
} from './formula-field.ts';
import { FormulaInk } from './formula-ink.ts';
import { FormulaMenu } from './formula-menu.ts';
import { FormulaOutlines } from './formula-outlines.ts';
import { formulaReferences, pointDraft, toggleFormulaReference } from './formula-point.ts';
import {
  FormulaRefusal,
  pressBase,
  pressKind,
  refusePress,
  type PressBase,
  type PressedDraft,
} from './formula-press.ts';
import { FormulaStandIn } from './formula-stand-in.ts';
import { noteTyping } from './formula-unfinished.ts';
import { MODIFIERS } from './grid-exit.ts';
import { appleContextPress, DRAG_SLOP, TAP_SLOP, type GridPointer } from './grid-pointer.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { capturePointer, listener, type SurfaceElements } from './grid-surface.ts';
import { historyShortcutOf } from './history-shortcut.ts';
import { hostTimers } from './host-realm.ts';
import { hitIn, seenGrid, type ClientPoint, type Hit } from './painted-hit.ts';
import type { FirstPick } from './pick-press.ts';
import { coverMerges, rangeOf, sameCell, selectCell } from './selection.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

const isFormula = (text: string): boolean => text.startsWith('=');

/** The live help of the formula edits of one editor. */
export class FormulaDraft {
  readonly #edits: CellEditing;
  readonly #menu = new FormulaMenu();
  readonly #outlines = new FormulaOutlines();
  readonly #standIn = new FormulaStandIn();
  readonly #ink = new FormulaInk((index) => {
    this.#inkReference = index;
    this.#draw();
  });
  /** The mounted formula bar fields, each with the removal of its listeners. */
  readonly #bars = new Map<HTMLTextAreaElement, () => void>();
  #surface: {
    readonly els: SurfaceElements;
    readonly pointer: GridPointer;
    readonly snapshot: XlsxEditorInstance['snapshot'];
  } | null = null;
  #drag: Drag | null = null;
  readonly #timers = hostTimers(() => this.#surface?.els.stage);
  /** The timer of the next step of a drag that rests outside the cells. */
  #timer: number | null = null;
  #tap: { readonly pointerId: number; readonly at: ClientPoint } | null = null;
  /** The last press, when the draft took it: its `mousedown` and `dblclick` do nothing. */
  #took: PointerEvent | null = null;
  #live: LiveReference | null = null;
  readonly #owner = new PickOwner();
  readonly #refusal = new FormulaRefusal();
  /** The last place of a pointer at rest or in motion over the grid, with no button down. */
  #at: ClientPoint | null = null;
  #hover: GridRange | null = null;
  /** The last answer of `#hoverRange`, for the same draft and cell. */
  #hovered: (Draft & { readonly cell: GridPoint; readonly range: GridRange | null }) | null = null;
  readonly #history = new FormulaDraftHistory();
  readonly #arrows: FormulaArrows;
  readonly #cue: FormulaCue;
  /** An arrow key picked since the last paint: that paint shows its cell. */
  #picked = false;
  #writing = false;
  /** The last write went through the field's own undo list. */
  #entered = false;
  /** Escape did something here: its repeats never cancel the edit. */
  #escaped = false;
  readonly #choices = new OfferedChoices();
  #references: ReturnType<typeof formulaReferences> = [];
  /** What `#references` was read from: the text, the shown sheet, and the sheet of the edit. */
  #referencesOf: string | null = null;
  #caretReference: number | null = null;
  /** The field did not show the text of now yet: the next paint looks once more. */
  #late = false;
  /** The reference whose text is under the pointer: its outline is the strong one. */
  #inkReference: number | null = null;

  constructor(edits: CellEditing) {
    this.#edits = edits;
    this.#cue = new FormulaCue(edits.host, showSelectionEnd);
    this.#arrows = new FormulaArrows(edits, this.#history, {
      open: (field) => {
        const draft = field === this.#field() ? this.#draftIn(field) : null;
        if (!draft || this.#choices.rows.length > 0) return null;
        const [held, stops] = [this.#refusal.held()?.code ?? null, this.#refusal.stops(draft.text)];
        const stored = this.#surface?.snapshot().activeCell?.content ?? '';
        return { draft, live: this.#liveIn(draft), held, stops, stored };
      },
      // A drag that still runs is the step before the key.
      end: () => this.#end(),
      write: (field, next, enter) => (this.#write(field, next, enter) ? this.#entered : null),
      place: (field, next) => void this.#write(field, next, 'place'),
      picked: (live, words) => {
        [this.#live, this.#picked] = [live, true];
        edits.host.publishDraft();
        this.#refresh();
        this.#cue.tell(live.text, words);
      },
      switched: (text, uses) => {
        this.#showKeys(uses);
        this.#cue.switched(text, uses);
      },
    });
  }

  // ------------------------------------------------------------------ lifecycle

  /** Listen on a mounted surface, before the grid pointer does. Returns the removal. */
  attach(
    els: SurfaceElements,
    pointer: GridPointer,
    editor: Pick<XlsxEditorInstance, 'subscribe' | 'snapshot'>
  ): () => void {
    this.#surface = { els, pointer, snapshot: () => editor.snapshot() };
    pointer.formula = this;
    const { stage } = els;
    const offs: (() => void)[] = [];
    const on = listener(offs);
    on(stage, 'pointerdown', (e) => this.#down(e), { capture: true });
    on(stage, 'pointermove', (e) => this.#move(e), { capture: true });
    on(stage, 'pointerup', (e) => this.#up(e), { capture: true });
    on(stage, 'pointercancel', (e) => this.#lost(e), { capture: true });
    on(stage, 'lostpointercapture', (e) => this.#lost(e), { capture: true });
    on(
      stage,
      'pointerleave',
      (e) => {
        if (e.target === stage) this.#hoverTo(null);
      },
      { capture: true }
    );
    on(
      stage,
      'mousedown',
      (e) => {
        // A secondary press on another sheet, and one that the draft took, keep the keyboard there.
        if (e.button === 2 && this.#edits.visiting && this.#onGrid(e)) return e.preventDefault();
        if (!this.#took || !this.#onGrid(e)) return;
        e.preventDefault();
        this.#counted(this.#took, e.detail);
      },
      { capture: true }
    );
    on(
      stage,
      'dblclick',
      (e) => {
        if (this.#took && this.#onGrid(e)) take(e);
      },
      { capture: true }
    );
    const input = stage.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor');
    if (input) offs.push(this.#listen(input));
    offs.push(editor.subscribe(() => this.#refresh()));
    return () => {
      for (const off of offs) off();
      this.reset();
      this.#clear();
      this.#standIn.clear();
      if (pointer.formula === this) pointer.formula = null;
      this.#surface = null;
    };
  }

  /** Take `field` as a formula bar field of the editor, or release it. */
  bar(field: HTMLTextAreaElement, mounted: boolean): void {
    if (this.#drag?.field === field && !mounted) this.#cancel(true);
    this.#bars.get(field)?.();
    this.#bars.delete(field);
    if (mounted) this.#bars.set(field, this.#listen(field));
    this.#refresh();
  }

  #listen(field: HTMLTextAreaElement): () => void {
    return followFormulaField(field, {
      keydown: (e) => this.#key(field, e),
      input: (e) => this.#input(field, e),
      refresh: () => this.#refresh(),
      away: (to) => {
        if (this.#edits.editing && ![this.#edits.input, ...this.#bars.keys()].some((f) => f === to))
          this.#history.away(field, to);
      },
      blur: () => {
        if (this.#drag?.field !== field) return;
        this.#drag.at = null;
        this.#still();
      },
    });
  }

  /** The open edit, by identity. */
  get #edit(): object | null {
    return this.#edits.textMark?.edit ?? null;
  }

  /** Follow what the user types. The editor tells the new draft later, through `subscribe`. */
  #input(field: HTMLTextAreaElement, e: Event): void {
    const kind = (e as Partial<InputEvent>).inputType ?? '';
    this.#history.noted(field, kind);
    if (this.#history.quiet) return e.stopImmediatePropagation();
    if (this.#writing) return;
    // Text typed during a drag comes after its reference, which stays.
    if (this.#drag?.field === field && !kind.startsWith('history')) this.#end(false);
    const crossed = this.#history.input(this.#edit, field, kind);
    if (crossed) {
      if (crossed.to) field.setSelectionRange(crossed.to.start, crossed.to.end);
      this.#live = crossed.live;
    }
    this.#choices.typed(noteTyping(this.#edits, field, kind) ? field.selectionEnd : null);
    this.#arrows.changed(field.value, field.selectionStart, field.selectionEnd, kind);
  }

  /** The grid painted: the outlines follow its geometry. */
  painted(): void {
    if (this.#late) {
      this.#refresh();
      this.#late = false;
    }
    this.#hover = this.#hoverRange();
    this.#draw();
    // The edited cell can leave the window or come back, and the catalog can change.
    if (this.#referencesOf && !this.#writing) this.#showKeys();
    const [drag, grid] = [this.#drag, this.#surface?.pointer.seen];
    if (drag && grid && noteScroll(drag, grid)) this.#surface!.pointer.picks.scrolled();
    this.#rest();
    this.#picked = false;
  }

  /** The view or the store changed: another sheet, revision, zoom, or mode ends the drag. */
  sync(): void {
    this.#hovered = null;
    if (this.#drag && this.#drag.state !== this.#surface?.pointer.state) this.#cancel(true);
  }

  /** The workbook or the surface goes: no gesture stays. */
  reset(): void {
    this.#cancel(true);
    this.#tap = null;
    this.#took = null;
    this.#live = null;
    this.#at = null;
  }

  /** Whether a press or its drag writes a reference now: the view then stays where it is. */
  get dragging(): boolean {
    return this.#drag !== null;
  }

  /** Whether the next paint shows the picked cells, not the room that the text of the edit needs. */
  get pointing(): boolean {
    return this.dragging || this.#picked;
  }

  // ------------------------------------------------------------------ the draft

  /** The field with the keyboard, also a read-only one, or null. */
  #focused(): HTMLTextAreaElement | null {
    for (const field of [this.#edits.input, ...this.#bars.keys()])
      if (field && focused(field)) return field;
    return null;
  }

  /** The formula bar field with the keyboard in an open edit (on another sheet, the last), or null. */
  get openBar(): HTMLTextAreaElement | null {
    const { editing, visiting } = this.#edits;
    const field = this.#focused() ?? (visiting ? this.#history.field : null);
    return editing && field && this.#bars.has(field) ? field : null;
  }

  /** The draft of the field with the keyboard, as a press finds it (`#draftIn`), or null. */
  get open(): Omit<PressedDraft, 'sheet'> | null {
    const draft = this.#draftIn(this.#field());
    return draft && this.#pressed(draft);
  }

  /** The sheet of the edit shows again for its tab: the next pick there can replace any reference. */
  keep(): void {
    this.#owner.keep(this.#edit, this.open?.draft);
  }

  #pressed(draft: Draft): Omit<PressedDraft, 'sheet'> {
    const held = this.#refusal.held(draft);
    return { draft, live: this.#liveIn(draft), held, edits: this.#edits };
  }

  /** Whether a formula bar field shows the draft while the edited cell is out of view. */
  get hasBar(): boolean {
    return [...this.#bars.keys()].some((field) => field.isConnected && !field.readOnly);
  }

  /** The field with the keyboard that can change the draft, or null. */
  #field(): HTMLTextAreaElement | null {
    const field = this.#focused();
    return field?.readOnly ? null : field;
  }

  /**
   * The formula in `field`, or null: no formula, text that is not the open edit, or text of an
   * input method. A formula bar field with no open edit shows the stored formula. Selected text
   * is a draft there, and so is the caret after a pick that changed no text. The caret alone is one
   * only for a press (`pressed`), which `pressBase` limits.
   */
  #draftIn(field: HTMLTextAreaElement | null, pressed = false): Draft | null {
    if (!field || this.#edits.composing || !isFormula(field.value)) return null;
    const { value: text, selectionStart: start, selectionEnd: end } = field;
    const open = this.#edits.draft;
    const draft = this.#owner.marked(this.#edit, { text, start, end });
    const at = pressed || this.#liveIn(draft) !== null;
    const shown = at && this.#bars.has(field) && this.#surface?.snapshot().activeCell?.content;
    return (open ?? (start < end ? text : shown)) === text ? draft : null;
  }

  /** The live reference while `draft` is as the last press left it. */
  #liveIn(draft: Draft): LiveReference | null {
    return liveAt(this.#live, draft);
  }

  /** `base` with a reference to `range` of the shown sheet, or null when it takes none. */
  #point(base: Draft, range: GridRange, movingCell?: GridPoint): Draft | null {
    const sheet = this.#edits.target?.entry.name;
    return sheet === undefined
      ? null
      : pointDraft(base, range, sheet, movingCell, this.#edits.home?.name);
  }

  /**
   * Put `next` in the field and in the open edit. `enter`: how the field takes the text, or null
   * from inside a command. `'place'`: the field has the text, so only its selection changes, and no
   * edit opens. False when the cell cannot be edited: the field then keeps its text and its selection.
   */
  #write(field: HTMLTextAreaElement, next: Draft, enter: EnterText | 'place' | null): boolean {
    const { value: was, selectionStart, selectionEnd } = field;
    this.#writing = true;
    try {
      const place = enter === 'place';
      this.#entered = !place && !!enter && focused(field) && enter(field, next.text);
      if (!place && (this.#edits.draft !== next.text || field.value !== next.text)) {
        // A formula bar field first: a framework that renders the text then finds it there, and
        // keeps the caret. The cell editor takes its text from the edit, which counts the change.
        if (field !== this.#edits.input) field.value = next.text;
        if (!this.#edits.typeInBar(next.text, false).ok) {
          if (field.value !== was) field.value = was;
          field.setSelectionRange(selectionStart, selectionEnd);
          return false;
        }
      }
      field.setSelectionRange(next.start, next.end);
      showCaretLine(field, true);
    } finally {
      this.#writing = false;
    }
    this.#choices.typed(noteTyping(this.#edits, field, 'history') ? field.selectionEnd : null);
    this.#arrows.changed(next.text, next.start, next.end);
    return true;
  }

  /** Type `after` in `field` as one undo step. `afterLive`: its live reference. */
  #enter(field: HTMLTextAreaElement, after: Draft, afterLive: LiveReference | null): void {
    // A drag that still runs is the step before this one, and its reference stays.
    this.#end();
    const { value: text, selectionStart: start, selectionEnd: end } = field;
    const before = { text, start, end };
    const live = this.#liveIn(before);
    if (!this.#write(field, after, typeOver)) return;
    const native = this.#entered;
    this.#history.wrote(this.#edit, { field, before, live, after, afterLive, native });
    this.#arrows.allow(after);
    if (afterLive) this.#live = afterLive;
    this.#edits.host.publishDraft();
    this.#refresh();
  }

  // ------------------------------------------------------------------ the pointer

  /** Whether an event is on the grid, not on the cell editor or a popup in the stage. */
  #onGrid(e: Event): boolean {
    const { els } = this.#surface ?? {};
    const target = e.target as Node | null;
    return !!els && (target === els.stage || els.grid.contains(target));
  }

  /** What is at a window point. The corner of the sheet gives its first cell. */
  #hit(at: ClientPoint): { readonly kind: Hit['kind']; readonly cell: GridPoint } | null {
    const grid = this.#surface?.pointer.seen;
    return grid ? { cell: { row: 0, col: 0 }, ...hitIn(seenGrid(grid), at) } : null;
  }

  /** What a press at `cell` does (`PressBase`): the press `e` on `on`, or a plain one on a cell. */
  #baseAt(draft: Draft, cell: GridPoint, e?: PointerEvent, on: Hit['kind'] = 'cells'): PressBase {
    const kind = e ? pressKind(e, this.#surface?.els.stage, on) : 'point';
    const sheet = this.#edits.target?.entry.name;
    if (!kind || sheet === undefined) return null;
    return pressBase({ ...this.#pressed(draft), sheet }, cell, kind, e?.shiftKey);
  }

  /** Both points already name the first cell of any merge that contains them. */
  #cells(anchor: GridPoint, to: GridPoint): GridRange {
    if (sameCell(to, anchor)) return { start: anchor, end: anchor };
    return coverMerges(rangeOf(anchor, to), this.#edits.merges);
  }

  #down(e: PointerEvent): void {
    this.#took = null;
    this.#tap = null;
    // The release of an earlier drag never came.
    this.#cancel();
    const stage = this.#surface?.els.stage;
    if (e.button !== 0 || !this.#onGrid(e) || appleContextPress(e, stage)) return;
    const draft = this.#draftIn(this.#field(), true);
    const hit = draft && this.#hit(e);
    if (!hit || !this.#baseAt(draft!, hit.cell, e, hit.kind)) return;
    // A touch pans the sheet, and points only with a tap, at release.
    if (e.pointerType === 'touch') {
      e.stopImmediatePropagation();
      this.#tap = { pointerId: e.pointerId, at: { clientX: e.clientX, clientY: e.clientY } };
      return;
    }
    // The grid takes a press whose cell cannot be edited.
    if (!this.#press(e)) return;
    // Not `preventDefault`: the canceled `mousedown` keeps the focus, as for the chrome.
    e.stopImmediatePropagation();
    if (this.#drag) capturePointer(stage!, e.pointerId);
  }

  /**
   * The browser counted the clicks of a press that the draft took. A repeated press on a grid that
   * moved takes the cell of the first one (`pick-press.ts`).
   */
  #counted(press: PointerEvent, count: number): void {
    const { picks } = this.#surface!.pointer;
    const field = this.#field();
    const first = count > 1 ? picks.again() : null;
    if (!field || !first) return;
    if (this.#drag) this.#cancel(false, true);
    else if (picks.changed(field.value)) {
      // The step of a tap ended at its release.
      if (this.#stepHistory(field, 'undo')) this.#history.forgetRedo(field.value);
    } else {
      // The refusal of this press goes when the cell of the first one needs none.
      const draft = this.#draftIn(field, true);
      const base = draft && this.#baseAt(draft, first.cell, press);
      if (!base || typeof base === 'string') return;
      this.#allow();
    }
    if (!this.#press(press, first)) picks.release();
    else if (press.pointerType === 'touch') this.#release();
  }

  /**
   * Write the reference of a press, and start its drag. A press that would drop a reference that the
   * user keeps only says so. False when the draft did not take the press. `first`: the press repeats
   * that one.
   */
  #press(e: PointerEvent, first?: FirstPick): boolean {
    const field = this.#field();
    const before = this.#draftIn(field, true);
    const grid = this.#surface?.pointer.seen;
    const hit = first ? { kind: 'cells' as const, cell: first.cell } : this.#hit(e);
    if (!field || !before || !hit || !grid) return false;
    const { cell } = hit;
    const pressed = selectCell(this.#edits.target?.sheet ?? 0, cell, this.#edits.merges);
    let anchor = pressed.active;
    const base = this.#baseAt(before, anchor, e, hit.kind);
    if (!base) return false;
    const { pointer } = this.#surface!;
    pointer.leave();
    if (!first) pointer.picks.start(e, pressed, hit.kind !== 'cells', before);
    if (base === 'refused' || base === 'held') {
      refusePress(this.#edits, base);
      return !!(this.#took = e);
    }
    const live = this.#liveIn(before);
    // Shift extends on the sheet of the anchor only.
    const same = live?.sheet === this.#edits.target?.entry.partName;
    if (base.from) anchor = base.from;
    else if (e.shiftKey && live && same && this.#point(base, this.#cells(live.anchor, anchor)))
      anchor = live.anchor;
    // Before the write, which can clear a message. A tap has no drag to hold the grid for.
    if (e.pointerType !== 'touch') pointer.picks.hold(e, first?.seen);
    const { state } = pointer;
    this.#drag = startDrag(e, grid.map, { field, before, live, base, anchor, state, cell });
    [this.#hover, this.#at] = [null, null];
    this.#took = this.#dragTo(cell) ? e : null;
    if (this.#took) pointer.picks.wrote(this.#live!);
    else this.#ended();
    this.#refresh();
    return !!this.#took;
  }

  /** Write the reference from the anchor of the drag to `cell`. */
  #dragTo(cell: GridPoint): boolean {
    const drag = this.#drag!;
    const movingCell = selectCell(0, cell, this.#edits.merges).active;
    const next = this.#point(drag.base, this.#cells(drag.anchor, movingCell), movingCell);
    if (!next) return false;
    const { text } = next;
    const caret = next.end + (drag.base.after ?? 0);
    const enter: EnterText = (_field, to) => this.#history.retype(drag, to);
    if (!this.#write(drag.field, { text, start: caret, end: caret }, enter)) return false;
    drag.native = this.#entered;
    drag.text = text;
    drag.words = text.slice(next.start, next.end).replaceAll('$', '');
    this.#arrows.allow({ text, start: caret, end: caret });
    const sheet = this.#edits.target?.entry.partName;
    this.#live = drag.last = { text, caret, base: drag.base, anchor: drag.anchor, sheet };
    return true;
  }

  #move(e: PointerEvent): void {
    const tap = this.#tap;
    if (
      tap?.pointerId === e.pointerId &&
      Math.hypot(e.clientX - tap.at.clientX, e.clientY - tap.at.clientY) > TAP_SLOP
    )
      this.#tap = null;
    const drag = this.#drag;
    if (!drag) {
      const over = e.buttons === 0 && e.pointerType !== 'touch' && this.#onGrid(e);
      this.#hoverTo(over ? { clientX: e.clientX, clientY: e.clientY } : null);
      return;
    }
    if (drag.pointerId !== e.pointerId) return;
    // The button went up where no event reached the grid.
    if ((e.buttons & 1) === 0) return this.#cancel();
    e.stopImmediatePropagation();
    this.sync();
    if (this.#drag !== drag) return;
    const { from } = drag;
    if (from && Math.hypot(e.clientX - from.clientX, e.clientY - from.clientY) < DRAG_SLOP) return;
    drag.from = null;
    const grid = this.#surface?.pointer.seen;
    if (!grid) return;
    drag.at = { clientX: e.clientX, clientY: e.clientY };
    drag.scrolled = false;
    this.#go(drag, grid, drag.at, false);
  }

  /**
   * Take the cell at `at` as the end of the drag, or with `rests` the next one. `show` scrolls it
   * into view. With no other cell to go to, a pointer at rest asks for no more steps.
   */
  #go(drag: Drag, grid: PaintedGrid, at: ClientPoint, rests: boolean, show = true): void {
    const { picks } = this.#surface!.pointer;
    const { cell, outside } = dragTarget(grid, at, drag, rests, picks.read(at, grid));
    drag.out = outside;
    if (!outside) this.#still();
    if (sameCell(cell, drag.cell)) {
      if (!rests) this.#rest();
      return;
    }
    drag.cell = cell;
    picks.follow();
    // A step that the draft refuses is the last one, until the pointer moves.
    const took = this.#dragTo(cell);
    if (!took) drag.at = null;
    this.#refresh();
    // The write can paint before the scroll. The paint after the scroll starts the timer, so each
    // step sees the cells of the step before it.
    this.#still();
    if (!took || this.#drag !== drag) return;
    // A cell that shows in part scrolls into view, as in a selection drag. This scroll is no scroll
    // of the user: the drag does not follow it.
    if (show) {
      drag.scroll = scrollShowing(grid, cell);
      this.#edits.host.reveal(cell);
    }
    this.#edits.host.schedule();
  }

  /** Wait for the next step while the pointer rests outside the cells, or the user scrolled. */
  #rest(): void {
    const drag = this.#drag;
    if (drag?.at && (drag.out || drag.scrolled))
      this.#timer ??= this.#timers.setTimeout(() => this.#repeat(), REPEAT_MS);
  }

  /** No step waits. */
  #still(): void {
    this.#timers.clearTimeout(this.#timer);
    this.#timer = null;
  }

  /**
   * One step of a drag with no pointer event. After a scroll of the user it takes the cell under the
   * pointer, and does not scroll. With no cell to go to, it asks for no paint.
   */
  #repeat(): void {
    this.#still();
    this.sync();
    const drag = this.#drag;
    const grid = this.#surface?.pointer.seen;
    // A step never writes under an input method.
    if (!drag?.at || !grid || this.#edits.composing) return;
    const { scrolled } = drag;
    drag.scrolled = false;
    this.#go(drag, grid, drag.at, !scrolled, !scrolled);
  }

  #up(e: PointerEvent): void {
    if (this.#drag?.pointerId === e.pointerId) {
      e.stopImmediatePropagation();
      // A scroll that painted just before the release counts.
      if (this.#drag.scrolled) this.#repeat();
      this.sync();
      return this.#release();
    }
    if (this.#tap?.pointerId !== e.pointerId) return;
    this.#tap = null;
    if (this.#press(e)) e.stopImmediatePropagation();
    this.#release();
  }

  /** The user let go: end the drag, and say its reference once, not at each step. */
  #release(): void {
    const drag = this.#drag;
    this.#end();
    if (drag?.last && drag.last === this.#live) this.#cue.tell(drag.text, drag.words);
  }

  /** End the drag and keep its text. The next typed character asks for the room that it needs. */
  #end(publish = true): void {
    const drag = this.#drag;
    if (!drag) return;
    const { field, host } = this.#edits;
    // The last step asked for room: paint it inside the drag, so the release does not scroll.
    if (field?.grown.x || field?.grown.y) host.render();
    this.#ended();
    this.#history.keep(this.#edit, drag);
    // An input event already changed the field. Let it publish the new text first,
    // or a controlled formula bar would put the previous text back over the key.
    if (publish) host.publishDraft();
    // A container that got smaller in the drag shows the cell again now (`noteWindow`).
    host.schedule();
  }

  /** No drag runs: no step waits, and the messages take their room. `repeats`: a new one starts. */
  #ended(repeats = false): void {
    this.#still();
    this.#drag = null;
    if (!repeats) this.#surface?.pointer.picks.release();
  }

  /** The browser took the pointer. After a release, no drag is left to end. */
  #lost(e: PointerEvent): void {
    if (this.#tap?.pointerId === e.pointerId) this.#tap = null;
    if (this.#drag?.pointerId === e.pointerId) this.#cancel();
  }

  /** End the drag, and put back the draft of its press unless the text changed since. */
  #cancel(direct = false, repeats = false): void {
    const drag = this.#drag;
    if (!drag) return;
    this.#ended(repeats);
    this.#edits.host.schedule();
    const { draft } = this.#edits;
    if (draft !== drag.text) {
      // The user typed after the reference, so it stays.
      if (draft !== null) this.#history.keep(this.#edit, drag);
      return;
    }
    const enter = direct ? null : (_field: unknown, to: string) => this.#history.retype(drag, to);
    if (this.#write(drag.field, drag.before, enter)) this.#live = drag.live;
    this.#history.drop(drag, this.#entered);
    this.#refresh();
  }

  #hoverTo(at: ClientPoint | null): void {
    this.#at = at;
    const was = this.#hover;
    const now = this.#hoverRange();
    if (was === now || (was && now && sameCell(was.start, now.start))) return;
    this.#hover = now;
    this.#draw();
  }

  /** The cell under the pointer, with its merged range, when a press there writes a reference. */
  #hoverRange(): GridRange | null {
    const draft = this.#at && !this.#drag ? this.#draftIn(this.#field()) : null;
    const hit = draft && this.#hit(this.#at!);
    if (hit?.kind !== 'cells') return null;
    const { text, start, end } = draft!;
    const last = this.#hovered;
    // A move inside one cell reads the draft and the merged ranges once.
    if (last?.text === text && last.start === start && last.end === end)
      if (sameCell(last.cell, hit.cell)) return last.range;
    const base = this.#baseAt(draft!, hit.cell);
    // A refused press writes nothing.
    const range =
      base && typeof base !== 'string' ? selectCell(0, hit.cell, this.#edits.merges).range : null;
    this.#hovered = { text, start, end, cell: hit.cell, range };
    return range;
  }

  // ------------------------------------------------------------------ the keys

  #key(field: HTMLTextAreaElement, e: KeyboardEvent): void {
    if (composesKey(e, this.#edits.composing)) return;
    const history = historyShortcutOf(e);
    if (history && this.#stepHistory(field, history)) return e.preventDefault();
    const picks = pickKeyOf(e);
    if (picks && this.#arrows.act(field, picks)) return take(e);
    // A modifier key alone waits for a press on the cells that show.
    if (!MODIFIERS.has(e.key)) this.#showPicked(field);
    if (e.key === 'Escape' && e.repeat && this.#escaped) return take(e);
    this.#escaped = false;
    // A key first brings back an editor out of the window (`cell-editor.ts`), not on another sheet.
    const unseen = field.hasAttribute('data-offscreen') && !this.#edits.visiting;
    const at = unseen || field !== this.#field() ? null : this.#menu.active();
    // With choices, shown or not, and in a refused formula, an arrow moves the caret: none commits.
    const walks = at === null ? /^Arrow/ : /^Arrow(Left|Right)$/;
    const { rows } = this.#choices;
    const keeps = rows.length > 0 || this.#refusal.stops(field.value);
    if (keeps && walks.test(e.key) && !unseen && field === this.#edits.input)
      this.#edits.field?.keepCaret();
    if (e.altKey || e.ctrlKey || e.metaKey) return;
    if (e.key === 'Escape' && this.#drag) {
      take(e);
      this.#escaped = true;
      return this.#cancel();
    }
    if (e.shiftKey || unseen) return;
    if (e.key === 'F4') {
      if (this.#toggle(field)) take(e);
      return;
    }
    if (at === null) return;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      take(e);
      this.#menu.step(e.key === 'ArrowDown' ? 1 : -1);
    } else if (e.key === 'Tab' || e.key === 'Enter') {
      // They take the active row even before the first arrow key, or commit a whole name.
      if (isWhole(rows[at])) return;
      take(e);
      this.#accept(at);
    } else if (e.key === 'Escape') {
      take(e);
      this.#escaped = true;
      this.#choices.dismiss(field.value);
      this.#refresh();
    }
  }

  /** The toolbar can take a recorded step of the open formula, even from a focused button. */
  stepField(kind: HistoryKind): HTMLTextAreaElement | null {
    const field = this.#history.fieldFor(this.#edit, this.#edits.draft, kind);
    return field && (field === this.#edits.input || this.#bars.has(field)) ? field : null;
  }

  toolbarStep(kind: HistoryKind): boolean {
    const field = this.stepField(kind);
    if (!field || field.readOnly || !field.isConnected || this.#edits.composing) return false;
    field.focus({ preventScroll: true });
    if (
      field !== this.#field() ||
      field !== this.stepField(kind) ||
      field.value !== this.#edits.draft
    )
      return false;
    if (kind === 'undo' && !this.#drag) this.#history.keepTyping(field);
    return this.#stepHistory(field, kind, true);
  }

  /** Undo or redo in an open edit. False when the browser takes the key, for typed text. */
  #stepHistory(field: HTMLTextAreaElement, kind: HistoryKind, toolbar = false): boolean {
    if (!this.#edits.editing) return false;
    if (this.#drag) {
      if (kind === 'undo') this.#cancel();
      return true;
    }
    const shown = field === this.#field() && field.value === this.#edits.draft;
    const pick = shown ? this.#history.pick(field, kind, toolbar) : null;
    if (!pick) {
      const ended = this.#history.ended(field, kind);
      if (!ended && shown && kind === 'undo') this.#history.leave(field);
      return ended;
    }
    const wrote = this.#write(field, pick.to, pick.enter);
    if (wrote) {
      this.#history.stepped(kind, this.#entered);
      this.#live = pick.live;
      this.#edits.host.publishDraft();
    }
    this.#refresh();
    if (wrote) this.#cue.stepped(kind, pick.to, pick.live, this.#references);
    return true;
  }

  /**
   * A key after a pick, with the edited cell out of the window: show the cell first. The cell
   * editor holds a key that commits while its text is not seen (`cell-editor.ts`), but the user
   * scrolled to pick these cells and sees the outline. A held Enter would leave the edit open, and
   * the next digits would go into the reference.
   */
  #showPicked(field: HTMLTextAreaElement): void {
    if (field !== this.#edits.input || !field.hasAttribute('data-offscreen')) return;
    if (this.#edits.visiting) return;
    const draft = this.#draftIn(field);
    const cell = this.#edits.target?.selection.active;
    if (!cell || !draft || !this.#liveIn(draft)) return;
    // This scroll is for the key: a drag does not follow it.
    if (this.#drag) this.#drag.scroll = null;
    this.#edits.host.reveal(cell);
    this.#edits.host.render();
  }

  /**
   * F4: the next `$` markers of the reference at the caret. It opens the edit of a bar field.
   * False when there is no such reference.
   */
  #toggle(field: HTMLTextAreaElement): boolean {
    if (field !== this.#field() || !isFormula(field.value)) return false;
    if (this.#edits.editing && field.value !== this.#edits.draft) return false;
    const { value: text, selectionStart: start, selectionEnd: end } = field;
    const next = toggleFormulaReference(text, start, end);
    if (!next) return false;
    const live = this.#liveIn({ text, start, end });
    // The caret goes after the reference, so the next character does not replace it.
    const sheet = this.#edits.target?.entry.name;
    const now =
      live && sheet !== undefined ? markedPick(live, next, sheet, this.#edits.home?.name) : null;
    this.#enter(field, { ...next, start: next.end }, now);
    // With the markers, which are the change.
    if (this.#edits.draft === next.text)
      this.#cue.tell(next.text, next.text.slice(next.start, next.end));
    return true;
  }

  /** Complete the name with a row of the list, and keep the edit open. */
  #accept(index: number): void {
    const choice = this.#choices.rows[index];
    const field = this.#field();
    if (!choice || !this.#draftIn(field)) return;
    const { text, caret } = choice;
    this.#enter(field!, { text, start: caret, end: caret }, null);
  }

  /** The refusal does not apply any more. */
  #allow(): void {
    this.#edits.host.silence();
    this.#edits.succeeded();
  }

  // ------------------------------------------------------------------ what shows

  /**
   * Follow the draft, the caret, and the keyboard. A formula bar field that takes the keyboard
   * marks and outlines the stored formula too, and opens no edit.
   */
  #refresh(): void {
    const surface = this.#surface;
    if (this.#writing || !surface) return;
    if (this.#owner.changed(this.#edits)) this.#live = null;
    const shown = this.#focused();
    const field = shown?.readOnly ? null : shown;
    const open = this.#edits.draft;
    const drag = this.#drag;
    // The user typed, or the keyboard left the field, during the drag.
    if (drag && (drag.field !== field || drag.text !== open)) return this.#cancel(true);
    const change = this.#refusal.follow(this.#edits, field, open);
    if (change === 'hold') {
      this.#hovered = null;
      this.#end();
    } else if (change === 'moved') this.#hovered = null;
    else if (change === 'clear') this.#allow();
    const sheet = this.#edits.target?.entry.name;
    const text = open ?? (shown ? surface.snapshot().activeCell?.content : null) ?? '';
    // With no open edit, the text of a formula bar field is the stored content.
    this.#history.follow(this.#edit, shown, text);
    this.#arrows.follow(this.#edit, text);
    const at = this.#standIn.follow(shown, this.#edits, this.#bars.keys());
    const formula = sheet !== undefined && isFormula(text);
    // A framework can render the text of a new active cell, or of the cell editor, after this call.
    if ((at !== shown || (formula && open === null)) && at?.value !== text && !this.#late) {
      this.#late = true;
      this.#edits.host.schedule();
    }
    if (!formula) {
      this.#clear();
      return this.#standIn.show(this.#ink, null, [], null);
    }
    const home = this.#edits.home?.name;
    const from = JSON.stringify([text, sheet, home]);
    if (this.#referencesOf !== from) this.#references = formulaReferences(text, sheet, home);
    this.#referencesOf = from;
    const marked = shown?.value === text && !this.#edits.composing ? shown : null;
    const caret = marked
      ? this.#references.findIndex(
          (r) => r.start <= marked.selectionStart && marked.selectionEnd <= r.end
        )
      : -1;
    this.#caretReference = caret < 0 ? null : caret;
    this.#hover = this.#hoverRange();
    this.#draw();
    // The marks of an unchanged text stay as they are, so a caret move repaints none of them.
    this.#standIn.show(this.#ink, marked, this.#references, this.#caretReference);
    // Selecting an argument in a stored formula can show its meaning before the first change.
    // An unselected field still leaves the keyboard with the user and opens no list.
    this.#suggest(field, marked ? this.#draftIn(field) : null, at);
    this.#showKeys();
  }

  /** Show what the arrow keys do at the caret, beside each formula bar field. */
  #showKeys(uses = this.#arrows.uses(this.#field())): void {
    const { input, draft } = this.#edits;
    // With no open edit, the field with the keyboard shows the stored formula.
    const stored = draft === null && this.#referencesOf ? this.#field() : null;
    this.#cue.show(this.#bars.keys(), input, stored ?? draft, uses);
  }

  /** Show the list or the argument help. `at`: the field that they stand at (`#standIn`). */
  #suggest(field: HTMLTextAreaElement | null, draft: Draft | null, at = field): void {
    const rows = this.#choices.follow(draft, this.#drag !== null, this.#edits);
    if (!field || !at || !draft) return this.#menu.clear();
    // The hint never covers the cell that an arrow key picked (`LiveReference.focus`).
    const clear = this.#liveIn(draft)?.focus && (() => this.#outlines.active);
    showChoices(this.#menu, field, draft, rows, this.#edits.host.t, {
      accept: (index) => this.#accept(index),
      scroller: this.#surface?.els.scroller,
      clear,
      at,
    });
  }

  /** Outline the references while the edit is open, on the grid that the user sees. */
  #draw(): void {
    const grid = this.#surface?.pointer.seen;
    if (!grid) return;
    const strong = this.#inkReference ?? this.#caretReference;
    this.#outlines.show(grid, this.#references, this.#hover, strong);
  }

  /** No formula is open: nothing of it shows, and nothing of it waits for the next one. */
  #clear(): void {
    this.#surface?.pointer.picks.reset();
    // The marks first: the end of their hover draws the outlines once more.
    this.#ink.clear();
    this.#outlines.clear();
    this.#menu.clear();
    this.#references = [];
    this.#referencesOf = null;
    this.#caretReference = null;
    this.#choices.clear(this.#edits.editing);
    this.#hover = null;
    this.#hovered = null;
    this.#live = null;
    this.#arrows.clear();
    this.#showKeys(null);
  }
}
