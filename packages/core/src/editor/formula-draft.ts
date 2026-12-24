// The cell editor and formula bar share a draft. Only a commit writes `x:f` in one transaction
// (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40). A pick on another sheet names that sheet
// (18.17.2.3). The formula bar keeps the original cell and its draft (`formula-stand-in.ts`).
// See `x:selection/@activeCell` (`CT_Selection`, 18.3.1.78). For pointer gestures, see
// `formula-draft.test.ts` and `formula-other-sheet.test.ts`.
//
// See formula-press.ts for adding arguments, formula-drag.ts for scrolling, and
// formula-edge.ts for moving a reference. Each gesture makes one undo step.
// Only the focused field takes text. Outside a command, `typeOver` sends an input event.
// Inside a command, set the text directly so a late render cannot reset it.

import type { GridPoint } from '../contracts/index.ts';
import type { CellEditing } from './cell-editing.ts';
import { composesKey, formulaKeyOf } from './field-keys.ts';
import { FormulaArrows, markedPick, pickKeyOf } from './formula-arrows.ts';
import { FormulaCue } from './formula-cue.ts';
import { isWhole, OfferedChoices, showChoices } from './formula-choices.ts';
import { closedFormula as completeParentheses } from './formula-closing.ts';
import { ClosingOffer, type ClosedDraft } from './formula-closing-offer.ts';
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
import { DragSteps, heldEdge, noteScroll, type FormulaDrag as Drag } from './formula-drag.ts';
import { beginEdge, beginPick, nextPick, pickAt } from './formula-drag-pick.ts';
import { nudged } from './formula-edge.ts';
import { followFormulaField, focused, putDraft, showSelectionEnd, take } from './formula-field.ts';
import { FormulaHover } from './formula-hover.ts';
import { FormulaInk } from './formula-ink.ts';
import { FormulaInspection } from './formula-inspection.ts';
import { FormulaMenu } from './formula-menu.ts';
import { FormulaOutlines } from './formula-outlines.ts';
import {
  FormulaRefusal,
  pressBase,
  pressKind,
  type PressBase,
  type PressedDraft,
} from './formula-press.ts';
import { FormulaRepeats, toggleDraft } from './formula-repeats.ts';
import { ShownReferences } from './formula-shown.ts';
import { FormulaStandIn } from './formula-stand-in.ts';
import { noteTyping } from './formula-unfinished.ts';
import { MODIFIERS } from './grid-exit.ts';
import { appleContextPress, DRAG_SLOP, TAP_SLOP, type GridPointer } from './grid-pointer.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { capturePointer, isOnGrid, listener, type SurfaceElements } from './grid-surface.ts';
import { historyShortcutOf } from './history-shortcut.ts';
import type { ClientPoint, Hit } from './painted-hit.ts';
import type { FirstPick } from './pick-press.ts';
import { sameCell } from './selection.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

const isFormula = (text: string): boolean => text.startsWith('=');

/** The live help of the formula edits of one editor. */
export class FormulaDraft {
  readonly #edits: CellEditing;
  readonly #menu = new FormulaMenu();
  readonly #outlines = new FormulaOutlines();
  readonly #standIn = new FormulaStandIn();
  readonly #inspection: FormulaInspection;
  readonly #ink = new FormulaInk(() => this.#draw());
  /** The mounted formula bar fields, each with the removal of its listeners. */
  readonly #bars = new Map<HTMLTextAreaElement, () => void>();
  #surface: {
    readonly els: SurfaceElements;
    readonly pointer: GridPointer;
    readonly snapshot: XlsxEditorInstance['snapshot'];
    cycle(direction: 1 | -1): boolean;
  } | null = null;
  #drag: Drag | null = null;
  readonly #steps = new DragSteps(
    () => this.#surface?.els.stage,
    () => this.#repeat()
  );
  #tap: { readonly pointerId: number; readonly at: ClientPoint } | null = null;
  /** The last press, when the draft took it: its `mousedown` and `dblclick` do nothing. */
  #took: PointerEvent | null = null;
  #live: LiveReference | null = null;
  readonly #owner = new PickOwner();
  readonly #refusal = new FormulaRefusal();
  readonly #repeats = new FormulaRepeats({
    open: (field) => {
      const draft = field === this.#field() ? this.#draftIn(field) : null;
      if (!draft || !(this.#edits.editing || this.#edits.opens)) return null;
      return { draft, live: this.#liveIn(draft), edit: this.#edit };
    },
    end: () => this.#end(),
    chosen: (draft) => {
      this.#arrows.choose(draft);
      this.#hover.forget();
    },
    back: (field, to, same) => {
      this.#live = null;
      if (same) this.#write(field, to, 'place');
      else this.#enter(field, to, null);
    },
    show: (text, shown) => {
      this.#refresh();
      this.#cue.repeats(text, shown);
    },
  });
  readonly #hover = new FormulaHover({
    grid: () => this.#surface?.pointer.seen,
    draft: () => (this.#drag ? null : this.#draftIn(this.#field())),
    references: () => (this.#edits.editing ? this.#references.list : []),
    strong: () => this.#strong,
    // A refused press writes nothing.
    takes: (draft, cell) => typeof (this.#baseAt(draft, cell) ?? '') !== 'string',
    merges: () => this.#edits.merges,
  });
  readonly #history = new FormulaDraftHistory();
  readonly #arrows: FormulaArrows;
  readonly #cue: FormulaCue;
  readonly #closing: ClosingOffer;
  /** An arrow key picked since the last paint: that paint shows its cell. */
  #picked = false;
  #writing = false;
  /** The last write went through the field's own undo list. */
  #entered = false;
  /** Escape did something here: its repeats never cancel the edit. */
  #escaped = false;
  readonly #choices = new OfferedChoices();
  readonly #references = new ShownReferences();
  /** The field did not show the text of now yet: the next paint looks once more. */
  #late = false;

  constructor(edits: CellEditing) {
    this.#edits = edits;
    this.#inspection = new FormulaInspection(edits);
    this.#cue = new FormulaCue(edits.host, showSelectionEnd);
    this.#closing = new ClosingOffer(edits, this.#menu, this.#cue, (to) => this.#accept(-1, to));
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
        this.#cue.wrote(live.text, words, this.#repeats.shown);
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
    editor: Pick<XlsxEditorInstance, 'subscribe' | 'snapshot'>,
    cycle: (direction: 1 | -1) => boolean
  ): () => void {
    this.#surface = { els, pointer, cycle, snapshot: () => editor.snapshot() };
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
        if (e.target === stage && this.#hover.move(null)) this.#draw();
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
      this.#inspection.clear();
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
    const off = followFormulaField(field, {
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
        this.#steps.stop();
      },
    });
    return this.#closing.listen(field, off);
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
    if (this.#late || this.#standIn.roomChanged(this.#edits)) {
      this.#refresh();
      this.#late = false;
    }
    this.#hover.read();
    this.#draw();
    // The edited cell can leave the window or come back, and the catalog can change.
    if (this.#references.open && !this.#writing) this.#showKeys();
    const [drag, grid] = [this.#drag, this.#surface?.pointer.seen];
    this.#inspection.painted(grid ?? null);
    if (drag && grid && noteScroll(drag, grid)) this.#surface!.pointer.picks.scrolled();
    this.#steps.wait(this.#drag);
    this.#picked = false;
  }

  /** The view or the store changed: another sheet, revision, zoom, or mode ends the drag. */
  sync(): void {
    this.#hover.forget();
    if (this.#drag && this.#drag.state !== this.#surface?.pointer.state) this.#cancel(true);
  }

  /** The workbook or the surface goes: no gesture stays. */
  reset(): void {
    this.#cancel(true);
    this.#tap = null;
    this.#took = null;
    this.#live = null;
    this.#hover.clear();
  }

  /** Whether a press or its drag writes a reference now: the view then stays where it is. */
  get dragging(): boolean {
    return this.#drag !== null;
  }

  /** Whether the next paint shows the picked cells, not the room that the text of the edit needs. */
  get pointing(): boolean {
    return this.dragging || this.#picked;
  }

  /** Opening a full message also closes the list or hint (`__tests__/strip-details.test.ts`). */
  dismissHelp(): void {
    if (!this.#menu.showsHint && this.#menu.active() === null) return;
    const text = this.#field()?.value;
    if (text) this.#choices.dismiss(text);
    this.#refresh();
  }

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
    const draft = this.#marked({ text, start, end });
    const at = pressed || this.#liveIn(draft) !== null;
    const shown = at && this.#bars.has(field) && this.#surface?.snapshot().activeCell?.content;
    return (open ?? (start < end ? text : shown)) === text ? draft : null;
  }

  /** `draft` with what the user chose for its next pick: any sheet, and the repeated references. */
  #marked(draft: Draft): Draft {
    return this.#repeats.marked(this.#edit, this.#owner.marked(this.#edit, draft));
  }

  /** The live reference while `draft` is as the last press left it. */
  #liveIn(draft: Draft): LiveReference | null {
    return liveAt(this.#live, draft);
  }

  /**
   * Put `next` in the field and in the open edit. `enter`: how the field takes the text, or null
   * from inside a command. `'place'`: the field has the text, so only its selection changes, and no
   * edit opens. False when the cell cannot be edited: the field then keeps its text and its selection.
   */
  #write(field: HTMLTextAreaElement, next: Draft, enter: EnterText | 'place' | null): boolean {
    this.#writing = true;
    try {
      const entered = putDraft(this.#edits, field, next, enter);
      this.#entered = entered === true;
      if (entered === null) return false;
    } finally {
      this.#writing = false;
    }
    this.#repeats.wrote(this.#edit, next);
    this.#choices.typed(noteTyping(this.#edits, field, 'history') ? field.selectionEnd : null);
    this.#arrows.changed(next.text, next.start, next.end);
    return true;
  }

  /** Type `after` in `field` as one undo step. `afterLive`: its live reference. */
  #enter(field: HTMLTextAreaElement, after: Draft, afterLive: LiveReference | null): void {
    // A drag that still runs is the step before this one, and its reference stays.
    this.#end();
    const { value: text, selectionStart: start, selectionEnd: end } = field;
    const before = this.#marked({ text, start, end });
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

  #onGrid(e: Event): boolean {
    return isOnGrid(this.#surface?.els, e);
  }

  /** What a press at `cell` does (`PressBase`): the press `e` on `on`, or a plain one on a cell. */
  #baseAt(draft: Draft, cell: GridPoint, e?: PointerEvent, on: Hit['kind'] = 'cells'): PressBase {
    const kind = e ? pressKind(e, this.#surface?.els.stage, on) : 'point';
    const sheet = this.#edits.target?.entry.name;
    if (!kind || sheet === undefined) return null;
    return pressBase({ ...this.#pressed(draft), sheet }, cell, kind, e?.shiftKey);
  }

  #down(e: PointerEvent): void {
    this.#took = null;
    this.#tap = null;
    // The release of an earlier drag never came.
    this.#cancel();
    const stage = this.#surface?.els.stage;
    if (e.button !== 0 || !this.#onGrid(e) || appleContextPress(e, stage)) return;
    const draft = this.#draftIn(this.#field(), true);
    if (draft && this.#grip(e, draft)) return;
    const hit = draft && pickAt(this.#surface?.pointer.seen, e);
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

  /** Take the edge of a reference under the press `e`. Nothing changes until the pointer moves. */
  #grip(e: PointerEvent, before: Draft): boolean {
    const { els, pointer } = this.#surface!;
    const field = this.#field();
    const live = this.#liveIn(before);
    if (!field || (live ?? before).also) return false;
    const drag = beginEdge(e, pointer, field, before, live, this.#hover, this.#references.list);
    if (!drag) return false;
    this.#drag = drag;
    this.#took = e;
    this.#hover.clear();
    this.#draw();
    e.stopImmediatePropagation();
    capturePointer(els.stage, e.pointerId);
    return true;
  }

  /**
   * The browser counted the clicks of a press that the draft took. A repeated press on a grid that
   * moved takes the cell of the first one (`pick-press.ts`).
   */
  #counted(press: PointerEvent, count: number): void {
    const { picks } = this.#surface!.pointer;
    const field = this.#field();
    const first = count > 1 && !this.#drag?.edge ? picks.again() : null;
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
    if (!field || !before || !this.#surface) return false;
    const { pointer } = this.#surface;
    const drag = beginPick(
      e,
      pointer,
      this.#edits,
      field,
      before,
      this.#liveIn(before),
      first,
      (cell, on) => this.#baseAt(before, cell, e, on)
    );
    if (!drag) return false;
    if (drag === 'refused') return !!(this.#took = e);
    this.#drag = drag;
    this.#hover.clear();
    this.#took = this.#dragTo(drag.cell) ? e : null;
    if (this.#took) pointer.picks.wrote(this.#live!);
    else this.#ended();
    this.#refresh();
    return !!this.#took;
  }

  /** Write the reference from the anchor of the drag to `cell`. */
  #dragTo(cell: GridPoint): boolean {
    const drag = this.#drag!;
    const pick = nextPick(drag, cell, this.#edits);
    if (!pick) return false;
    const { to, words, last } = pick;
    const enter: EnterText = (_field, typed) => this.#history.retype(drag, typed);
    if (!this.#write(drag.field, to, enter)) return false;
    drag.native = this.#entered;
    drag.text = to.text;
    drag.words = words;
    drag.last = last;
    // After a resize, a press or an arrow key starts a new pick.
    this.#live = drag.edge ? null : last;
    if (!drag.edge) this.#arrows.allow(to);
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
      if (this.#hover.move(over ? e : null)) this.#draw();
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
    drag.at = nudged(drag.edge, e);
    drag.scrolled = false;
    this.#go(drag, grid, drag.at, false);
  }

  /**
   * Take the cell at `at` as the end of the drag, or with `rests` the next one. `show` scrolls it
   * into view. With no other cell to go to, a pointer at rest asks for no more steps.
   */
  #go(drag: Drag, grid: PaintedGrid, at: ClientPoint, rests: boolean, show = true): void {
    const { picks } = this.#surface!.pointer;
    if (!this.#steps.advance(grid, drag, at, rests, picks.read(at, grid))) return;
    picks.follow();
    // A step that the draft refuses is the last one, until the pointer moves.
    const took = this.#dragTo(drag.cell);
    if (!took) drag.at = null;
    this.#refresh();
    // The write can paint before the scroll. The paint after the scroll starts the timer, so each
    // step sees the cells of the step before it.
    this.#steps.stop();
    if (!took || this.#drag !== drag) return;
    if (show) this.#edits.host.reveal(this.#steps.reveal(grid, drag));
    this.#edits.host.schedule();
  }

  /**
   * One step of a drag with no pointer event. After a scroll of the user it takes the cell under the
   * pointer, and does not scroll. With no cell to go to, it asks for no paint.
   */
  #repeat(): void {
    this.#steps.stop();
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
      const { edge, from } = this.#drag ?? {};
      this.#release();
      // The press of an edge did not move: it is a press on its cell, where the formula takes one.
      if (edge && from && this.#press(edge.press)) this.#release();
      return;
    }
    if (this.#tap?.pointerId !== e.pointerId) return;
    this.#tap = null;
    if (this.#press(e)) e.stopImmediatePropagation();
    this.#release();
  }

  /** The user let go: end the drag, and say its reference once, not at each step. */
  #release(): void {
    const drag = this.#drag;
    this.#end(true, true);
    if (drag?.last && (drag.edge || drag.last === this.#live))
      this.#cue.wrote(drag.text, drag.words, this.#repeats.shown);
  }

  /** End the drag and keep its text. The next typed character asks for the room that it needs. */
  #end(publish = true, released = false): void {
    const drag = this.#drag;
    if (!drag) return;
    const { field, host } = this.#edits;
    // The press of an edge that wrote nothing: the draft and its undo steps stay.
    if (!drag.last) {
      this.#ended();
      return host.schedule();
    }
    // The last step asked for room: paint it inside the drag, so the release does not scroll.
    if (field?.grown.x || field?.grown.y) host.render();
    this.#ended();
    const range = released && !drag.edge && !drag.from && !sameCell(drag.cell, drag.anchor);
    this.#history.keep(this.#edit, drag, range);
    // An input event already changed the field. Let it publish the new text first,
    // or a controlled formula bar would put the previous text back over the key.
    if (publish) host.publishDraft();
    // A container that got smaller in the drag shows the cell again now (`noteWindow`).
    host.schedule();
  }

  /** No drag runs: no step waits, and the messages take their room. `repeats`: a new one starts. */
  #ended(repeats = false): void {
    this.#steps.stop();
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
    if (!drag.last) return this.#refresh();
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

  // ------------------------------------------------------------------ the keys

  #key(field: HTMLTextAreaElement, e: KeyboardEvent): void {
    if (composesKey(e, this.#edits.composing)) return;
    const history = historyShortcutOf(e);
    if (history && this.#stepHistory(field, history)) return e.preventDefault();
    if (this.#formulaKey(field, e)) return;
    const picks = pickKeyOf(e);
    if (picks && this.#arrows.act(field, picks)) return take(e);
    // A modifier key alone waits for a press on the cells that show.
    if (!MODIFIERS.has(e.key)) this.#showPicked(field);
    if (e.key === 'Escape' && e.repeat && this.#escaped) return take(e);
    this.#escaped = false;
    // A key first brings a scrolled cell back, unless the bar already shows the draft.
    const unseen = field.hasAttribute('data-offscreen') && !this.#standIn.shows(field);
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
      this.#choices.dismiss(this.#drag.before.text);
      return this.#cancel();
    }
    if (e.shiftKey) return;
    if (this.#escapePick(field, e, at)) return;
    if (unseen) return;
    if (e.key === 'F1' && this.#menu.toggleHelp(e.repeat)) return take(e);
    if (e.key === 'F4') {
      if (this.#toggle(field)) take(e);
      return;
    }
    if (e.key === 'Escape') {
      if (at === null) {
        const draft = this.#menu.showsHint && this.#draftIn(field);
        // Escape on another sheet gives the user back the original cell.
        if (!draft || this.#edits.visiting || this.#liveIn(draft)) return;
      }
      take(e);
      this.#escaped = true;
      this.#choices.dismiss(field.value);
      return this.#refresh();
    }
    if (at === null) return;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      take(e);
      this.#menu.step(e.key === 'ArrowDown' ? 1 : -1);
    } else if (e.key === 'PageDown' || e.key === 'PageUp') {
      take(e);
      this.#menu.step(e.key);
    } else if (e.key === 'Tab' || e.key === 'Enter') {
      // They take the active row even before the first arrow key, or commit a whole name. With no
      // active row (-1), the user did not choose a correction: the text commits as typed.
      if (at < 0 || isWhole(rows[at])) return;
      take(e);
      this.#accept(at);
    }
  }

  /** End a repeated pick or take back the range of an unfinished call before canceling the edit. */
  #escapePick(field: HTMLTextAreaElement, e: KeyboardEvent, at: number | null): boolean {
    if (e.key !== 'Escape') return false;
    if (!this.#repeats.stop(field)) {
      if (e.repeat || at !== null || this.#edits.visiting) return false;
      if (!this.#history.canRetract(field, this.#live)) return false;
      if (!completeParentheses(field.value.slice(1)) || !this.#stepHistory(field, 'undo'))
        return false;
    }
    this.#escaped = true;
    take(e);
    return true;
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
    if (wrote) this.#cue.stepped(kind, pick.to, pick.live, this.#references.list);
    return true;
  }

  /** Reveal the cell after scrolling to a pick, so Enter commits instead of extending the edit. */
  #showPicked(field: HTMLTextAreaElement): void {
    this.#ink.useCaret();
    const unseen = field === this.#edits.input && field.hasAttribute('data-offscreen');
    const draft = unseen && !this.#edits.visiting ? this.#draftIn(field) : null;
    const cell = this.#edits.target?.selection.active;
    if (!cell || !draft || !this.#liveIn(draft)) return;
    // This scroll is for the key: a drag does not follow it.
    if (this.#drag) this.#drag.scroll = null;
    this.#edits.host.reveal(cell);
    this.#edits.host.render();
  }

  /** F4 changes the reference at the caret and opens the formula bar edit if needed. */
  #toggle(field: HTMLTextAreaElement): boolean {
    if (field !== this.#field() || !isFormula(field.value)) return false;
    if (this.#edits.editing && field.value !== this.#edits.draft) return false;
    const { value: text, selectionStart: start, selectionEnd: end } = field;
    const was = this.#marked({ text, start, end });
    const live = this.#liveIn(was);
    const next = toggleDraft(live?.also ? { ...was, also: live.also } : was);
    if (!next) return false;
    // The caret goes after the reference, so the next character does not replace it. The selection
    // stays while it chooses repeated references.
    const sheet = this.#edits.target?.entry.name;
    const now =
      live && sheet !== undefined ? markedPick(live, next, sheet, this.#edits.home?.name) : null;
    this.#enter(field, was.also ? next : { ...next, start: next.end }, now);
    // With the markers, which are the change.
    if (this.#edits.draft === next.text)
      this.#cue.wrote(next.text, next.text.slice(next.start, next.end), this.#repeats.shown);
    return true;
  }

  /** Take a key of an open formula (`formulaKeyOf`). False when the key keeps its other use. */
  #formulaKey(field: HTMLTextAreaElement, e: KeyboardEvent): boolean {
    const asks = formulaKeyOf(e);
    if (!asks) return false;
    const opened =
      field === this.#field() && this.#edits.draft === field.value && isFormula(field.value);
    // With Control, the key belongs to the browser unless it changes an open formula.
    if (typeof asks === 'number') {
      if (!opened || this.#drag || !this.#surface?.cycle(asks)) return false;
    } else {
      if (e.ctrlKey && !opened) return false;
      if (asks === 'repeats' && !this.#repeats.choose(field, opened)) return false;
      // The cell editor has its own use of the key. A bar with an open list has none.
      const acts = asks === 'repeats' || this.#arrows.act(field, asks);
      if (!acts && field === this.#edits.input) return false;
    }
    take(e);
    return true;
  }

  /** Take a row of the list, or the text of the offer (`ClosingOffer`), and keep the edit open. */
  #accept(index: number, to: ClosedDraft | undefined = this.#choices.rows[index]): void {
    const field = this.#field();
    if (!to || !this.#draftIn(field)) return;
    this.#enter(field!, { text: to.text, start: to.caret, end: to.caret }, null);
  }

  /** The refusal does not apply any more. */
  #allow(): void {
    this.#edits.host.silence();
    this.#edits.succeeded();
  }

  // ------------------------------------------------------------------ what shows

  // The focused field marks the stored formula without opening an edit.
  // With no focused field, FormulaInspection marks it.
  #refresh(): void {
    const surface = this.#surface;
    if (this.#writing || !surface) return;
    if (this.#owner.changed(this.#edits)) {
      this.#live = null;
      this.#repeats.clear();
    }
    const shown = this.#focused();
    this.#inspection.follow(surface.snapshot(), shown, this.#bars.keys(), surface.pointer.seen);
    const field = shown?.readOnly ? null : shown;
    const open = this.#edits.draft;
    const drag = this.#drag;
    // The user typed, or the keyboard left the field, during the drag.
    if (drag && (drag.field !== field || drag.text !== open)) return this.#cancel(true);
    const change = this.#refusal.follow(this.#edits, field, open);
    if (change === 'hold') {
      this.#hover.forget();
      this.#end();
    } else if (change === 'moved') this.#hover.forget();
    else if (change === 'clear') this.#allow();
    const sheet = this.#edits.target?.entry.name;
    const text = open ?? (shown ? surface.snapshot().activeCell?.content : null) ?? '';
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
    this.#references.read(text, sheet, home);
    const marked = shown?.value === text && !this.#edits.composing ? shown : null;
    const here = marked && { text, start: marked.selectionStart, end: marked.selectionEnd };
    // Text or a caret that no pick left: a later selection of the same place is a new one.
    const left = here !== null && this.#repeats.follow(this.#edit, here, this.#live);
    if (left && this.#live?.also) this.#live = null;
    const now = marked ? this.#draftIn(field) : null;
    this.#references.mark(here, now ? (this.#liveIn(now) ?? now).also : []);
    this.#hover.read();
    this.#draw();
    // The marks of an unchanged text stay as they are, so a caret move repaints none of them.
    this.#standIn.show(this.#ink, marked, this.#references.list, this.#references.strong);
    // Selecting an argument in a stored formula can show its meaning before the first change.
    // An unselected field still leaves the keyboard with the user and opens no list.
    this.#suggest(field, now, at);
    this.#showKeys();
    if (left && open !== null) this.#cue.repeats(text, null);
  }

  /** Show what the arrow keys do at the caret, beside each formula bar field. */
  #showKeys(uses = this.#arrows.uses(this.#field())): void {
    const { input, draft } = this.#edits;
    // With no open edit, the field with the keyboard shows the stored formula.
    const stored = draft === null && this.#references.open ? this.#field() : null;
    this.#cue.show(this.#bars.keys(), input, stored ?? draft, uses, this.#repeats.shown);
  }

  /** Show the list or the argument help. `at`: the field that they stand at (`#standIn`). */
  #suggest(field: HTMLTextAreaElement | null, draft: Draft | null, at = field): void {
    const rows = this.#choices.follow(draft, this.#drag !== null, this.#edits);
    if (!field || !at || !draft || this.#choices.dismissed) return this.#menu.clear();
    if (!rows.length && !this.#drag && this.#closing.show(field, at, this.#surface)) return;
    showChoices(this.#menu, field, draft, rows, this.#edits.host.t, {
      accept: (index) => this.#accept(index),
      scroller: this.#surface?.els.scroller,
      clear: this.#liveIn(draft) ? () => this.#outlines.active : undefined,
      at,
    });
  }

  /** The index of the reference with the strong outline, or null. */
  get #strong(): number | null {
    return this.#drag?.edge?.index ?? this.#ink.hovered ?? this.#references.atCaret;
  }

  /** Outline the references while the edit is open, on the grid that the user sees. */
  #draw(): void {
    const grid = this.#surface?.pointer.seen;
    if (!grid) return;
    const edge = this.#drag ? heldEdge(this.#drag) : this.#hover.edge;
    this.#outlines.show(grid, this.#references.list, this.#hover.range, this.#strong, edge);
  }

  /** No formula is open: nothing of it shows, and nothing of it waits for the next one. */
  #clear(): void {
    this.#surface?.pointer.picks.reset();
    // The marks first: the end of their hover draws the outlines once more.
    this.#ink.clear();
    this.#outlines.clear();
    this.#menu.clear();
    this.#references.clear();
    this.#choices.clear(this.#edits.editing);
    this.#hover.forget();
    this.#hover.clear();
    this.#live = null;
    this.#arrows.clear();
    this.#repeats.clear();
    this.#showKeys(null);
  }
}
