// Show function suggestions, mark each reference and outline its cells in the same color.
// A grid press can insert a reference or replace a selected operand. A drag picks a range.
// F4 changes the reference at the caret. Focusing a stored formula shows its references
// without starting an edit.
//
// The draft is the text of the one open cell edit (`cell-editing.ts`). It becomes `x:f`
// (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only when that edit commits, as one transaction
// and one undo step. Nothing here writes to the store or evaluates a formula. A cell reference
// designates cells of the same worksheet (Part 1, 18.17.2.3), so a press points at cells of the
// shown sheet only. The active cell (`x:selection/@activeCell`, `CT_Selection`, Part 1, 18.3.1.78)
// does not move. The standard does not say how an editor takes a reference from the pointer: the
// test `__tests__/formula-draft.test.ts` holds these rules.
//
// A press that the draft takes never reaches the grid pointer (`grid-pointer.ts`), so it does not
// commit, select, or take the keyboard. At the end of a complete formula a press with no key gives
// the draft no reference, and commits as before. The reference of the last press is live until the
// text or the caret changes: the next press replaces it, and Shift extends it. The platform modifier
// keeps it and adds an argument, or is refused, as on a heading (`formula-press.ts`). Each step of
// a drag starts from the draft of its press. Escape, a lost pointer, a new revision, another sheet, and
// an unmounted surface end the drag and put that draft back. The view does not scroll to give the
// growing text more room while the drag runs. `pick-press.ts`: the grid moves under a press.
//
// A pointer that rests outside the cells goes on (`formula-drag.ts`). The arrow keys pick too, and a
// run of them is one undo step (`formula-arrows.ts`). `formula-cue.ts` shows and says what they do.
// After a syntax error, a press can fill a missing operand, and the arrow keys still move the last
// pick (`formula-press.ts`). An edit clears the message.
//
// The text goes in as typed text (`typeOver`), so the field's own undo removes it, and the `input`
// event tells the framework of the formula bar. One press or drag, F4, or completed name is one undo
// step, which puts back the text and the selection (`formula-draft-history.ts`). These listeners run
// outside the command boundary: inside it, the framework hears of the new text too late, puts the
// old text back, and moves the caret. A change from inside a command sets the text directly.
//
// The state belongs to one editor. A framework registers its formula bar field with
// `bindFormulaField`; the field that has the keyboard is the one that takes the text.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import type { CellEditing } from './cell-editing.ts';
import { composesKey } from './field-keys.ts';
import { FormulaArrows, markedPick, pickKeyOf } from './formula-arrows.ts';
import { FormulaCue } from './formula-cue.ts';
import { formulaChoices, isWhole, showChoices, type FormulaChoice } from './formula-choices.ts';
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
import type { FormulaDrag as Drag } from './formula-drag.ts';
import { dragTarget, noteScroll, REPEAT_MS, scrollShowing, startDrag } from './formula-drag.ts';
import {
  followFormulaField,
  focused,
  showCaretLine,
  showSelectionEnd,
  take,
} from './formula-field.ts';
import { FormulaInk } from './formula-ink.ts';
import { FormulaMenu } from './formula-menu.ts';
import { FormulaNames } from './formula-names.ts';
import { FormulaOutlines } from './formula-outlines.ts';
import {
  blankArgumentAt,
  formulaReferences,
  pointDraft,
  toggleFormulaReference,
} from './formula-point.ts';
import {
  FormulaRefusal,
  pressBase,
  pressKind,
  refusePress,
  type PressBase,
} from './formula-press.ts';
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
  readonly #ink = new FormulaInk(() => this.#draw());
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
  /** The caret after text that the user typed, whose last name can be completed. -1: it moved. */
  #typed: number | null = null;
  #dismissed: string | null = null; // Escape closed the list or hint for this text.
  #escaped = false; // Holding Escape must not also cancel the edit.
  readonly #names = new FormulaNames();
  #choices: readonly FormulaChoice[] = [];
  #references: ReturnType<typeof formulaReferences> = [];
  #referencesOf: readonly [text: string, sheet: string] | null = null;
  #caretReference: number | null = null;
  /** The field did not show the stored formula yet: the next paint looks once more. */
  #late = false;

  constructor(edits: CellEditing) {
    this.#edits = edits;
    this.#cue = new FormulaCue(edits.host, showSelectionEnd);
    this.#arrows = new FormulaArrows(edits, this.#history, {
      open: (field) => {
        const draft = field === this.#field() ? this.#draftIn(field) : null;
        if (!draft || this.#choices.length > 0) return null;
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
        // The press keeps the keyboard and the caret in the field.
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
    this.#typed = noteTyping(this.#edits, field, kind) ? field.selectionEnd : null;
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

  /** The formula bar field that has the keyboard in an open edit, or null. */
  get openBar(): HTMLTextAreaElement | null {
    const field = this.#edits.editing ? this.#focused() : null;
    return field === this.#edits.input ? null : field;
  }

  /** Whether the draft waits for a reference: the last pick is live, or an argument is empty. */
  get waiting(): boolean {
    const draft = this.#edits.changed ? this.#draftIn(this.#field()) : null;
    // After a refused commit, the next one gives its reason again.
    const picked = !!draft && !this.#refusal.held(draft) && !!this.#liveIn(draft);
    return picked || (!!draft && blankArgumentAt(draft));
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
    const draft = { text, start, end };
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
    return sheet === undefined ? null : pointDraft(base, range, sheet, movingCell);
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
    this.#typed = noteTyping(this.#edits, field, 'history') ? field.selectionEnd : null;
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
    const held = this.#refusal.held(draft);
    const pressed = { draft, live: this.#liveIn(draft), held, edits: this.#edits };
    return kind && pressBase(pressed, cell, kind, e?.shiftKey);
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
    if (base.from) anchor = base.from;
    else if (e.shiftKey && live && this.#point(base, this.#cells(live.anchor, anchor)))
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
    this.#live = drag.last = { text, caret, base: drag.base, anchor: drag.anchor };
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
    const unseen = field.hasAttribute('data-offscreen');
    const at = unseen || field !== this.#field() ? null : this.#menu.active();
    // With choices, shown or not, and in a refused formula, an arrow moves the caret: none commits.
    const walks = at === null ? /^Arrow/ : /^Arrow(Left|Right)$/;
    const keeps = this.#choices.length > 0 || this.#refusal.stops(field.value);
    if (keeps && walks.test(e.key) && !unseen && field === this.#edits.input)
      this.#edits.field?.keepCaret();
    if (e.altKey || e.ctrlKey || e.metaKey) return;
    if (e.key === 'Escape' && this.#drag) {
      take(e);
      this.#escaped = true;
      this.#dismissed = this.#drag.before.text;
      return this.#cancel();
    }
    if (e.shiftKey || unseen) return;
    if (e.key === 'F4') {
      if (this.#toggle(field)) take(e);
      return;
    }
    if (e.key === 'Escape') {
      if (at === null) {
        const draft = this.#menu.showsHint && this.#draftIn(field);
        if (!draft || this.#liveIn(draft)) return;
      }
      take(e);
      this.#escaped = true;
      this.#dismissed = field.value;
      return this.#refresh();
    }
    if (at === null) return;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      take(e);
      this.#menu.step(e.key === 'ArrowDown' ? 1 : -1);
    } else if (e.key === 'Tab' || e.key === 'Enter') {
      // They take the active row even before the first arrow key, or commit a whole name.
      if (isWhole(this.#choices[at])) return;
      take(e);
      this.#accept(at);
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
    this.#ink.useCaret();
    if (field !== this.#edits.input || !field.hasAttribute('data-offscreen')) return;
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
    const now = live && sheet !== undefined ? markedPick(live, next, sheet) : null;
    this.#enter(field, { ...next, start: next.end }, now);
    // With the markers, which are the change.
    if (this.#edits.draft === next.text)
      this.#cue.tell(next.text, next.text.slice(next.start, next.end));
    return true;
  }

  /** Complete the name with a row of the list, and keep the edit open. */
  #accept(index: number): void {
    const choice = this.#choices[index];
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
    if (sheet === undefined || !isFormula(text)) return this.#clear();
    if (this.#referencesOf?.[0] !== text || this.#referencesOf[1] !== sheet) {
      this.#referencesOf = [text, sheet];
      this.#references = formulaReferences(text, sheet);
    }
    // A framework can render the text of a new active cell after this call.
    if (open === null && shown?.value !== text && !this.#late) {
      this.#late = true;
      this.#edits.host.schedule();
    }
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
    if (marked) this.#ink.show(marked, this.#references, this.#caretReference);
    else this.#ink.clear();
    // Selecting an argument in a stored formula can show its meaning before the first change.
    // An unselected field still leaves the keyboard with the user and opens no list.
    this.#suggest(field, marked ? this.#draftIn(field) : null);
    this.#showKeys();
  }

  /** Show what the arrow keys do at the caret, beside each formula bar field. */
  #showKeys(uses = this.#arrows.uses(this.#field())): void {
    const { input, draft } = this.#edits;
    // With no open edit, the field with the keyboard shows the stored formula.
    const stored = draft === null && this.#referencesOf ? this.#field() : null;
    this.#cue.show(this.#bars.keys(), input, stored ?? draft, uses);
  }

  /** Show the list or the argument hint. A caret that only moves to a complete call shows no list. */
  #suggest(field: HTMLTextAreaElement | null, draft: Draft | null): void {
    if (this.#dismissed !== draft?.text) this.#dismissed = null;
    if (draft && this.#typed !== null && draft.start !== this.#typed) this.#typed = -1;
    this.#choices = [];
    if (!field || !draft || this.#dismissed !== null) return this.#menu.clear();
    if (this.#typed !== null && !this.#drag && draft.start === draft.end)
      this.#choices = formulaChoices(this.#names, draft, this.#edits.target);
    // The hint never covers the cell that an arrow key picked (`LiveReference.focus`).
    const clear = this.#liveIn(draft)?.focus && (() => this.#outlines.active);
    const moved = this.#typed === -1 && this.#choices.some((row) => 'complete' in row);
    showChoices(this.#menu, field, draft, moved ? [] : this.#choices, this.#edits.host.t, {
      accept: (index) => this.#accept(index),
      scroller: this.#surface?.els.scroller,
      clear,
    });
  }

  /** Outline the references while the edit is open, on the grid that the user sees. */
  #draw(): void {
    const grid = this.#surface?.pointer.seen;
    if (!grid) return;
    const strong = this.#ink.hovered ?? this.#caretReference;
    this.#outlines.show(grid, this.#references, this.#hover, strong);
  }

  /** No formula is open: nothing of it shows, and nothing of it waits for the next one. */
  #clear(): void {
    this.#surface?.pointer.picks.reset();
    // The marks first: the end of their hover draws the outlines once more.
    this.#ink.clear();
    this.#outlines.clear();
    this.#menu.clear();
    this.#names.clear();
    this.#references = [];
    this.#referencesOf = null;
    this.#caretReference = null;
    this.#choices = [];
    this.#hover = null;
    this.#hovered = null;
    this.#live = null;
    this.#arrows.clear();
    this.#showKeys(null);
    this.#dismissed = null;
    if (!this.#edits.editing) this.#typed = null;
  }
}
