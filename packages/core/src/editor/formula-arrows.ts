// What an arrow key does to the formula draft (`formula-draft.ts`). In a formula that waits for a
// reference, an arrow key writes the cell beside the edited cell. The next arrow key moves that
// reference, and Shift with an arrow key moves its far corner. The steps are those of the grid
// (`step`): over hidden rows and columns, past a merged range (`x:mergeCell`, `CT_MergeCell`,
// ECMA-376 Part 1, 18.3.1.54) as one cell, and never before the frozen lines (`x:pane`, `CT_Pane`,
// Part 1, 18.3.1.66) or out of the sheet. At an edge the draft stays as it is.
//
// The first key only adds text. It acts where the syntax needs an operand that the draft does not
// have (Part 1, 18.17.2.2), so it never replaces a reference that the user typed, unless that
// reference, or one end of a range, is the selected text. A later key writes over the picked
// reference only, while the text and the caret are as the pick left them. A refused commit changes
// neither, so the pick goes on. After a `:` that follows a cell, the keys start at that cell and move
// the second end of the range alone. While a pick is live, Control or Command goes to the edge of the
// data (`dataEdge`), as on the grid. With no pick, that key moves the caret.
//
// An arrow key also moves the caret, so the keys pick only where the user is building a formula:
// - in the cell editor, in an edit that started by typing. There an arrow key would commit, or move
//   the caret after a commit refused the text (`FormulaRefusal.stops`);
// - in a formula bar field, in a formula that the user started there or in the cell. The first key
//   picks only at the place of the last change, so a caret that moves through the text goes on.
// F2 gives the arrow keys back to the caret, and F2 again picks. F2 with a reference selected always
// picks first. The first arrow moves from the selected cell, or the selected end of a range.
// A whole range starts at its first cell as written.
//
// An edit of a stored formula starts with the caret. There, and after F2, the keys pick only at a
// place that the user just typed up to, such as after a new operator, and at a pick. A place that a
// deletion or a paste left keeps the caret. A key with Alt never picks.
//
// Control+E does what F2 does in an open formula, for a keyboard whose function keys have another use
// (`formulaKeyOf`). A pick of repeated references writes each of them (`formula-repeats.ts`).
//
// The standard does not say how an editor takes a reference from the keyboard: the test
// `__tests__/formula-arrows.test.ts` holds these rules. The state belongs to one editor. Nothing
// here has a listener, writes a draft, or evaluates a formula.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import { sheetIndex, xmlPartOf } from '../store/index.ts';
import type { CellEditing } from './cell-editing.ts';
import type { EditRefusal } from './cell-input.ts';
import { ARROWS } from './cell-editor.ts';
import type { ArrowUse, ArrowUses } from './formula-cue.ts';
import type { FieldKeys } from './field-keys.ts';
import {
  MAX_PICK_STEPS,
  replacing,
  sameDraft,
  type Draft,
  type EnterText,
  type FormulaDraftHistory,
  type LiveReference,
  type PickedDrag,
} from './formula-draft-history.ts';
import {
  formulaReferences,
  pointFormula,
  selectedCellAt,
  waitsForReference,
} from './formula-point.ts';
import { pointDraft, toggleDraft } from './formula-repeats.ts';
import { coverMerges, rangeOf, sameCell, selectCell, step, type Merges } from './selection.ts';
import { dataEdge, hiddenLinesOf, sheetFacts } from './sheet-facts.ts';

/** The first cell of the merged range that holds `cell`, or `cell`. */
const firstCell = (cell: GridPoint, merges: Merges): GridPoint =>
  selectCell(0, cell, merges).active;

/** `base` with a reference from `anchor` to `to`. A range end takes `to` alone. */
function write(
  base: Draft,
  anchor: GridPoint,
  to: GridPoint,
  sheet: string,
  merges: Merges,
  home: string | undefined
): Draft | null {
  const last = firstCell(to, merges);
  const range: GridRange = sameCell(last, anchor)
    ? { start: anchor, end: anchor }
    : coverMerges(rangeOf(anchor, to), merges);
  return pointDraft(base, range, sheet, last, home);
}

/** Which end of a range `written` is, or null when it is a whole reference. */
function endOf({ text, start, end }: Draft): 'first' | 'second' | null {
  if (text.slice(0, start).trimEnd().endsWith(':')) return 'second';
  return text.slice(end).trimStart().startsWith(':') ? 'first' : null;
}

/**
 * The corner that the next Shift and arrow key moves. A press keeps only its first cell, so the
 * corner is the one that gives the text of the pick again. Null when none does: another change came
 * between, such as a merge, and the reference is not a pick any more.
 */
function focusOf(
  live: LiveReference,
  sheet: string,
  merges: Merges,
  home: string | undefined
): GridPoint | null {
  const { anchor, base, caret, text } = live;
  const writes = (to: GridPoint): boolean =>
    write(base, anchor, to, sheet, merges, home)?.text === text;
  if (live.focus) return writes(live.focus) ? live.focus : null;
  if (writes(anchor)) return anchor;
  const range = formulaReferences(text, sheet, home).find(
    (r) => r.end + (base.after ?? 0) === caret
  )?.range;
  if (!range) return null;
  const { start, end } = range;
  const rows = anchor.row === start.row ? [end.row, start.row] : [start.row, end.row];
  const cols = anchor.col === start.col ? [end.col, start.col] : [start.col, end.col];
  const corners = rows.flatMap((row) => cols.map((col) => ({ row, col })));
  return corners.find(writes) ?? null;
}

/**
 * The pick `live` after F4 changed the markers of its whole reference, which `next` spans. A pick of
 * one end of a range stays a pick of that end, so the next one does not drop the other end.
 */
export function markedPick(
  live: LiveReference,
  next: Draft,
  sheet: string,
  home?: string
): LiveReference {
  const { base, anchor } = live;
  const { text, start, end } = next;
  const written = pointFormula(
    base.text,
    base.start,
    base.end,
    rangeOf(anchor, anchor),
    sheet,
    undefined,
    home,
    base.anySheet
  );
  const which = written && endOf(written);
  const colon = start + text.slice(start, end).lastIndexOf(':');
  const now = { ...live, text, caret: end, also: next.also };
  // With a space beside the `:`, F4 changes one end, and `next` spans that end alone.
  if (base.from) return { ...now, base: { ...next, from: base.from } };
  if (!which || colon < start) return { ...now, base: next };
  const span = which === 'first' ? { start, end: colon } : { start: colon + 1, end };
  return { ...now, base: { text, ...span } };
}

/** F4 keeps a repeated selection. A single pick leaves the caret after the new reference. */
export function togglePick(edits: CellEditing, was: Draft, live: LiveReference | null) {
  const next = toggleDraft(live?.also ? { ...was, also: live.also } : was);
  if (!next) return null;
  const sheet = edits.target?.entry.name;
  return {
    after: was.also ? next : { ...next, start: next.end },
    live: live && sheet !== undefined ? markedPick(live, next, sheet, edits.home?.name) : null,
    words: next.text.slice(next.start, next.end),
  };
}

/** An arrow key that can act on a pick. */
interface PickMove {
  readonly move: readonly [number, number];
  /** With Shift: move the far corner of the range. */
  readonly extends: boolean;
  /** With Control or Command: go to the edge of the data. */
  readonly jumps: boolean;
}

/** A key that can act on a pick, or `'switch'` for F2. */
export type PickKey = PickMove | 'switch';

/** The key `e` for `FormulaArrows.act`, or null for any other key and with another modifier. */
export function pickKeyOf(e: FieldKeys): PickKey | null {
  const jumps = e.ctrlKey || e.metaKey;
  if (e.altKey) return null;
  if (e.key === 'F2') return e.shiftKey || jumps ? null : 'switch';
  return Object.hasOwn(ARROWS, e.key) ? { move: ARROWS[e.key]!, extends: e.shiftKey, jumps } : null;
}

/** The `inputType` of text that the user types, also with an input method. */
const TYPED = /^insert(Text|CompositionText|FromComposition)$/;

/** What an arrow key writes. */
export interface ArrowPick {
  readonly next: Draft;
  readonly live: LiveReference;
  /** The cell to scroll into view. */
  readonly cell: GridPoint;
}

/** An open formula that takes keys. */
export interface OpenFormula {
  readonly draft: Draft;
  /** The last pick, while the draft is as it left it. */
  readonly live: LiveReference | null;
  /** The refusal of a commit of this very draft, or null. */
  readonly held: EditRefusal['code'] | null;
  /** Whether a commit refused this text, also when the caret moved since (`FormulaRefusal`). */
  readonly stops: boolean;
  /** The content of the cell before the edit. */
  readonly stored: string;
}

/** What the arrow keys ask of the formula draft. */
export interface ArrowHost {
  /**
   * The open formula in `field`, or null: another field, no formula, or an open list. Selected text
   * of a stored formula in a formula bar field is one too: a pick then opens the edit.
   */
  open(field: HTMLTextAreaElement, atCaret?: boolean): OpenFormula | null;
  /** The marked reference at this position, on the visible sheet. */
  reference(at: number): Pick<Draft, 'start' | 'end'> | undefined;
  /** The formula bar shows this cell editor while its own cell is out of view. */
  shownInBar(field: HTMLTextAreaElement): boolean;
  /** End a drag that still runs, and keep its reference. */
  end(): void;
  /** Whether the undo list of `field` holds `next`, or null when the draft did not take it. */
  write(field: HTMLTextAreaElement, next: Draft, enter: EnterText): boolean | null;
  /** The pick is the text that `field` has: only its caret goes to `next`. No edit opens. */
  place(field: HTMLTextAreaElement, next: Draft): void;
  /** The draft holds the pick `live`: publish it, draw its outline, and say `words`. */
  picked(live: LiveReference, words: string): void;
  /** F2 changed the use of the arrow keys in the draft `text`. The cell editor follows after this. */
  switched(text: string, uses: ArrowUses | null): void;
}

/** What F2 changes: whether the keys pick at each place, and the places where they pick anyway. */
interface ArrowMode {
  readonly picks: boolean;
  readonly at: Draft | null;
  readonly places: Draft[];
}

/** The key that `uses` asks for: a step finds the same place in every direction. */
const ANY_ARROW: PickMove = { move: [1, 0], extends: false, jumps: false };

/** After these refusals of a commit, a key can fill the missing part. A live pick always goes on. */
const INCOMPLETE: ReadonlySet<EditRefusal['code']> = new Set([
  'formula-syntax',
  'unreadable-formula',
]);

/** The arrow keys of the formula edits of one editor. */
export class FormulaArrows {
  readonly #edits: CellEditing;
  readonly #history: FormulaDraftHistory;
  readonly #host: ArrowHost;
  /** The open edit, by identity. */
  #edit: object | null = null;
  /** The draft as the last change left it: the first key picks only there in a formula bar field. */
  #at: Draft | null = null;
  /**
   * The last drafts that typing, a pick, or a completed name left: a key picks there also where the
   * arrow keys move the caret. An undo can come back to one. F2 to the caret forgets them.
   */
  #places: Draft[] = [];
  /**
   * Whether the keys pick in a bar field, when the user said so in the edit `edit`. `text`: the
   * formula at that time, for a choice that comes before the edit opens.
   */
  #chosen: { edit: object | null; readonly picks: boolean; readonly text: string } | null = null;
  /** The run of arrow keys that wrote last: one undo step. */
  #run: PickedDrag | null = null;
  /** The last answer of `uses`, with all that it depends on. */
  #known: { readonly facts: readonly unknown[]; readonly uses: ArrowUses | null } | null = null;

  constructor(edits: CellEditing, history: FormulaDraftHistory, host: ArrowHost) {
    [this.#edits, this.#history, this.#host] = [edits, history, host];
  }

  /** The draft changed, by the editor or by an input event of the type `kind`. */
  changed(text: string, start: number, end: number, kind = ''): void {
    this.#at = { text, start, end };
    // A new formula, also over a stored one. Its edit can open after this call.
    if (text === '=') this.#chosen = { edit: null, picks: true, text };
    if (TYPED.test(kind)) this.allow(this.#at);
  }

  /** The arrow keys can pick at `draft`, or move the pick there. */
  allow(draft: Draft): void {
    this.#places.push(draft);
    if (this.#places.length > MAX_PICK_STEPS) this.#places.shift();
  }

  /** The user chose `draft` for the next pick: the first key picks there in each field. */
  choose(draft: Draft): void {
    this.#at = draft;
    this.allow(draft);
  }

  /** Follow the open edit and its text: a choice of the user ends with its edit. */
  follow(edit: object | null, text: string): void {
    // The first character in a formula bar field comes before its edit opens.
    if (this.#edit !== null && edit !== this.#edit) this.#places = [];
    this.#edit = edit;
    const chosen = this.#chosen;
    if (!chosen) return;
    // A choice before the edit is for the formula that showed then.
    if (chosen.edit === null && edit !== null) chosen.edit = edit;
    else if (chosen.edit !== edit || (edit === null && chosen.text !== text)) this.#chosen = null;
  }

  /** No formula is open. */
  clear(): void {
    [this.#edit, this.#at, this.#chosen, this.#run] = [null, null, null, null];
    this.#known = null;
    this.#places = [];
  }

  /**
   * Whether the arrow keys pick at each place of the formula in `field`, not only where the user
   * types. `stored`: the content of the cell in the file.
   */
  #picksIn(field: HTMLTextAreaElement, stored: string): boolean {
    if (field === this.#edits.input) return this.#edits.field?.mode === 'enter';
    return this.#chosen ? this.#chosen.picks : !stored.startsWith('=');
  }

  #waits({ text, start, end }: Draft): ReturnType<typeof waitsForReference> {
    const sheet = this.#edits.target?.entry.name;
    return sheet === undefined || start !== end
      ? null
      : waitsForReference(text, end, sheet, this.#edits.home?.name);
  }

  /** Whether the selected text is one reference, or one end of a range, that a pick can replace. */
  #replaces(draft: Draft): boolean {
    const { target, merges } = this.#edits;
    if (!target || draft.start === draft.end) return false;
    const { active } = target.selection;
    return write(draft, active, active, target.entry.name, merges, this.#edits.home?.name) !== null;
  }

  /** Whether a stored formula with no open edit has a reference that a pick can replace. */
  #takes({ draft, live }: OpenFormula): boolean {
    return live !== null || this.#replaces(draft);
  }

  #mode(field: HTMLTextAreaElement, stored: string): ArrowMode {
    return { picks: this.#picksIn(field, stored), at: this.#at, places: this.#places };
  }

  /**
   * What an arrow key with no modifier does in the open formula in `field`, now and after F2. Null
   * where the key does not reach these rules: in an open list, under an input method, or with the
   * edited cell out of the window, which a key first shows again. With no open edit, F2 needs a
   * selected, picked or marked reference. Other text has no cue, nor does a cell that
   * opens no edit. The answer opens no edit.
   */
  uses(field: HTMLTextAreaElement | null): ArrowUses | null {
    const open = field && this.#host.open(field, true);
    if (!field || !open) return null;
    const { draft, live, held, stops, stored } = open;
    const mode = this.#mode(field, stored);
    const { target } = this.#edits;
    const facts = [
      ...[field, draft.text, draft.start, draft.end, live, held, stops, stored, this.#edit],
      ...[mode.picks, mode.at, mode.places, mode.places.length, mode.places.at(-1)],
      draft.also,
      ...[target?.revision, target?.sheet, target?.selection, this.#needsReveal(field)],
    ];
    // One key asks more than once: at its input, at the change of the caret, and at the paint.
    if (!this.#known?.facts.every((fact, i) => Object.is(fact, facts[i])))
      this.#known = { facts, uses: this.#usesIn(field, open, mode) };
    return this.#known!.uses;
  }

  // A scroll can reveal an ordinary offscreen edit. If a frozen pane covers it at every
  // position, the bar already shows the text. The keys still pick references there.
  // x:pane (CT_Pane, ECMA-376 Part 1, 18.3.1.66). See formula-stand-in.test.ts.
  #needsReveal(field: HTMLTextAreaElement): boolean {
    return (
      field.hasAttribute('data-offscreen') && !this.#edits.visiting && !this.#host.shownInBar(field)
    );
  }

  /**
   * F2 can select the marked A1 reference in a stored formula (x:f, CT_CellFormula,
   * ECMA-376 Part 1, 18.3.1.40 and 18.17.2.3.1). A caret alone still lets clicks
   * select cells. The cue and the key use the same test. See formula-cue.test.ts.
   */
  #atCaret({ draft, stored }: OpenFormula): Draft | null {
    const ref = this.#host.reference(draft.start);
    if (!ref || draft.text !== stored) return null;
    const selected = { ...draft, start: ref.start, end: ref.end };
    return this.#replaces(selected) && this.#edits.opens ? selected : null;
  }

  #usesIn(field: HTMLTextAreaElement, open: OpenFormula, mode: ArrowMode): ArrowUses | null {
    if (!this.#edits.editing && !open.live && open.draft.start === open.draft.end)
      return this.#atCaret(open) ? { now: 'caret', afterF2: 'pick' } : null;
    const { editing } = this.#edits;
    if (!editing && !(this.#takes(open) && this.#edits.opens)) return null;
    const now = this.#useIn(field, open, mode);
    if (now !== 'pick' && this.#needsReveal(field)) return null;
    return { now, afterF2: this.#useIn(field, open, this.#switched(field, open.draft, mode)) };
  }

  #useIn(field: HTMLTextAreaElement, open: OpenFormula, mode: ArrowMode): ArrowUse {
    if (this.#pick(ANY_ARROW, field, open, mode)) return 'pick';
    return field === this.#edits.input && mode.picks && !open.stops ? 'commit' : 'caret';
  }

  /** Act on a key in `field`. True: the key picked, or it found no cell. */
  act(field: HTMLTextAreaElement, key: PickKey, repeat = false): boolean {
    const open = this.#host.open(field, key === 'switch');
    if (!open) return false;
    if (key === 'switch') {
      if (!this.#edits.editing && !open.live && open.draft.start === open.draft.end) {
        const draft = this.#atCaret(open);
        if (!draft || repeat) return false;
        field.setSelectionRange(draft.start, draft.end);
        this.#at = null;
        return this.#switch(field, { ...open, draft });
      }
      return (repeat && field !== this.#edits.input) || this.#switch(field, open);
    }
    const pick = this.#pick(key, field, open, this.#mode(field, open.stored));
    if (!pick || pick === 'stay') return pick !== null;
    this.#host.end();
    this.#write(field, open, pick);
    return true;
  }

  /**
   * F2: the arrow keys pick, or move the caret. With a reference selected, they pick over it. In a
   * formula bar field, at a place that waits for a reference where they would not pick, they pick
   * from there. True when the key does no more: the cell editor has its own F2 (`CellEditor.mode`).
   */
  #switch(field: HTMLTextAreaElement, open: OpenFormula): boolean {
    const { draft } = open;
    // With no open edit, only a selected or picked reference of a stored formula takes a pick.
    if (!this.#edits.editing && !this.#takes(open)) return false;
    const was = this.#mode(field, open.stored);
    const next = this.#switched(field, draft, was);
    [this.#at, this.#places] = [next.at, next.places];
    const inCell = field === this.#edits.input;
    if (!inCell) this.#chosen = { edit: this.#edit, picks: next.picks, text: draft.text };
    this.#host.switched(draft.text, this.#usesIn(field, open, next));
    // The cell editor would leave the mode that picks.
    return !inCell || (next.picks && was.picks);
  }

  /** The mode that F2 at `draft` makes of `mode`. */
  #switched(field: HTMLTextAreaElement, draft: Draft, { picks, at, places }: ArrowMode): ArrowMode {
    const inCell = field === this.#edits.input;
    const stays = at !== null && sameDraft(at, draft);
    const here = !stays && (this.#replaces(draft) || (!inCell && this.#waits(draft) !== null));
    return here || !picks ? { picks: true, at: draft, places } : { picks: false, at, places: [] };
  }

  /** Write a pick. The run of these keys is one undo step, as a drag is. */
  #write(field: HTMLTextAreaElement, { draft, live }: OpenFormula, pick: ArrowPick): void {
    const { next, cell } = pick;
    const [last, history] = [this.#run, this.#history];
    const goes = last !== null && live === last.last && history.resume(last);
    // A run that changed no text yet is no step: the next key starts the step where the run began.
    const idle =
      !goes && last?.field === field && live === last.last && last.before.text === draft.text;
    const from = idle ? last : { before: draft, live };
    const run: PickedDrag = goes
      ? last
      : { field, before: from.before, live: from.live, last: null, native: true, wrote: false };
    this.#run = run;
    // A corner that moves inside a merged range changes no text, so it is no new step.
    const same = next.text === draft.text;
    const caret = { ...next, start: pick.live.caret, end: pick.live.caret };
    const enter: EnterText = (_field, text) => history.retype(run, text);
    if (same && !sameDraft(draft, caret)) this.#host.place(field, caret);
    const native = same ? run.native : this.#host.write(field, caret, enter);
    if (native !== null) [run.native, run.last] = [native, pick.live];
    // The pick can open the edit, from the selected text of a stored formula.
    if (goes || !same) history.keep(this.#edits.textMark?.edit ?? null, run);
    if (native === null) return;
    this.allow(caret);
    this.#host.picked(pick.live, next.text.slice(next.start, next.end).replaceAll('$', ''));
    const { host } = this.#edits;
    host.reveal(cell);
    host.schedule();
  }

  /**
   * What a step of an arrow key writes in the open formula in `field`, in the mode `mode`.
   * `'stay'`: no cell is left in that direction, and the draft stays. Null: the key keeps its use.
   */
  #pick(
    { move, extends: far, jumps }: PickMove,
    field: HTMLTextAreaElement,
    { draft, live, held }: OpenFormula,
    { picks, at: last, places }: ArrowMode
  ): ArrowPick | 'stay' | null {
    const { target, merges } = this.#edits;
    if (!target || (held && !live && !INCOMPLETE.has(held))) return null;
    if (!picks && !places.some((place) => sameDraft(place, draft))) return null;
    const sheet = target.entry.name;
    const home = this.#edits.home?.name;
    const focus =
      (live && live.sheet === target.entry.partName && focusOf(live, sheet, merges, home)) || null;
    let from = focus;
    let base = draft;
    let end = false;
    if (live && focus) {
      base = live.base;
      const written = write(base, live.anchor, focus, sheet, merges, home);
      end = !!written && endOf(written) !== null;
      if (!far && !end) from = live.anchor;
    } else {
      // Shift selects text, and Control or Command moves the caret by a word or a line. A cell
      // editor out of the window first comes back (`cell-editor.ts`).
      if (far || jumps || this.#needsReveal(field)) return null;
      // In a bar field, only where the last change left the caret.
      if (field !== this.#edits.input && !(last && sameDraft(last, draft))) return null;
      const place: ReturnType<typeof waitsForReference> =
        this.#waits(draft) ?? (this.#replaces(draft) ? {} : null);
      if (!place) return null;
      // A correction follows the selected reference. A new operand starts at the edited cell.
      from =
        place.from ??
        selectedCellAt(draft.text, draft.start, draft.end, sheet, home) ??
        target.selection.active;
    }
    const hidden = hiddenLinesOf(target.pkg, target.entry.partName);
    const part = jumps ? xmlPartOf(target.pkg, target.entry.partName) : undefined;
    const to = part
      ? dataEdge(sheetFacts(sheetIndex(part)), from!, move[0], move[1], hidden)
      : step(from!, move[0], move[1], merges, hidden);
    // The search past hidden lines has a bound (`step`): a cell that does not show is no pick.
    const none = sameCell(to, from!) || hidden.row(to.row) || hidden.col(to.col);
    const grows = !!live && !!focus && far && !end;
    if (!grows) base = replacing(base);
    const anchor = grows ? live.anchor : firstCell(to, merges);
    const next = write(base, anchor, to, sheet, merges, home);
    // The first key of a place that takes no reference, such as an array constant, keeps its use.
    if (!next) return focus ? 'stay' : null;
    if (none) return 'stay';
    const { text } = next;
    const caret = next.end + (base.after ?? 0);
    const at = grows ? to : anchor;
    return {
      next,
      live: {
        ...{ text, caret, base, anchor, focus: at, sheet: target.entry.partName },
        also: next.also,
      },
      cell: at,
    };
  }
}
