// What a press on the grid does to the formula draft (`formula-draft.ts`), from the keys that the
// user holds. A press with no key, or with Shift, writes in place of the last pointed reference.
//
// Shift extends a reference. After a pick, the range goes from the first cell of that pick. At a
// reference that the user typed or that the cell stores, it goes from the first cell as written, for
// the caret at any place of the reference and for the whole reference selected (`extendFormula`). The
// user sees that range, so no merged cell adds more columns or rows to it. With one end of a range
// selected, only that end moves. Whole columns and rows have no first cell, so Shift is refused there.
//
// A press with the platform modifier (`addsRange`: Control or Command)
// keeps that reference and adds one argument after it, as the same press adds a range to a
// selection of cells. It does the same after a whole argument of another kind, such as a name that
// the workbook defines (Part 1, 18.17.2.5), a number, or `B2*2`. A press with any other key writes
// nothing: it would drop a reference that the user wants to keep.
//
// Only a function that takes a list of arguments takes one more (`SUM`, ECMA-376 Part 1, 18.17.2.4
// and 18.17.7.306). An argument has a meaning by its position in other calls, and a comma in a group
// is the union operator (Part 1, 18.17.2.2), so a press with the modifier is refused there. In
// parentheses, a press with a modifier key never goes to the grid, which would commit the formula
// without the reference.
//
// The user can type the last `)` too early. When the whole formula is one call that takes a list,
// and the caret is right after its `)`, a press with the platform modifier adds the argument before
// that `)`. The caret stays after it. In every other complete formula with a closing parenthesis,
// such as `=SUM(B2)*2`, the place of the argument is not clear. There a press with a modifier key,
// other than Shift alone, is refused. Text that the commit refuses for its syntax goes to the grid:
// the refused commit keeps the draft and gives a better reason.
//
// A press with no key, or with Shift, replaces a selected name or number, as it replaces a selected
// reference. Where a reference cannot stand, such as in an array constant (Part 1, 18.17.2.1), it is
// refused. In an open edit it is also refused with a part of a name or a number selected, or with text
// inside a string or another constant: the grid would commit the formula, and the next key would
// write over the pressed cell. A press with another key is refused while a name or a number is
// selected.
//
// A press on a heading or on the corner of the sheet adds no whole columns or rows. With a modifier
// key, Shift included, it is refused where the same press on a cell writes or is refused. With no
// key, or with Shift alone after the last `)`, it goes to the grid.
//
// After a refused commit, a press with a modifier key can fill a missing operand. At any other place
// in parentheses, or after them, it writes nothing and gives the reason of the commit again
// (`refusePress`): another commit from the grid could apply. A refusal that is not about the text
// changes one rule: the next press adds nothing before a last `)`, and says so.
//
// With no open edit, the caret of a focused formula bar field can be in a stored formula. The
// modifier then opens the edit, but only on a cell and only after a whole argument of a list, or after
// the last `)` as in an open edit. After that `)` it is refused where the open edit refuses it: the
// next key would write over the pressed cell. Every other press goes to the grid as with no caret
// there, and so does a press that is refused here while no edit can open, such as in a locked cell.
// After an arrow key that picked the cell of the reference there, a press replaces it as in an edit.
//
// The standard does not say how an editor takes a reference from the pointer: the tests
// `__tests__/formula-add-reference.test.ts`, `__tests__/formula-closed-call.test.ts` and
// `__tests__/formula-selected-operand.test.ts` hold these rules.
//
// Nothing here has a DOM listener or writes a draft.

import type { GridPoint } from '../contracts/index.ts';
import { formulaScope } from '../store/formula/references.ts';
import type { CellEditing } from './cell-editing.ts';
import { SAVE_REFUSAL_CODES, type EditRefusal } from './cell-input.ts';
import { unquotedCriterionAt } from './formula-arguments.ts';
import { replacing, sameDraft, type Draft, type LiveReference } from './formula-draft-history.ts';
import {
  closedFormula,
  extendFormula,
  firstCellAt,
  nextArgument,
  nextArgumentOfClosed,
  selectedOperand,
} from './formula-point.ts';
import { pointDraft } from './formula-repeats.ts';
import { inParentheses } from './formula-suggest.ts';
import { addsRange } from './grid-pointer.ts';
import type { Hit } from './painted-hit.ts';

/**
 * Point in place of the last reference, add one more, or a press that the draft cannot take: with
 * other keys, or on a heading with a modifier key or with Shift alone.
 */
export type PressKind = 'point' | 'add' | 'other' | 'heading' | 'shift-heading';

/**
 * The draft that a press writes in, or null: the grid takes the press. The draft stays as it is for
 * a press that is refused, and for one that finds the refusal of a commit still true (`held`).
 */
export type PressBase = Draft | 'refused' | 'held' | null;

/** What a press on `on` asks for, or null for a press on a heading with no modifier key. */
export function pressKind(
  e: PointerEvent,
  stage: Element | undefined,
  on: Hit['kind']
): PressKind | null {
  const modified = e.altKey || e.ctrlKey || e.metaKey;
  if (on !== 'cells') return modified ? 'heading' : e.shiftKey ? 'shift-heading' : null;
  if (addsRange(e, stage)) return 'add';
  return modified ? 'other' : 'point';
}

/** The draft at a press. */
export interface PressedDraft {
  readonly draft: Draft;
  readonly live: LiveReference | null;
  /** The last refusal while this very draft was open, or null. */
  readonly held: EditRefusal | null;
  /** The name of the sheet of the press: the shown one, or the one that a tab asks for. */
  readonly sheet: string;
  /**
   * The workbook, the sheet of the open edit, which can be another one, and whether an edit is or
   * can be open: the draft can be a stored formula.
   */
  readonly edits: Pick<CellEditing, 'target' | 'home' | 'editing' | 'opens'>;
}

const COMMIT_CODES: ReadonlySet<EditRefusal['code']> = new Set(SAVE_REFUSAL_CODES);

/** The refusals of an open edit that say nothing about its text. */
const NOT_THE_TEXT: ReadonlySet<EditRefusal['code']> = new Set(['composing', 'loading']);

/** The refusals of a commit that only another formula text can answer. */
const NEEDS_NEW_TEXT: ReadonlySet<EditRefusal['code']> = new Set([
  'formula-syntax',
  'unreadable-formula',
  'r1c1-formula',
  'unsupported-function',
  'unknown-formula-reference',
  'unfinished-name',
]);

/** Whether `refusal` can be the one of a commit of the open edit, also a commit before a save. */
const refusesCommit = ({ code, command }: EditRefusal): boolean =>
  COMMIT_CODES.has(code) && (!command || command === 'commit' || command === 'save');

/** Say why a press wrote nothing. The refusal of a commit gives its reason again. */
export function refusePress(edits: CellEditing, base: 'refused' | 'held'): void {
  const { refusal } = edits;
  if (base === 'refused' || !refusal) return void edits.refuse({ code: 'formula-reference' });
  const { command, ...reason } = refusal;
  edits.refuse(command === 'commit' ? refusal : reason, 'commit');
}

/**
 * The draft that a press at `cell` writes in. A press on a heading gives a cell of its band.
 * `extend`: the press holds Shift.
 */
export function pressBase(
  pressed: PressedDraft,
  cell: GridPoint,
  kind: PressKind,
  extend = false
): PressBase {
  const base = placeOf(pressed, cell, kind);
  if (!base || typeof base === 'string') return base;
  if (kind !== 'point' || !extend) return replacing(base);
  // A live pick goes on from its own first cell.
  if (base !== pressed.draft) return base;
  const { text, start, end } = base;
  const from = firstCellAt(text, start, end);
  if (!from) return base;
  const { home, opens } = pressed.edits;
  if (from !== 'lines' && extendFormula(text, start, end, cell, pressed.sheet, home?.name))
    return { ...base, from };
  return opens ? 'refused' : null;
}

/** The place that a press at `cell` writes in, before Shift counts. */
function placeOf(
  { draft, live, held, sheet, edits }: PressedDraft,
  cell: GridPoint,
  kind: PressKind
): PressBase {
  const { target } = edits;
  if (!target || (kind.endsWith('heading') && !edits.editing)) return null;
  const home = edits.home?.name;
  const point = (base: Draft): Draft | null =>
    pointDraft(base, { start: cell, end: cell }, sheet, undefined, home);
  const added = (add = nextArgument): Draft | null => {
    const { names, tables } = formulaScope(target.pkg);
    const known = (name: string): boolean =>
      names.has(name.toUpperCase()) || tables.has(name.toUpperCase());
    return add(draft.text, draft.start, draft.end, known);
  };
  const refused = (): PressBase => (edits.opens ? 'refused' : null);
  // The caret in a stored formula, where no arrow key picked: `held` is of an earlier edit.
  if (!edits.editing && !live && draft.start === draft.end) {
    if (kind !== 'add') return null;
    const ended = draft.start === draft.text.length && !!closedFormula(draft.text);
    const next = added(ended ? nextArgumentOfClosed : nextArgument);
    if (next && point(next)) return next;
    return ended ? refused() : null;
  }
  const operand = selectedOperand(draft.text, draft.start, draft.end);
  if (operand && kind === 'point' && (operand.base || edits.editing)) {
    if (operand.base && point(operand.base)) return operand.base;
    return held && refusesCommit(held) ? 'held' : refused();
  }
  // Whether the reference only goes in at an empty operand position (Part 1, 18.17.2.2). The span
  // that `pointDraft` returns covers the new reference, including any absolute markers.
  const fills = (): boolean => {
    const next = draft.start === draft.end ? point(draft) : null;
    return (
      !!next &&
      next.start === draft.start &&
      next.text.length - draft.text.length === next.end - next.start
    );
  };
  // Whether the grid would commit the formula without the reference that the user wants.
  const loses = (): boolean =>
    edits.editing &&
    (inParentheses(draft.text, draft.start) ||
      inParentheses(draft.text, draft.end) ||
      (kind !== 'shift-heading' && !!closedFormula(draft.text)));
  if (held && (kind === 'point' || refusesCommit(held))) {
    if ((held.code === 'formula-syntax' || held.code === 'unreadable-formula') && fills())
      return kind === 'point' || kind === 'add' ? draft : 'refused';
    return kind !== 'point' && loses() ? 'held' : null;
  }
  if (kind === 'add') {
    // The second press of a double-click points at the same cell: it adds no second amount.
    if (live && point(live.base)?.text === draft.text) return live.base;
    const next = added() ?? (held ? null : added(nextArgumentOfClosed));
    if (next) return point(next) ? next : 'refused';
  }
  const base = live && point(live.base) ? live.base : point(draft) ? draft : null;
  if (kind === 'point') return base;
  if (!base) return loses() ? 'refused' : operand?.base ? refused() : null;
  return kind === 'add' && fills() ? draft : 'refused';
}

/** Keep a refused formula and its caret together until the user moves or changes the text. */
export class FormulaRefusal {
  /** The last refusal that `follow` read. */
  #refusal: EditRefusal | null = null;
  /** The draft of a refused commit, until its text changes. `held`: the caret did not move. */
  #refused: { readonly draft: Draft; held: boolean } | null = null;
  /** The formula that a commit refused for its text, until the text changes or the edit ends. */
  #stopped: string | null = null;

  held(draft?: Draft): EditRefusal | null {
    if (!this.#refused?.held || (draft && !sameDraft(this.#refused.draft, draft))) return null;
    return this.#refusal;
  }

  /**
   * Whether a commit refused the formula `text`, and only another text can commit. An arrow key that
   * picks no cell then moves the caret to the place to correct, and tries no commit.
   */
  stops(text: string): boolean {
    return this.#stopped === text;
  }

  follow(
    edits: CellEditing,
    field: HTMLTextAreaElement | null,
    text: string | null
  ): 'hold' | 'moved' | 'clear' | null {
    const { refusal, input } = edits;
    if (text !== this.#stopped) this.#stopped = null;
    if (refusal !== this.#refusal) {
      // A save commits first, and gives the refusal of that commit as its own.
      const commit = edits.refusedBy === 'commit' || refusal?.command === 'save';
      if (refusal && commit && NEEDS_NEW_TEXT.has(refusal.code)) this.#stopped = text;
      this.#refusal = refusal;
      this.#refused = null;
      const at = field ?? input;
      if (refusal && text !== null && at && !NOT_THE_TEXT.has(refusal.code)) {
        // A comparison criterion is a string (ECMA-376 Part 1, 18.17.7.55). Put the caret
        // before the operator once, so typing a quote starts the correction in the same field.
        if (
          commit &&
          refusal.formulaCorrection === 'quote-criterion' &&
          at === field &&
          at.value === text
        ) {
          const problem = unquotedCriterionAt(text);
          if (problem) {
            if (at === input) edits.field?.correctText();
            at.setSelectionRange(problem.offset, problem.offset);
          }
        }
        const { selectionStart: start, selectionEnd: end } = at;
        // A pending edit or a refused press says nothing about the text. A pick can continue.
        const held = refusal.code !== 'edit-pending' && refusal.code !== 'formula-reference';
        this.#refused = { draft: { text, start, end }, held };
        if (held) return 'hold';
      }
    }
    const refused = this.#refused;
    if (!refused) return null;
    if (text !== refused.draft.text) {
      this.#refused = null;
      return text === null ? null : 'clear';
    }
    if (
      field &&
      !sameDraft(refused.draft, { text, start: field.selectionStart, end: field.selectionEnd })
    ) {
      refused.held = false;
      return 'moved';
    }
    return null;
  }
}
