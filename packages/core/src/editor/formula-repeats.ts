// One change for the repeated references of a formula draft (`formula-draft.ts`). The user selects one
// whole reference, and asks with a key for the others that are the same. From then on, a press, a
// drag, an arrow key or F4 changes all of them, until the user stops it, moves the caret or types.
// The editor never starts this by itself: a plain pick replaces the selected reference alone, and a
// typed character replaces the selected text alone.
//
// "The same" is what the reference says, never a guess about what it means (ECMA-376 Part 1,
// 18.17.2.3 and 18.17.2.3.1). Two references are the same when they have the same form, the same
// corners in the same order, the same `$` markers, and the same sheet prefix. `Data!A1` and
// `'Data'!A1` name one sheet, so they are the same. These are not the same as `A1`: `$A1`, `A1:B2`,
// the `A1` in `A10`, `Data!A1`, and a prefix that names the sheet of the formula itself. The
// tokenizer reads the draft, so text in a string constant (18.17.2.1), a function name (18.17.2.4)
// and a name (18.17.2.5) never match. An operand of a range operator with spaces beside it
// (`A1 : B2`, 18.17.2.2) is a part of a longer reference, so it does not match either.
//
// The change is of all or of none: each written reference must read as one reference again. Each one
// keeps its own spelling of the prefix, unless the pick names another sheet. Only the draft of one
// formula changes. No other cell is read or written.
//
// The work follows the length of the text, which the tokenizer caps, and `MAX_REPEATS`. The standard
// does not say how an editor changes repeated references: the tests `__tests__/formula-repeats.test.ts`
// and `__tests__/formula-repeats-edit.test.ts` hold these rules. Nothing here has a DOM or evaluates
// a formula.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import { sheetNameKey, type RefEnd } from '../store/index.ts';
import {
  liveAt,
  sameDraft,
  type Draft,
  type LiveReference,
  type TextSpan,
} from './formula-draft-history.ts';
import {
  besideColon,
  pointDraft as pointOne,
  readDraft,
  toggleFormulaReference,
  type ReferenceToken,
} from './formula-point.ts';

/** The most references that one change writes, as many as the grid outlines. */
export const MAX_REPEATS = 64;

/** Why there is nothing to change together: no whole reference is selected, no other one, or too many. */
export type NoRepeats = 'choose' | 'none' | 'many';

/** What a reference says, without its spelling: the sheets, the form, the corners and the markers. */
function meaning({ sheet, shape, from, to }: ReferenceToken): string {
  const corner = (at: RefEnd | undefined): readonly unknown[] => [
    at?.col?.index,
    at?.col?.absolute,
    at?.row?.index,
    at?.row?.absolute,
  ];
  const sheets = sheet && [sheet.book, ...sheet.sheets.map(sheetNameKey)];
  return JSON.stringify([sheets, shape, corner(from), corner(to)]);
}

/** The other references of the draft that are the same as the selected one, in text order. */
export function repeatsOf({ text, start, end }: Draft): readonly TextSpan[] | NoRepeats {
  const tokens = text.startsWith('=') ? readDraft(text.slice(1))?.tokens : undefined;
  const references = (tokens ?? []).filter(
    (t, k): t is ReferenceToken => t.kind === 'reference' && !besideColon(tokens!, k)
  );
  const spanOf = (t: ReferenceToken): TextSpan => ({
    start: t.start + 1,
    end: t.start + 1 + t.text.length,
  });
  const chosen = references.find((t) => spanOf(t).start === start && spanOf(t).end === end);
  if (!chosen) return 'choose';
  const same = meaning(chosen);
  const others = references.filter((t) => t !== chosen && meaning(t) === same);
  if (others.length === 0) return 'none';
  return others.length < MAX_REPEATS ? others.map(spanOf) : 'many';
}

/** The length of the sheet prefix of a reference. No other part of a reference has a `!`. */
const prefixLength = (reference: string): number => reference.lastIndexOf('!') + 1;

/**
 * `one`, where the reference that `base` selects changed, with the same change at each of
 * `base.also`. Null when one of them does not read as that reference: then nothing changes.
 */
function repeated(base: Draft, one: Draft): Draft | null {
  const { text, start, end, also = [] } = base;
  if (also.length === 0) return one;
  const written = one.text.slice(one.start, one.end);
  const prefix = text.slice(start, start + prefixLength(text.slice(start, end)));
  // Another sheet: each reference takes the new prefix. Else each one keeps its own.
  const tail = written.startsWith(prefix) ? written.slice(prefix.length) : null;
  const spans = [...also, { start, end }].sort((a, b) => a.start - b.start);
  const now: TextSpan[] = [];
  let next = '';
  let from = 0;
  let at = start;
  for (const span of spans) {
    next += text.slice(from, span.start);
    const old = text.slice(span.start, span.end);
    const word = tail === null ? written : old.slice(0, prefixLength(old)) + tail;
    if (span.start === start) at = next.length;
    now.push({ start: next.length, end: next.length + word.length });
    next += word;
    from = span.end;
  }
  next += text.slice(from);
  const ends = new Map<number, number>();
  for (const t of readDraft(next.slice(1))?.tokens ?? [])
    if (t.kind === 'reference') ends.set(t.start + 1, t.start + 1 + t.text.length);
  if (now.some((span) => ends.get(span.start) !== span.end)) return null;
  const primary = now.find((span) => span.start === at)!;
  return { text: next, ...primary, also: now.filter((span) => span !== primary) };
}

/**
 * `base` with a reference to `range` of the shown sheet `sheet`, as `pointOne` writes it, and
 * with the same one at each of `base.also`. The offsets of the result span the first one.
 */
export function pointDraft(
  base: Draft,
  range: GridRange,
  sheet: string,
  movingCell?: GridPoint,
  home?: string
): Draft | null {
  const one = pointOne(base, range, sheet, movingCell, home);
  return one && repeated(base, one);
}

/**
 * The next `$` markers (F4) on the reference at the selection of `draft`, and on each of
 * `draft.also`. After a pick, the caret of `draft` is at the end of that reference.
 */
export function toggleDraft(draft: Draft): Draft | null {
  const one = toggleFormulaReference(draft.text, draft.start, draft.end);
  return one && repeated({ ...draft, start: one.start }, one);
}

/** Whether a choice of the edit `of` is one of `edit`. A choice can come before its edit opens. */
const ofEdit = (of: object | null | undefined, edit: object | null): boolean => !of || of === edit;

/** What shows of the repeated references: how many change together, or why none do. */
export type RepeatsShown = number | NoRepeats | null;

/** What the repeated references ask of the formula draft. */
export interface RepeatsHost {
  /** The draft in `field`, its last pick, and its open edit, or null when no formula takes a pick. */
  open(field: HTMLTextAreaElement): {
    readonly draft: Draft;
    readonly live: LiveReference | null;
    readonly edit: object | null;
  } | null;
  /** End a drag that still runs, and keep its reference. */
  end(): void;
  /** The next pick is of `draft`, also with the first arrow key. */
  chosen(draft: Draft): void;
  /** Put `to` in `field` as one undo step. `same`: only the selection changes. */
  back(field: HTMLTextAreaElement, to: Draft, same: boolean): void;
  /** Show and say `shown` for the formula `text`. */
  show(text: string, shown: RepeatsShown): void;
}

/**
 * The repeated references that the user chose in one open edit. The state is of one draft: another
 * text or caret, which no pick wrote, ends it, so it never comes back for a later selection.
 */
export class FormulaRepeats {
  readonly #host: RepeatsHost;
  /** The chosen draft, with its edit, or the draft that has nothing to choose. */
  #state: {
    readonly edit: object | null;
    readonly draft: Draft;
    readonly none?: NoRepeats;
  } | null = null;
  /** The draft at the start, which Escape puts back. */
  #from: Draft | null = null;

  constructor(host: RepeatsHost) {
    this.#host = host;
  }

  /**
   * Choose the references that are the same as the selected one in `field`, or say why none are. The
   * same key again says how many change. `opened`: `field` holds an open formula, so the key is always
   * one of the editor, and other text gives a message. False when the key keeps its other use.
   */
  choose(field: HTMLTextAreaElement, opened: boolean): boolean {
    this.#host.end();
    const open = this.#host.open(field);
    if (!open) return opened;
    const { draft, live, edit } = open;
    if (!(live ?? draft).also) {
      const found = repeatsOf(draft);
      if (found === 'choose' && !opened) return false;
      if (typeof found === 'string') this.#state = { edit, draft, none: found };
      else this.wrote(edit, (this.#from = { ...draft, also: found }));
      if (typeof found !== 'string') this.#host.chosen(draft);
    }
    this.#host.show(draft.text, this.shown);
    return true;
  }

  /**
   * Escape: put back the formula and the selected reference of the start, and leave the edit open.
   * False when no repeated references change together.
   */
  stop(field: HTMLTextAreaElement): boolean {
    const open = this.#host.open(field);
    const live = open?.live ?? null;
    if (!open || !(live ?? open.draft).also) return false;
    // After a redo of a pick there is no start: its own one is the draft that it changed.
    const { text, start, end } = this.#from ?? live?.base ?? open.draft;
    this.clear();
    this.#host.back(field, { text, start, end }, text === open.draft.text);
    this.#host.show(text, null);
    return true;
  }

  /** The editor put `draft` in the field: a step of the history or a cancel can bring a choice back. */
  wrote(edit: object | null, draft: Draft): void {
    if (draft.also && draft.start < draft.end) this.#state = { edit, draft };
  }

  /** `draft` with the chosen references, while it is as the choice or F4 left it. */
  marked(edit: object | null, draft: Draft): Draft {
    const { edit: of, draft: chosen } = this.#state ?? {};
    const same = chosen?.also && ofEdit(of, edit) && sameDraft(chosen, draft);
    return same ? { ...draft, also: chosen.also! } : draft;
  }

  /**
   * Follow the draft that the field shows. True when it is not the chosen one any more: the user
   * typed or moved the caret. `live` is the last pick, which can hold the choice.
   */
  follow(edit: object | null, draft: Draft, live: LiveReference | null): boolean {
    const now = liveAt(live, draft);
    // A redo comes back to a pick of a choice.
    if (now?.also) this.#state = { edit, draft: now.base };
    if (!this.#state || now?.also || this.marked(edit, draft).also) return false;
    const { edit: of, draft: was, none } = this.#state;
    if (none && ofEdit(of, edit) && sameDraft(was, draft)) return false;
    this.clear();
    return !none;
  }

  /** How many references change together, or why none do. */
  get shown(): RepeatsShown {
    const { draft, none } = this.#state ?? {};
    return none ?? (draft?.also ? draft.also.length + 1 : null);
  }

  clear(): void {
    [this.#state, this.#from] = [null, null];
  }
}
