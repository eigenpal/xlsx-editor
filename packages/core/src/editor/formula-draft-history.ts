// The undo steps of an open formula edit (`formula-draft.ts`). One press, or one whole drag, on
// the grid is one step: undo puts back the text and the selected range of the press, so the next
// press replaces the same reference, and redo writes the last reference again. A canceled drag has
// no step. A run of arrow keys that picks a reference is one step, as a drag is (`resume`). Each F4
// and each completed name is one step too, with the caret and the live reference of
// before and after. The field's own undo selects the characters that it puts back, such as the `D`
// of `=D15`, so the next key would replace a part of the reference. Every other edit stays a step of
// the field's own undo list, which the browser keeps.
//
// The toolbar has no history key. Its undo takes the typing since the last step, or since the edit
// opened, as one step (`keepTyping`). Each undo that the browser makes for a key in that typing also
// waits as a `typed` step, for the redo of the toolbar. The keys leave it to the browser while its
// list has it. A redo takes it out: its text is typing in the browser's list again.
//
// The two fields share one edit. The first change in the other field brings the steps there
// (`#adopt`): the undo goes on past the text that the keyboard came to, and sets it directly. The
// list of the browser is never asked for an entry of another field.
//
// The two lists agree because a drag is one entry of the browser's list too: each step of a drag
// first takes the entry of the step before it out (`retype`). A step then goes through that list
// (`stepField`), so the typing before it can still be undone. When the list does not hold the step,
// the text is set directly, and the undo key stops there until the user types.
//
// A browser can have one undo list for the page. So the history keys do nothing where the list has
// no more entries of this field and this edit: one more step could change another field, such as the
// name box, or the text of a cell that the same field edited before.
//
// The steps belong to one edit of one editor, never reach the store, and go with the edit. The
// draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at the commit. The
// standard does not say how an editor undoes a draft: the test
// `__tests__/formula-draft-history.test.ts` holds these rules.

import type { GridPoint } from '../contracts/index.ts';
import type { CellEditing } from './cell-editing.ts';
import { insertFieldText } from './formula-field.ts';

/** A draft with its selected range, in UTF-16 code units: the caret when the ends are equal. */
export interface Draft {
  readonly text: string;
  readonly start: number;
  readonly end: number;
  /** How many characters after a new reference its caret goes: 1 for the `)` of a closed call. */
  readonly after?: number;
  /** The first cell of the reference there, when a pick keeps it and moves the other end only. */
  readonly from?: GridPoint;
  /**
   * The tab of the sheet of the edit showed that sheet again for this draft, so the next pick there
   * can replace a reference to another sheet (`PickOwner.keep`).
   */
  readonly anySheet?: boolean;
  /** The other references that the next pick or F4 changes too (`formula-repeats.ts`). */
  readonly also?: readonly TextSpan[];
}

/** A part of a draft, in UTF-16 code units. The end is exclusive. */
export interface TextSpan {
  readonly start: number;
  readonly end: number;
}

/** `base` for a pick that writes over its whole reference. */
export function replacing(base: Draft): Draft {
  if (!base.from) return base;
  const { from: _, ...rest } = base;
  return rest;
}

/** Whether two drafts have the same text and the same selected range. */
export const sameDraft = (a: Draft, b: Draft): boolean =>
  a.text === b.text && a.start === b.start && a.end === b.end;

/** The reference of the last press or arrow key, while its text and its caret stay as it left them. */
export interface LiveReference {
  readonly text: string;
  readonly caret: number;
  /** The draft that the next press writes in. */
  readonly base: Draft;
  /** The cell that Shift extends from, and the part name of its sheet. */
  readonly anchor: GridPoint;
  /** The cell that an arrow key reached last (`formula-arrows.ts`). A press gives none. */
  readonly focus?: GridPoint;
  readonly sheet: string | undefined;
  /** The other references of `text` that the pick wrote (`Draft.also` of `base`). */
  readonly also?: readonly TextSpan[];
}

/** The live reference `live` while `draft` is as the last pick left it, or null. */
export const liveAt = (live: LiveReference | null, draft: Draft): LiveReference | null =>
  live?.text === draft.text && draft.start === live.caret && draft.end === live.caret ? live : null;

/** What a live reference belongs to: its open edit, or its cell when the pick opened no edit. */
export class PickOwner {
  #edit: object | null = null;
  #cell = '';
  /** The draft that a tab brought back to the sheet of its edit, with that edit. */
  #kept: { readonly edit: object | null; readonly draft: Draft } | null = null;

  /** The tab of the sheet of `edit` showed that sheet again, with `draft` open. */
  keep(edit: object | null, draft: Draft | undefined): void {
    this.#kept = draft ? { edit, draft } : null;
  }

  /** `draft` of `edit`, with `anySheet` while it is as the tab found it. */
  marked(edit: object | null, draft: Draft): Draft {
    const kept = this.#kept;
    return kept?.edit === edit && sameDraft(kept.draft, draft)
      ? { ...draft, anySheet: true }
      : draft;
  }

  /** Follow the open edit and the active cell. True when a reference from before is not live here. */
  changed({ textMark, target }: Pick<CellEditing, 'textMark' | 'target'>): boolean {
    const { row, col } = target?.selection.active ?? {};
    const [edit, cell] = [textMark?.edit ?? null, `${target?.sheet},${row},${col}`];
    const changed = this.#edit ? this.#edit !== edit : this.#cell !== cell;
    [this.#edit, this.#cell] = [edit, cell];
    return changed;
  }
}

/** What the history reads and keeps of a drag, or of a run of arrow keys. */
export interface PickedDrag {
  readonly field: HTMLTextAreaElement;
  /** The draft and the live reference at the press. */
  readonly before: Draft;
  readonly live: LiveReference | null;
  /** The reference that the drag wrote last. */
  last: LiveReference | null;
  /** The drag resizes a reference (`formula-edge.ts`). The next press does not replace it. */
  readonly edge?: object;
  /** The browser's undo list holds the drag as one entry, or not at all (`wrote` false). */
  native: boolean;
  wrote: boolean;
}

/** An edit that the editor wrote: one press or drag, one F4, or one completed name. */
export interface WrittenEdit {
  readonly field: HTMLTextAreaElement;
  /** The draft and its live reference before the edit. */
  readonly before: Draft;
  readonly live: LiveReference | null;
  /** The draft and its live reference after the edit. */
  readonly after: Draft;
  readonly afterLive: LiveReference | null;
  /** A pointer released a range in this edit. */
  readonly draggedRange?: boolean;
  /** The browser's undo list holds the edit as its last entry. */
  native: boolean;
}

/** One undo step. */
interface PickStep extends WrittenEdit {
  /** Other edits came between the step before this one and this one. */
  readonly over: boolean;
  /** Typing after a step, which the browser undid. It only ever waits for a redo. */
  readonly typed: boolean;
}

/** Put `text` in the focused `field`. True when the field's own undo list follows it. */
export type EnterText = (field: HTMLTextAreaElement, text: string) => boolean;

export type HistoryKind = 'undo' | 'redo';

/** The most steps of one edit. One more stays an entry of the browser's list. */
export const MAX_PICK_STEPS = 100;

/** How many characters `was` and `text` share at the start, and then at the end. */
function shared(was: string, text: string): readonly [from: number, after: number] {
  const most = Math.min(was.length, text.length);
  let from = 0;
  while (from < most && was[from] === text[from]) from += 1;
  let after = 0;
  while (after < most - from && was[was.length - 1 - after] === text[text.length - 1 - after])
    after += 1;
  return [from, after];
}

/** Type `text` over the part of the focused `field` that differs from it. */
export const typeOver: EnterText = (field, text) => {
  const was = field.value;
  if (was === text) return true;
  const [same, after] = shared(was, text);
  // A text that only gets shorter types its last kept character again: one insert, one undo step.
  const from = same + after === text.length && same > 0 ? same - 1 : same;
  field.setSelectionRange(from, was.length - after);
  insertFieldText(field, text.slice(from, text.length - after));
  return field.value === text;
};

/**
 * One step of the undo list of the focused `field`, to `text`. A browser can join a reference to
 * the typing before it: the rest of `text` is then typed again. False when the list has no step.
 */
function stepField(field: HTMLTextAreaElement, kind: HistoryKind, text: string): boolean {
  const was = field.value;
  const doc = field.ownerDocument as Document & { execCommand?: (command: string) => boolean };
  try {
    doc.execCommand?.(kind);
  } catch {
    return false;
  }
  return field.value !== was && typeOver(field, text);
}

/** The undo steps of the open formula edit of one editor. */
export class FormulaDraftHistory {
  /** The open edit, by identity. */
  #edit: object | null = null;
  #steps: PickStep[] = [];
  /** How many of the steps are in the draft. The others wait for a redo. */
  #at = 0;
  /** Other edits came after the last step in the draft. */
  #above = false;
  /** The draft before the first step: the text that the edit opened with. */
  #root: Draft | null = null;
  /** The text under which the browser's list has no entry of `#last` in this edit. */
  #under: string | null = null;
  /** The field that the browser undoes for a key, with its text before that, until its event. */
  #leaving: { readonly field: HTMLTextAreaElement; readonly text: string } | null = null;
  /** The field that changed the draft last: the browser's list ends with its entries. */
  #last: HTMLTextAreaElement | null = null;
  /** The text at which the browser's list has no redo of this edit. */
  #ceiling: string | null = null;
  /**
   * The field with the keyboard, and the text that its own undo stops at, or null when that is not
   * known. `at` says whether the field typed since then, or its undo came back there.
   */
  #floor: {
    readonly field: HTMLTextAreaElement;
    readonly text: string | null;
    at: 'opened' | 'typed' | 'undone';
  } | null = null;
  #quiet = false;

  /** An `input` event of a drag that writes its next text at once: nobody else hears of it. */
  get quiet(): boolean {
    return this.#quiet;
  }

  /** The field that had the keyboard last in the open edit, or null. */
  get field(): HTMLTextAreaElement | null {
    return this.#floor?.field ?? null;
  }

  /** Follow the open edit, and the field `shown` that has the keyboard and shows `text`. */
  follow(edit: object | null, shown: HTMLTextAreaElement | null, text: string): void {
    this.#open(edit);
    if (edit === null) {
      this.#clear();
      this.#floor = shown && { field: shown, text, at: 'opened' };
    } else if (shown && this.#floor?.field !== shown)
      // The keyboard came from the other field of the edit. Only the field that changed the draft
      // last has steps to undo.
      this.#floor =
        this.#floor && this.#last === shown
          ? { field: shown, text: this.#under, at: this.#under === text ? 'opened' : 'typed' }
          : { field: shown, text, at: 'opened' };
    // The first character in a formula bar field came before this call, but not before the floor.
    if (edit === null || !this.#floor) return;
    this.#root ??= endOf(this.#floor.text ?? text);
    this.#under ??= this.#root.text;
  }

  #open(edit: object | null): void {
    // The first character in a formula bar field comes before its edit opens.
    if (this.#edit !== null && edit !== this.#edit) this.#clear();
    this.#edit = edit;
  }

  #clear(): void {
    [this.#steps, this.#at, this.#above] = [[], 0, false];
    [this.#root, this.#under, this.#floor] = [null, null, null];
    [this.#edit, this.#last, this.#ceiling, this.#leaving] = [null, null, null, null];
  }

  /** The browser's list has no more entries of this edit under or over the text of `field`. */
  #cut(field: HTMLTextAreaElement, text: string): void {
    for (const step of this.#steps) step.native = false;
    [this.#ceiling, this.#under] = [text, text];
    this.#floor = { field, text, at: 'opened' };
  }

  /** The keyboard is in `to`, not in a field of the editor: text typed there goes on the list. */
  away(field: HTMLTextAreaElement, to: EventTarget | null): void {
    const el = to as Partial<Element> | null;
    if (this.#floor?.field === field && el?.closest?.('input, textarea, [contenteditable]'))
      this.#cut(field, field.value);
  }

  // ------------------------------------------------------------------ the edits

  /** Any `input` event of `field`: its own undo can be back at the text that it stops at. */
  noted(field: HTMLTextAreaElement, inputType: string): void {
    if (this.#floor?.field !== field) return;
    const back = inputType === 'historyUndo' && field.value === this.#floor.text;
    this.#floor.at = back ? 'undone' : 'typed';
  }

  /**
   * An edit that is no step here. A step of the browser's own undo or redo, such as from its menu,
   * can cross a step here: returns the draft and the live reference that it goes to. An undo of the
   * typing after a step comes back to the live reference of that step, and keeps its own selection
   * (`to` null).
   */
  input(
    edit: object | null,
    field: HTMLTextAreaElement,
    inputType: string
  ): { readonly to: Draft | null; readonly live: LiveReference | null } | null {
    this.#open(edit);
    const text = field.value;
    const was = this.#leaving?.field === field ? this.#leaving.text : null;
    this.#leaving = null;
    if (inputType === 'historyUndo') {
      const step = this.#steps[this.#at - 1];
      const own = (step ? step.field : this.#last) === field;
      const base = step ? step.after : this.#root;
      // The typing after the step went, not the step, also when both leave the same text.
      const typed = own && this.#last === field && !!base && (!step || this.#above);
      const crossed = was === step?.after.text && text === step?.before.text;
      const undone = typed && !crossed && was !== null && was.startsWith('=');
      this.#above = !own || text !== base?.text;
      if (undone) this.#undone(field, was);
      if (!step || !own) return null;
      if (!this.#above) return { to: null, live: step.afterLive };
      if (text !== step.before.text) return null;
      if (!undone) this.stepped('undo', true);
      return { to: step.before, live: step.live };
    }
    if (inputType === 'historyRedo') {
      const typed = this.#steps[this.#at];
      if (typed?.typed && typed.field === field && text === typed.after.text) {
        this.stepped('redo', true);
        return null;
      }
      // The browser went another way: the typed steps do not follow its list any more.
      if (typed?.typed) this.#steps = this.#steps.filter((waits) => !waits.typed);
      const step = this.#steps[this.#at];
      const own = step?.field === field;
      this.#above = !own || text !== step.before.text || step.over;
      if (!own || text !== step.after.text) return null;
      this.stepped('redo', step.native);
      return { to: step.after, live: step.afterLive };
    }
    this.#adopt(field, this.#floor?.field === field ? this.#floor.text : null);
    [this.#above, this.#last, this.#ceiling] = [true, field, null];
    return null;
  }

  /**
   * A new edit in `field` ends the redo. `text`: the draft before it. The typing of the other field
   * is then one step, and each step goes on in `field`, where the browser has no entry of it.
   */
  #adopt(field: HTMLTextAreaElement, text: string | null): void {
    const first = this.#steps[0];
    // The text before the first step stays with the keys. The new typing starts from that step.
    if (this.#at === 0 && first && !first.typed) this.#root = first.before;
    this.#steps.length = this.#at;
    if (this.#last === null || this.#last === field) return;
    if (this.#above && text?.startsWith('=')) this.#keepRun(this.#last, endOf(text));
    this.#under = text;
    this.#steps = this.#steps.map((step) => ({ ...step, field, native: false }));
  }

  /** The typing since the last step, up to `after`, is one step of `field`. */
  #keepRun(field: HTMLTextAreaElement, after: Draft): void {
    const last = this.#steps[this.#at - 1];
    const before = last ? last.after : this.#root;
    if (!before) return;
    this.#above = false;
    if (before.text === after.text) {
      // Typed and deleted again: the browser's list does not end with the step.
      if (last) last.native = false;
      return;
    }
    this.#joinNext(field, this.#at, after.text);
    this.#insert({
      field,
      before,
      live: last ? last.afterLive : null,
      after,
      afterLive: null,
      native: false,
      over: false,
      typed: false,
    });
    this.#at += 1;
  }

  /** The browser takes an undo key in `field`. */
  leave(field: HTMLTextAreaElement): void {
    this.#leaving = { field, text: field.value };
  }

  /** The browser undid typing in `field`, from the text `was`: it waits for a redo. */
  #undone(field: HTMLTextAreaElement, was: string): void {
    const text = field.value;
    if (text === was) return;
    const last = this.#steps[this.#at - 1];
    const end = was.length - shared(was, text)[1];
    const live = (at: string): LiveReference | null =>
      last && at === last.after.text ? last.afterLive : null;
    this.#insert({
      field,
      before: { text, start: field.selectionStart, end: field.selectionEnd },
      live: live(text),
      after: { text: was, start: end, end },
      afterLive: live(was),
      native: true,
      over: this.#above,
      typed: true,
    });
  }

  /** Put `step` after the steps in the draft. Over the limit, the last redo goes first. */
  #insert(step: PickStep): void {
    this.#steps.splice(this.#at, 0, step);
    if (this.#steps.length <= MAX_PICK_STEPS) return;
    if (this.#steps.length > this.#at + 1) this.#steps.pop();
    else {
      this.#root = this.#steps.shift()!.after;
      this.#at -= 1;
    }
  }

  /** Write `text` for a drag in place of what it wrote before, as one entry of the field. */
  retype(drag: PickedDrag, text: string): boolean {
    const { field, before } = drag;
    if (drag.native && drag.wrote) {
      this.#quiet = text !== before.text;
      try {
        drag.native = stepField(field, 'undo', before.text);
      } finally {
        this.#quiet = false;
      }
    }
    const typed = typeOver(field, text);
    drag.wrote = text !== before.text;
    return drag.native && typed;
  }

  /** The drag ended with its text: it is one step, unless it changed nothing. */
  keep(edit: object | null, drag: PickedDrag, draggedRange = false): void {
    const { field, before, live, last, native } = drag;
    if (!last || last.text === before.text) return this.drop(drag, native);
    const afterLive = drag.edge ? null : last;
    this.wrote(edit, {
      field,
      before,
      live,
      after: caretOf(last),
      afterLive,
      native,
      draggedRange,
    });
  }

  /** Only a range that just ended in this field. Never reach an earlier edit or a typed character. */
  canRetract(field: HTMLTextAreaElement, live: LiveReference | null): boolean {
    const step = this.#steps[this.#at - 1];
    return !!(
      live &&
      !this.#above &&
      step?.draggedRange &&
      step.field === field &&
      step.afterLive === live &&
      liveAt(live, {
        text: field.value,
        start: field.selectionStart,
        end: field.selectionEnd,
      })
    );
  }

  /**
   * Open the last step again when `drag` made it, so the next arrow key of a run writes in it and
   * `keep` ends it once more. False when another edit came after it.
   */
  resume(drag: PickedDrag): boolean {
    const step = this.#steps[this.#at - 1];
    if (!step || this.#above || step.field !== drag.field || step.afterLive !== drag.last)
      return false;
    this.#steps.splice(this.#at - 1, 1);
    [this.#at, this.#above] = [this.#at - 1, step.over];
    [drag.native, drag.wrote] = [step.native, true];
    return true;
  }

  /** The editor wrote `step` in its field: it is one step, unless it changed no text. */
  wrote(edit: object | null, step: WrittenEdit): void {
    const { field, before, after, native } = step;
    if (after.text === before.text) return;
    this.#open(edit);
    this.#adopt(field, before.text);
    this.#insert({ ...step, over: this.#above, typed: false });
    this.#at += 1;
    [this.#above, this.#last, this.#ceiling] = [false, field, null];
    if (!native) this.#cut(field, after.text);
  }

  /** The drag wrote nothing that stays. `clean`: the browser's list has no entry of it to undo. */
  drop({ field, before }: PickedDrag, clean: boolean): void {
    if (!clean) return this.#cut(field, before.text);
    // The list can still redo it. The steps that wait for a redo are not in the list any more.
    this.#ceiling = before.text;
    for (const step of this.#steps.slice(this.#at)) step.native = false;
  }

  /** The step that was just undone never happened for the user: nothing redoes it. */
  forgetRedo(text: string): void {
    this.#steps.length = this.#at;
    this.#ceiling = text;
  }

  // ------------------------------------------------------------------ the keys

  /** A toolbar step belongs to one open edit, even when the same formula opens twice. */
  fieldFor(
    edit: object | null,
    text: string | null,
    kind: HistoryKind
  ): HTMLTextAreaElement | null {
    if (!edit || this.#edit !== edit || text === null) return null;
    const step = this.#steps[kind === 'undo' ? this.#at - 1 : this.#at];
    // The redo can start from the text before the formula, such as an empty cell.
    if (kind === 'redo')
      return step?.after.text.startsWith('=') && text === step.before.text ? step.field : null;
    if (!text.startsWith('=')) return null;
    if (step) return this.#above || text === step.after.text ? step.field : null;
    // No step: the typing since the edit opened. The undo of the first step stops before it.
    const next = this.#steps[0];
    if (!this.#above || !this.#root || text === this.#root.text) return null;
    return next && !next.typed && text === next.before.text ? null : this.#last;
  }

  /**
   * A key can leave the typing after a step to the browser. The toolbar has no
   * native undo key. Only when it needs this step, keep that run of text as one entry.
   * Keep later steps for redo. Never undo the page's last change in another field.
   */
  keepTyping(field: HTMLTextAreaElement): void {
    const { value: text, selectionStart: start, selectionEnd: end } = field;
    if (this.#above && this.#last === field) this.#keepRun(field, { text, start, end });
  }

  /** The step at `index` that waits for a redo comes right after the step that ends at `text`. */
  #joinNext(field: HTMLTextAreaElement, index: number, text: string): void {
    const next = this.#steps[index];
    if (next?.field === field && next.before.text === text)
      this.#steps[index] = { ...next, over: false };
  }

  /**
   * The step that a history key in `field` takes, or null when the key has no step here. The
   * browser has the typed text for a key, so only the toolbar (`typed`) takes it from there.
   */
  pick(
    field: HTMLTextAreaElement,
    kind: HistoryKind,
    typed = false
  ): {
    readonly to: Draft;
    readonly live: LiveReference | null;
    /** How the text goes in, or null: set it directly. */
    readonly enter: EnterText | null;
  } | null {
    const undo = kind === 'undo';
    const step = this.#steps[undo ? this.#at - 1 : this.#at];
    if (step?.field !== field || (undo && this.#above) || (step.typed && step.native && !typed))
      return null;
    if (field.value !== (undo ? step.after : step.before).text) return null;
    const listed: EnterText = (el, text) => step.native && stepField(el, kind, text);
    if (undo) return { to: step.before, live: step.live, enter: step.native ? listed : null };
    const to = { ...step.after };
    return {
      to,
      live: step.afterLive,
      enter: (el, text) => {
        const entered = listed(el, text) || typeOver(el, text);
        // Typed text keeps the caret that the browser gives it, as for the key.
        if (entered && step.typed) [to.start, to.end] = [el.selectionStart, el.selectionEnd];
        return entered;
      },
    };
  }

  /** The draft took the step of `pick`. `native`: through the list of the browser. */
  stepped(kind: HistoryKind, native: boolean): void {
    this.#leaving = null;
    if (kind === 'redo') {
      const step = this.#steps[this.#at]!;
      if (step.typed && native) {
        // The browser's list has the text again, so the undo key is the browser's too.
        this.#steps.splice(this.#at, 1);
        this.#above = true;
        // Text that went in as new typing leaves the browser no redo to stop.
        if (!step.native) this.#ceiling = null;
        return;
      }
      if (step.typed) {
        // Set directly, so the list does not have it: a step as any other.
        this.#steps[this.#at] = { ...step, typed: false };
        this.#joinNext(step.field, this.#at + 1, step.after.text);
      }
      this.#steps[this.#at]!.native = native;
      [this.#at, this.#above, this.#ceiling] = [this.#at + 1, false, null];
      if (!native) this.#cut(step.field, step.after.text);
      return;
    }
    const step = this.#steps[this.#at - 1]!;
    [this.#at, this.#above] = [this.#at - 1, step.over];
    if (!native) this.#cut(step.field, step.before.text);
  }

  /**
   * Whether the browser's list has nothing left of an open formula for a history key in `field`.
   * The edit stays open: a history key never cancels it. A value keeps the keys of its field.
   */
  ended(field: HTMLTextAreaElement, kind: HistoryKind): boolean {
    // A step that waits for a redo can start before the formula, such as from an empty cell.
    const formula = field.value.startsWith('=') || this.#steps.length > this.#at;
    if (kind === 'redo') return formula && (this.#last !== field || this.#ceiling === field.value);
    const floor = this.#floor;
    if (floor?.field !== field || floor.at === 'typed') return false;
    return floor.at === 'undone' || formula;
  }
}

/** The draft `text` with the caret at its end. */
const endOf = (text: string): Draft => ({ text, start: text.length, end: text.length });

/** The draft that a press left: the caret is after its reference. */
const caretOf = ({ text, caret }: LiveReference): Draft => ({ text, start: caret, end: caret });
