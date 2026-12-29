// What the user sees and hears of the keys in an open formula edit (`formula-draft.ts`).
//
// THE CUE: a short text at the end of the formula bar says what an arrow key does at the caret now,
// and what it does after F2. `FormulaArrows.uses` gives both from the rules that act on the keys, so
// the text cannot differ from them. Each adapter renders one empty node after its content field
// (`CUE_CLASS`), and this module fills it, so the two adapters show the same words. The node has a
// fixed width while a formula is open, and gives way in a narrow editor (`editor.css`): it moves no
// row, covers nothing, and takes no focus. It is no live region: its text changes with the typing.
//
// A stored formula that a formula bar field only shows has a cue too, while a reference is selected
// there: F2 lets an arrow key replace it. The cue opens no edit. Its room opens at the first such
// selection, after the pointer goes up, and stays while the field has the keyboard. So the text does
// not move under a pointer that selects it.
//
// While one change writes repeated references (`formula-repeats.ts`), the cue says how many, and that
// Escape stops it, or that F2 comes first where the arrow keys move the caret. When the user asked for
// them and there are none, it says why, until the text or the caret changes.
//
// THE VOICE: the live region of the grid says each reference that a key or a press wrote, each step
// of the undo, and each F2, once. These words are true only for the text that they were said for.
// When the text changes, the region drops them, unless another message took their place.
//
// The draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at the commit. The
// standard does not say how an editor shows the use of a key: the test
// `__tests__/formula-cue.test.ts` holds these rules.

import type { EditingHost } from './editing-host.ts';
import type { Draft, HistoryKind, LiveReference } from './formula-draft-history.ts';
import type { FormulaReference } from './formula-point.ts';
import { MAX_REPEATS, type NoRepeats, type RepeatsShown } from './formula-repeats.ts';
import { isElementNode } from './host-realm.ts';

/** What an arrow key does: pick a cell, move the caret in the text, or commit the edit and move. */
export type ArrowUse = 'pick' | 'caret' | 'commit';

/** What an arrow key does now, and what it does after F2. */
export interface ArrowUses {
  readonly now: ArrowUse;
  readonly afterF2: ArrowUse;
}

const CUE_CLASS = 'xlsx-cell-content-keys';

const NOW = {
  pick: 'formulaBar.arrows.pick',
  caret: 'formulaBar.arrows.caret',
  commit: 'formulaBar.arrows.commit',
} as const satisfies Record<ArrowUse, string>;
const AFTER_F2 = {
  pick: 'formulaBar.arrowsAfterF2.pick',
  caret: 'formulaBar.arrowsAfterF2.caret',
  commit: 'formulaBar.arrowsAfterF2.commit',
} as const satisfies Record<ArrowUse, string>;
const BRIEF = {
  pick: 'formulaBar.arrowsShort.pick',
  caret: 'formulaBar.arrowsShort.caret',
  commit: 'formulaBar.arrowsShort.commit',
} as const satisfies Record<ArrowUse, string>;

/** Why no repeated references change together: the complete words, and the two short lines. */
const NO_REPEATS = {
  choose: ['formulaBar.repeats.choose', 'formulaBar.repeats.chooseShort'],
  none: ['formulaBar.repeats.none', 'formulaBar.repeats.noneShort'],
  many: ['formulaBar.repeats.many', 'formulaBar.repeats.manyShort'],
} as const satisfies Record<NoRepeats, readonly [string, string]>;

/** Whether an event is on the cue. A press there keeps the caret, which the cue is about. */
export const onFormulaCue = (target: EventTarget | null): boolean =>
  isElementNode(target) && target.closest(`.${CUE_CLASS}`) !== null;

/** The reference that `draft` is at: the one of the last pick `live`, or the one at the caret. */
function referenceAt(
  references: readonly FormulaReference[],
  { text, start, end }: Draft,
  live: LiveReference | null
): string | null {
  const last = live && live.caret - (live.base.after ?? 0);
  const at = references.find((r) =>
    last === null ? r.start <= start && end <= r.end : r.end === last
  );
  return at ? text.slice(at.start, at.end) : null;
}

/** The cue beside `bar`, or undefined in a bar with none. The marks of the text can stand between. */
const cueBeside = (bar: HTMLTextAreaElement): Element | undefined =>
  [...(bar.parentElement?.children ?? [])].find((el) => el.classList.contains(CUE_CLASS));

/** The cue and the voice of the formula edits of one editor. */
export class FormulaCue {
  readonly #host: Pick<EditingHost, 'say' | 'unsay' | 't'>;
  readonly #narrowed: (bar: HTMLTextAreaElement) => void;
  /** The last words, the text of the edit that they are true for, and the use that they name. */
  #said: { readonly text: string; readonly words: string; readonly use?: ArrowUse } | null = null;
  /** The cell editor that has the description. */
  #described: HTMLTextAreaElement | null = null;

  /** `narrowed` hears of a field that got narrower beside its selected text. */
  constructor(
    host: Pick<EditingHost, 'say' | 'unsay' | 't'>,
    narrowed: (bar: HTMLTextAreaElement) => void
  ) {
    [this.#host, this.#narrowed] = [host, narrowed];
  }

  /**
   * Follow the edit: `shown` is its text, the field that shows a stored formula with no open edit, or
   * null. `uses` is null where the arrow keys have another use, such as in the list of names, and
   * where no field takes the keys. `repeats` is what shows of the repeated references.
   */
  show(
    bars: Iterable<HTMLTextAreaElement>,
    input: HTMLTextAreaElement | null,
    shown: string | HTMLTextAreaElement | null,
    uses: ArrowUses | null,
    repeats: RepeatsShown = null
  ): void {
    const said = this.#said;
    const stored = typeof shown === 'string' ? null : shown;
    const open = typeof shown === 'string' ? shown : (stored?.value ?? null);
    // With no open edit, no use is left when another text is selected.
    const other = said?.use && (uses ? said.use !== uses.now : stored !== null);
    if (said && (said.text !== open || other)) {
      this.#said = null;
      this.#host.unsay?.(said.words);
    }
    const formula = !!open?.startsWith('=');
    for (const bar of bars) {
      const cue = cueBeside(bar);
      if (!cue) continue;
      const roomy = cue.hasAttribute('data-open');
      const room =
        formula && (!stored || (bar === stored && (roomy || (!!uses && !bar.matches(':active')))));
      if (roomy !== room) cue.toggleAttribute('data-open', room);
      this.#fill(cue, room ? this.#words(uses, repeats) : null);
      // At a narrow width the count can take space from an open field. Check the
      // selection once, after the count appears. See formula-repeats-edit.test.ts.
      const count = room && repeats !== null;
      const added = count && !cue.hasAttribute('data-repeats');
      cue.toggleAttribute('data-repeats', count);
      if (added || (stored && room && !roomy)) this.#narrowed(bar);
    }
    const next = formula && !stored ? input : null;
    if (this.#described !== next) this.#described?.removeAttribute('aria-description');
    this.#described = next;
    // The same words for the whole edit: a description that changes can be read at each key.
    const { t } = this.#host;
    const hint = `${t('formulaBar.arrowsHint')} ${t('formulaBar.repeatsHint')}`;
    if (next && next.getAttribute('aria-description') !== hint)
      next.setAttribute('aria-description', hint);
  }

  /** The complete words of the cue, and the lines of its narrow form. */
  #words(uses: ArrowUses | null, repeats: RepeatsShown): readonly string[] | null {
    const { t } = this.#host;
    if (typeof repeats === 'string') {
      const [full, brief] = NO_REPEATS[repeats];
      return [t(full, { max: MAX_REPEATS }), t(brief)];
    }
    if (repeats !== null) {
      const back = uses && uses.now !== 'pick' && uses.afterF2 === 'pick';
      const then = back ? t(AFTER_F2.pick) : t('formulaBar.repeats.stop');
      const count = { count: repeats };
      const full = `${t('formulaBar.repeats.active', count)} ${then}`;
      return [full, t('formulaBar.repeats.activeShort', count), then];
    }
    if (!uses) return null;
    const { now, afterF2 } = uses;
    const next = now === afterF2 ? [] : [t(AFTER_F2[afterF2])];
    return [[t(NOW[now]), ...next].join(' '), t(BRIEF[now]), ...next];
  }

  #fill(cue: Element, words: readonly string[] | null): void {
    if (!words) {
      if (cue.firstChild) cue.replaceChildren();
      cue.removeAttribute('title');
      return;
    }
    const [text = '', ...brief] = words;
    if (cue.getAttribute('title') === text) return;
    const part = (name: 'full' | 'brief', lines: readonly string[]): HTMLElement => {
      const span = cue.ownerDocument.createElement('span');
      span.className = `${CUE_CLASS}-${name}`;
      for (const words of lines) {
        const line = cue.ownerDocument.createElement('span');
        line.textContent = words;
        span.append(line);
      }
      return span;
    };
    // The narrow form has one line for each part, so F2 shows in the same width.
    cue.replaceChildren(part('full', [text]), part('brief', brief));
    // The narrow form and a long translation can show less than the complete text.
    cue.setAttribute('title', text);
  }

  /** Say `words`, which are true while the edit holds `text`. The same words are said once. */
  tell(text: string, words: string, use?: ArrowUse): void {
    const said = this.#said;
    if (said?.text === text && said.words === words && !use) return;
    this.#said = { text, words, ...(use ? { use } : {}) };
    this.#host.say(words);
  }

  /** Say what the arrow keys do after F2. */
  switched(text: string, uses: ArrowUses | null): void {
    if (uses) this.tell(text, this.#host.t(NOW[uses.now]), uses.now);
  }

  /** Say how many repeated references change together, or why none do. */
  repeats(text: string, repeats: RepeatsShown): void {
    const { t } = this.#host;
    // Two keys can have the same words: each one is a new message.
    this.#said = null;
    if (typeof repeats === 'string')
      this.tell(text, t(NO_REPEATS[repeats][0], { max: MAX_REPEATS }));
    else if (repeats !== null) this.tell(text, t('formulaBar.repeats.started', { count: repeats }));
    else this.tell(text, t('formulaBar.repeats.stopped'));
  }

  /** Say `reference`, which a pick or F4 wrote, with the number of places when there are more. */
  wrote(text: string, reference: string, repeats: RepeatsShown): void {
    const many = typeof repeats === 'number' && { reference, count: repeats };
    this.tell(text, many ? this.#host.t('formulaBar.repeats.written', many) : reference);
  }

  /** Say a step of the undo or the redo, with the reference that the draft is at after it. */
  stepped(
    kind: HistoryKind,
    draft: Draft,
    live: LiveReference | null,
    references: readonly FormulaReference[]
  ): void {
    const { t } = this.#host;
    const selection = referenceAt(references, draft, live);
    const [plain, at] =
      kind === 'undo'
        ? (['grid.undone', 'grid.undoneAt'] as const)
        : (['grid.redone', 'grid.redoneAt'] as const);
    // Two steps can have the same words: each one is a new message.
    this.#said = null;
    this.tell(draft.text, selection === null ? t(plain) : t(at, { selection }));
  }
}
