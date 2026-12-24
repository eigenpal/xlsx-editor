// The offer to add missing parentheses or quotes after a refused commit (`formula-closing.ts`), as a
// card in the popup of the formula. It never closes, stores, or evaluates a formula by itself: only
// Ctrl+Enter, Cmd+Enter, or a press takes it, and then the edit stays open for the next Enter.
//
// - A refusal has one offer. It goes when the text changes, and Escape or a press hides it. The next
//   refused Enter shows it again.
// - The offer is computed again when the user takes it, and must give the text that the card shows.
// - The keys act only while the card is in view. A held key never takes the offer, and the repeats
//   of a key that did something here do nothing more: they cannot commit or cancel the edit.
//
// ECMA-376 does not say how an editor offers a correction. The tests in
// `__tests__/formula-closing-offer.test.ts` hold these rules.

import type { CellEditing } from './cell-editing.ts';
import type { EditRefusal } from './cell-input.ts';
import { isApplePlatform, menuKeyWords, menuShortcutText } from './chrome-menus.ts';
import { composesKey } from './field-keys.ts';
import { closingFix, type ClosingFix } from './formula-closing.ts';
import type { FormulaCue } from './formula-cue.ts';
import { take } from './formula-field.ts';
import type { FormulaMenu } from './formula-menu.ts';
import { MODIFIERS } from './grid-exit.ts';
import type { SurfaceElements } from './grid-surface.ts';
import { hostWindowOf } from './host-realm.ts';

/** The mounted grid, which the card stays in. */
type Surface = { readonly els: Pick<SurfaceElements, 'scroller'> };

/** The most characters of the formula that the card shows before the new ones. */
const SHOWN_END = 24;

/** The end of the draft `text`, with a mark at a cut. */
function shownEnd(text: string): string {
  if (text.length <= SHOWN_END) return text;
  let from = text.length - SHOWN_END;
  // Never half of a surrogate pair.
  if (/[\uDC00-\uDFFF]/.test(text[from]!)) from += 1;
  return `…${text.slice(from)}`;
}

/** The text of a taken offer, and the place of its caret. */
export interface ClosedDraft {
  readonly text: string;
  readonly caret: number;
}

/** The offer of one editor. */
export class ClosingOffer {
  readonly #edits: CellEditing;
  readonly #menu: FormulaMenu;
  readonly #cue: FormulaCue;
  /** Write the draft of a taken offer as one undo step, and keep the edit open. */
  readonly #write: (to: ClosedDraft) => void;
  /** The last answer, which holds for its refusal and draft. */
  #last: {
    readonly refusal: EditRefusal;
    readonly draft: string;
    readonly fix: ClosingFix | null;
  } | null = null;
  /** The refusal whose offer the user hid. */
  #hidden: EditRefusal | null = null;
  /** The key that took or hid an offer, until another press of a key. */
  #spent: string | null = null;

  constructor(
    edits: CellEditing,
    menu: FormulaMenu,
    cue: FormulaCue,
    write: (to: ClosedDraft) => void
  ) {
    [this.#edits, this.#menu, this.#cue, this.#write] = [edits, menu, cue, write];
  }

  /**
   * Take the keys of the offer in `field`, before the cell editor and the formula bar do. Returns
   * the removal, which also runs `off`.
   */
  listen(field: HTMLTextAreaElement, off: () => void): () => void {
    const onKey = (e: KeyboardEvent): void => {
      if (!composesKey(e, this.#edits.composing) && this.#key(e)) take(e);
    };
    field.addEventListener('keydown', onKey, { capture: true });
    return () => {
      field.removeEventListener('keydown', onKey, { capture: true });
      off();
    };
  }

  #fix(): ClosingFix | null {
    const { refusal, draft } = this.#edits;
    if (!refusal || draft === null || refusal === this.#hidden) return null;
    if (this.#last?.refusal !== refusal || this.#last.draft !== draft)
      this.#last = { refusal, draft, fix: closingFix(this.#edits) };
    return this.#last.fix;
  }

  /**
   * Show the offer for the draft of `field`, which has the keyboard, at the field `at`. False when
   * there is none.
   */
  show(field: HTMLTextAreaElement, at: HTMLTextAreaElement, surface: Surface | null): boolean {
    const fix = this.#fix();
    const { draft, host } = this.#edits;
    if (!fix || draft === null || field.value !== draft) return false;
    const { t } = host;
    const action =
      'condition' in fix
        ? t('formulaBar.closing.quote')
        : t('formulaBar.closing.add', { count: fix.count });
    const apple = isApplePlatform(hostWindowOf(field).navigator);
    const keys = menuShortcutText('Mod+Enter', apple, menuKeyWords(t));
    this.#menu.offer(
      at,
      {
        label: t('formulaBar.closing.label'),
        action,
        end: shownEnd('condition' in fix ? draft.slice(0, fix.offset) : draft),
        added: 'condition' in fix ? fix.condition : fix.draft.slice(draft.length),
        keys,
        hide: t('formulaBar.closing.hide'),
        announced: t('formulaBar.closing.offered', { action, keys }),
        take: () => this.#take(fix),
        dismiss: () => this.#dismiss(),
      },
      surface?.els.scroller,
      field
    );
    return true;
  }

  /** Take a key of the field with the keyboard. True when the offer used it. */
  #key(e: KeyboardEvent): boolean {
    if (MODIFIERS.has(e.key)) return false;
    if (e.repeat && e.key === this.#spent) return true;
    this.#spent = null;
    if (!this.#menu.offering) return false;
    const mod = e.ctrlKey || e.metaKey;
    const plain = !e.altKey && !e.shiftKey;
    if (e.key === 'Escape' && plain && !mod) {
      // A held Escape of an earlier list or drag does not hide what it did not see.
      if (!e.repeat) {
        this.#spent = e.key;
        this.#dismiss();
      }
      return true;
    }
    if (e.key !== 'Enter' || !plain || !mod) return false;
    const fix = this.#fix();
    if (!e.repeat && fix) {
      this.#spent = e.key;
      this.#take(fix);
    }
    return true;
  }

  /** Write `shown`, when the open draft still gives exactly that text. */
  #take(shown: ClosingFix): void {
    const now = this.#edits.composing ? null : closingFix(this.#edits);
    if (now?.draft !== shown.draft) return;
    const caret = 'condition' in shown ? shown.offset + shown.condition.length : shown.draft.length;
    this.#write({ text: shown.draft, caret });
    if (this.#edits.draft === shown.draft)
      this.#cue.tell(shown.draft, this.#edits.host.t('formulaBar.closing.added'));
  }

  /** Hide the offer. The field of a refused draft has no other popup (`showChoices`). */
  #dismiss(): void {
    this.#hidden = this.#edits.refusal;
    this.#menu.clear();
  }
}
