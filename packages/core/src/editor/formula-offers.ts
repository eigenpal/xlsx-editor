// Keep all offers in the field that owns the keystroke. A choice writes only to that
// draft. Only its commit changes x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40).
// See __tests__/formula-nearby.test.ts for the two Tab presses and a held key.

import type { CellEditing } from './cell-editing.ts';
import { OfferedChoices, showChoices } from './formula-choices.ts';
import { ClosingOffer, type ClosedDraft } from './formula-closing-offer.ts';
import { ColumnPattern } from './formula-column.ts';
import type { FormulaCue } from './formula-cue.ts';
import type { Draft } from './formula-draft-history.ts';
import type { FormulaMenu } from './formula-menu.ts';
import { NearbyInputs, type NearbyRange } from './formula-nearby.ts';
import type { SurfaceElements } from './grid-surface.ts';
import type { VisibleArea } from './host-frame.ts';

interface Actions {
  field(): HTMLTextAreaElement | null;
  read(field: HTMLTextAreaElement): Draft | null;
  enter(field: HTMLTextAreaElement, next: Draft): void;
  dragging(): boolean;
  surface(): { readonly els: Pick<SurfaceElements, 'scroller'> } | null;
  avoid(draft: Draft): (() => VisibleArea | null) | undefined;
}

export class FormulaOffers extends OfferedChoices {
  readonly closing: ClosingOffer;
  readonly #edits: CellEditing;
  readonly #actions: Actions;
  readonly #menu: FormulaMenu;
  readonly #nearby = new NearbyInputs();
  readonly #column = new ColumnPattern();

  constructor(edits: CellEditing, menu: FormulaMenu, cue: FormulaCue, actions: Actions) {
    super();
    this.#edits = edits;
    this.#menu = menu;
    this.#actions = actions;
    this.closing = new ClosingOffer(edits, menu, cue, (to) => this.accept(to));
  }

  reset(): void {
    this.#menu.clear();
    this.#nearby.clear();
    this.#column.clear();
    super.clear(this.#edits.editing);
  }

  /** The popup can stand at a second field while the user picks cells on another worksheet. */
  show(
    field: HTMLTextAreaElement | null,
    draft: Draft | null,
    at: HTMLTextAreaElement | null
  ): void {
    const actions = this.#actions;
    const surface = actions.surface();
    const dragging = actions.dragging();
    const rows = this.follow(draft, dragging, this.#edits);
    if (!field || !at || !draft || this.dismissed) return this.#menu.clear();
    if (!rows.length && !dragging && this.closing.show(field, at, surface)) return;
    const column = !rows.length && !dragging && this.#column.forDraft(this.#edits, draft);
    if (column) {
      const { t } = this.#edits.host;
      const total = typeof column !== 'string';
      const formula = total ? `=SUM(${column.ref})` : column;
      const action = total
        ? t('formulaBar.help.numbersAbove', { count: column.count })
        : t('formulaBar.help.column');
      this.#menu.offer(
        at,
        {
          tab: true,
          label: action,
          action,
          end: '=',
          added: formula.slice(1),
          range: total ? column : undefined,
          keys: t('formulaBar.help.insert'),
          hide: t('formulaBar.help.dismissColumn'),
          announced: t('formulaBar.help.columnOffer', { formula }),
          take: () => {
            if (actions.field() !== field || actions.dragging()) return;
            const now = actions.read(field);
            if (!now || this.#column.forDraft(this.#edits, now) !== column) return;
            this.accept({ text: formula, caret: formula.length });
          },
          dismiss: () => {
            this.#column.dismiss();
            this.#menu.clear();
          },
        },
        surface?.els.scroller,
        field
      );
      return;
    }
    const range = !rows.length && !dragging && this.#nearby.forDraft(this.#edits, draft);
    showChoices(this.#menu, field, draft, rows, this.#edits.host.t, {
      at,
      nearby: range ? { range, take: () => this.#insert(field, draft, range) } : undefined,
      accept: (index) => this.accept(this.rows[index]),
      scroller: surface?.els.scroller,
      clear: actions.avoid(draft),
    });
  }

  accept(to: ClosedDraft | undefined): void {
    const field = this.#actions.field();
    if (!to || !field || !this.#actions.read(field)) return;
    this.#actions.enter(field, { text: to.text, start: to.caret, end: to.caret });
  }

  #insert(field: HTMLTextAreaElement, before: Draft, range: NearbyRange): void {
    const actions = this.#actions;
    if (field !== actions.field() || actions.dragging()) return;
    const current = actions.read(field);
    if (
      !current ||
      current.text !== before.text ||
      this.#nearby.forDraft(this.#edits, current) !== range
    )
      return;
    const text = current.text.slice(0, current.start) + range.ref + ')';
    actions.enter(field, { text, start: text.length, end: text.length });
  }
}
