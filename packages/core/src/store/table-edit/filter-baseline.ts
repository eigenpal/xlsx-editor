// A filter changes x:row/@hidden (CT_Row, ECMA-376 Part 1, 18.3.1.73).
// The file cannot distinguish a manual hide from a filter. Mark only attributes
// that this store created for a filter. Edits of other cells keep the attribute
// object. A restored part restores its attribute, so undo and redo keep the
// reason, too. Opening a copy starts with no proof. A failed operation or a dry
// run can only mark fresh attributes that the store will never expose.
//
// x:sheetPr/@filterMode (CT_SheetPr, 18.3.1.82) also covers advanced filters, so
// a flag from the file can have another owner. Mark the flag that a filter op
// sets, with the attribute that it replaced. A clear restores that flag. For a flag
// from the file, record once whether a stored criterion explains it, before a
// filter op changes the criteria. A clear needs that fact (`filter-scope.ts`).
import type { Attr, Element } from '../package/tree.ts';

export interface OpenedFacts {
  readonly parts?: ReadonlySet<string>;
  readonly baseline?: FilterBaseline;
}

const flagOf = (el: Element, local: string) =>
  el.attrs.find((a) => a.ns === '' && a.local === local);

/** What a filter op replaced when it set x:sheetPr/@filterMode. */
export interface ModeBefore {
  /** The attribute of the file, such as an explicit false. */
  readonly flag?: Attr;
  /** Whether the op also created the x:sheetPr element. */
  readonly created: boolean;
}

/** One store owns the reasons. No row, revision or sheet is kept alive here. */
export class FilterBaseline {
  readonly #owner = new WeakMap<Attr, string>();
  readonly #mode = new WeakMap<Attr, ModeBefore>();
  readonly #explained = new WeakMap<Attr, boolean>();
  mark(row: Element, tablePart: string): Element {
    const flag = flagOf(row, 'hidden');
    if (flag) this.#owner.set(flag, tablePart);
    return row;
  }
  owner(row: Element): string | undefined {
    const flag = flagOf(row, 'hidden');
    return flag && this.#owner.get(flag);
  }
  markMode(props: Element, before: ModeBefore): Element {
    const flag = flagOf(props, 'filterMode');
    if (flag) this.#mode.set(flag, before);
    return props;
  }
  /** What the filter flag of `props` replaced, or undefined for a flag of the file. */
  mode(props: Element): ModeBefore | undefined {
    const flag = flagOf(props, 'filterMode');
    return flag && this.#mode.get(flag);
  }
  /**
   * Whether a criterion explains the filter flag that `props` has from the file. The first answer
   * for a flag stays: a later criterion of the session does not explain it.
   */
  explained(props: Element, criteria: boolean): boolean {
    const flag = flagOf(props, 'filterMode');
    if (!flag) return false;
    const known = this.#explained.get(flag) ?? criteria;
    this.#explained.set(flag, known);
    return known;
  }
}
