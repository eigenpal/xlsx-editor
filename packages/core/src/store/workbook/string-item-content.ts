// ECMA-376 Part 1, x:si and x:is (CT_Rst, 18.4.8 and 18.3.1.53), x:r (CT_RElt,
// 18.4.4) and x:t (ST_Xstring, 18.4.12). An ignored wrapper can supply text
// through mc:ProcessContent (Part 3, 7.3 and 9.2).
import { NS } from '../package/namespaces.ts';
import type { Element } from '../package/tree.ts';

/** The string items that were checked by {@link stringItemHidesText}. */
const checkedItems = new WeakMap<Element, boolean>();

/** Whether an `x:t` holds an element, whose text the reader would join with its own. */
const textHoldsElement = (t: Element): boolean => t.children.some((k) => k.type === 'element');

/**
 * Whether a string item (`x:si` or `x:is`) holds text in a form that a plain run reader does not
 * read: an element in another namespace (`mc:AlternateContent` included) as a child of the item
 * or of one of its runs, or an element inside an `x:t`. Such an item reads as `""` or as part of
 * its text. One pass over the children of the item and of each run, with no deeper walk. Read
 * once per item.
 */
export function stringItemHidesText(item: Element | undefined): boolean {
  if (!item) return false;
  const known = checkedItems.get(item);
  if (known !== undefined) return known;
  const foreign = (k: Element): boolean =>
    k.ns !== NS.x || (k.local === 't' && textHoldsElement(k));
  let hides = false;
  for (const node of item.children) {
    if (node.type !== 'element') continue;
    if (foreign(node)) hides = true;
    else if (node.local === 'r')
      hides = node.children.some((k) => k.type === 'element' && foreign(k));
    if (hides) break;
  }
  checkedItems.set(item, hides);
  return hides;
}
