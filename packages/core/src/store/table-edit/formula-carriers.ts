// The elements that carry formula text or a name under a part root, also inside Markup
// Compatibility content (change `workbook-table-editing`, task 2.1). `mc:AlternateContent`
// (ECMA-376 Part 3, 7.5) can wrap a defined name, a conditional formatting rule, a data
// validation or a hyperlink in `mc:Choice` (7.6) and `mc:Fallback` (7.7), and an element of an
// ignorable namespace with `mc:ProcessContent` (7.3) can hold one. A consumer can read any
// branch, so a check that a formula names a table reads every branch, and a name check reads
// every name. Each carrier found is checked as a plain one is: a wrapper that holds no
// reference to the table refuses nothing.
//
// The walk reads each element under the root once, with an explicit stack, inside the limits of
// the XML reader. `skip` leaves out a child of the root that another reader covers (the cells).

import type { Element } from '../package/tree.ts';
import { countValidationWork } from './validate-work.ts';

declare const __XLSX_SHIPPING__: true | undefined; // `true` in the package build

/** One carrier, with the nearest element at or above it that names where it is. */
export interface Carrier {
  readonly el: Element;
  /** The nearest container at or above the carrier: `conditionalFormatting`, and so on. */
  readonly container: Element | undefined;
}

/**
 * Each element under `root` that `accept` takes, in document order, with its container: the
 * nearest element at or above it whose local name is in `containers`, or the outermost one whose
 * local name is in `sticky`. Each element read counts as `referenceElements` when `counted`.
 */
export function carriers(
  root: Element | undefined,
  accept: (el: Element) => boolean,
  containers: ReadonlySet<string> = new Set(),
  skip: (el: Element) => boolean = () => false,
  sticky: ReadonlySet<string> = new Set(),
  counted = true
): Carrier[] {
  const out: Carrier[] = [];
  if (!root) return out;
  const stack: [Element, Element | undefined][] = [];
  for (let i = root.children.length - 1; i >= 0; i -= 1) {
    const n = root.children[i]!;
    if (n.type === 'element' && !skip(n)) stack.push([n, undefined]);
  }
  while (stack.length > 0) {
    const [el, above] = stack.pop()!;
    if (typeof __XLSX_SHIPPING__ === 'undefined' && counted)
      countValidationWork('referenceElements');
    // A sticky container (an extension list) stays the container of everything inside it.
    const container =
      above && sticky.has(above.local) ? above : containers.has(el.local) ? el : above;
    if (accept(el)) out.push({ el, container });
    for (let i = el.children.length - 1; i >= 0; i -= 1) {
      const n = el.children[i]!;
      if (n.type === 'element') stack.push([n, container]);
    }
  }
  return out;
}
