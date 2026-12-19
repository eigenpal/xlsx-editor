// The eager derivation of the row facts after a commit (change `workbook-action-performance`,
// task 2.2). A row delta holds the previous revision of a part weakly (`workbook/row-delta.ts`),
// so a reader that comes after the previous revision is released finds no delta and builds the
// whole fact again. The store derives each fact that has a cached base when it adopts a new
// package, while the delta still reaches that base. The work is in the changed rows. A fact
// that no reader cached is not built (`row-facts.ts#carryFact`).

import type { XlsxPackage } from '../package/package.ts';
import { carryFormulaFact } from './calc.ts';
import { carryArrayRanges } from './cells.ts';
import { carryClearCells } from './clear-range.ts';

/** Derives the row facts of each changed worksheet part of `pkg` that has a cached base. */
export function carryRowFacts(pkg: XlsxPackage, parts: readonly string[]): void {
  for (const name of parts) {
    const part = pkg.parts.get(name);
    if (part?.kind !== 'xml' || part.xml.root.kind !== 'worksheet') continue;
    carryFormulaFact(part.xml);
    carryArrayRanges(part.xml);
    carryClearCells(part.xml);
  }
}
