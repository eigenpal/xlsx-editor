/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worksheets whose part holds a formula that the snapshot source does not give (server task
// 2.4; design section 5). One conservative check for pending work, completion, the worksheet
// flags of a save and the sheets that a save names.
//
// A formula is an `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) of a cell (`x:c`,
// `CT_Cell`, 18.3.1.4) in a row (`x:row`, 18.3.1.73) of `x:sheetData` (18.3.1.80). The source
// reads the cells of the sheet index of the snapshot (`sheetIndexOf`), and only those: it gives
// the first direct `x:f` of each indexed cell. Otherwise it reads the first available
// `mc:AlternateContent` branch (`wrappedFormula` of core, Part 3, 7.5). Other formula
// elements still block a claim of completeness. These include
// - one in a cell or a row that the index skips, such as a row whose `r` the index does not
//   read (`CT_Row/@r` is an `xsd:unsignedInt`, which admits leading zeros; the index reads
//   seven digits at most);
// - one in a part with no single `x:sheetData` in place, which has no index;
// - one inside an element of an ignorable namespace that `mc:ProcessContent` names (Part 3, 7.2,
//   7.3, 9.2 to 9.4), which a reader that unwraps it calculates.
// Such a worksheet is never complete, a session with an edit keeps pending work, and a save of
// kept caches flags it.
//
// The walk visits each element of the part once and is kept per part root, so a part is walked
// at most once while it does not change. It reads only elements that the bounded parse made.
import {
  NS,
  wrappedFormula,
  xmlPartOf,
  type Element,
  type SheetIndex,
} from '@xlsx-editor.dev/core/store';
import type { SheetId } from '../formula-engine/source';
import { sheetIndexOf, snapshotState, type WorkbookSnapshot } from '../workbook-source/snapshot';

import { finishScan } from '../workbook-source/steps';

const walked = new WeakMap<Element, boolean>();

const isSml = (n: Element['children'][number], local: string): n is Element =>
  n.type === 'element' && n.ns === NS.x && n.local === local;

/**
 * Whether the worksheet root `root` holds an `x:f` that the source does not give: one that is not
 * of a cell of `index`, the sheet index of the part (undefined: the part has none). An index of
 * another root gives nothing.
 */
export function holdsUnseenFormula(root: Element, index: SheetIndex | undefined): boolean {
  return finishScan(unseenSteps(root, index));
}

function* unseenSteps(root: Element, index: SheetIndex | undefined): Generator<void, boolean> {
  const known = walked.get(root);
  if (known !== undefined) return known;
  const seen = new Set<Element>();
  if (index && index.root === root)
    for (const { el } of index.cells.values()) {
      yield;
      let source: Element | undefined;
      for (const f of el.children) {
        yield;
        if (isSml(f, 'f')) {
          source = f;
          break;
        }
      }
      source ??= wrappedFormula(el);
      if (source) seen.add(source);
    }
  let unseen = false;
  const stack: Element[] = [root];
  while (stack.length > 0 && !unseen) {
    for (const n of stack.pop()!.children) {
      yield;
      if (n.type !== 'element') continue;
      if (isSml(n, 'f') && !seen.has(n)) {
        unseen = true;
        break;
      }
      if (n.children.length > 0) stack.push(n);
    }
  }
  walked.set(root, unseen);
  return unseen;
}

/**
 * The modeled worksheets of `snapshot` whose part holds a formula that the source does not give,
 * by the sheet index that the source reads. A worksheet whose part cannot be read counts too.
 */
export function unseenFormulaSheets(snapshot: WorkbookSnapshot): ReadonlySet<SheetId> {
  return finishScan(unseenSheetSteps(snapshot));
}

/** Only a finished walk can be cached. A cancelled walk proves nothing. */
export function* unseenSheetSteps(
  snapshot: WorkbookSnapshot
): Generator<void, ReadonlySet<SheetId>> {
  const out = new Set<SheetId>();
  const state = snapshotState(snapshot);
  for (const s of snapshot.sheets) {
    yield;
    if (!s.worksheet) continue;
    const partName = state?.book.sheets[s.ordinal]?.partName;
    const root = state && partName ? xmlPartOf(state.pkg, partName)?.root : undefined;
    if (!root || (yield* unseenSteps(root, sheetIndexOf(state!, s.ordinal)))) out.add(s.id);
  }
  return out;
}
