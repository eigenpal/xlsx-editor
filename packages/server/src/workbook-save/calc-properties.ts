/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation properties that a save copy can update without doubt (server task 2.4; design
// section 5). The cache write of core updates the one direct `x:calcPr` of the workbook
// (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2) and the one direct `x:sheetCalcPr` of a worksheet
// (`CT_SheetCalcPr`, 18.3.1.79), or adds one when the part has none. The Transitional schema
// allows at most one of each (`CT_Workbook`, `CT_Worksheet`).
//
// A property inside markup compatibility content, or inside an element of another namespace that
// a reader can unwrap (Part 3, 7.2, 7.3, 7.5 and 9.2 to 9.4), is one that the write cannot see. An
// update would leave it as it is, and an added property would make two after unwrapping. So a
// part whose property is not one direct child, or that has more than one, is ambiguous: the save
// does not ask core to update it. The search is `markupCandidates` of the snapshot reader, which
// finds the same properties that the reader honors.
//
// A part with no property gets a new one from the write of core, in the place that core gives it:
// in `CT_Workbook`, after the last child that is, or holds below elements of other namespaces,
// one of `x:fileVersion` to `x:definedNames`; in `CT_Worksheet`, right after `x:sheetData`
// (sml.xsd sequences; core `withFullCalcOnLoadPart` and `withSheetFlag`). Core refuses a write
// that leaves a new property out of its sequence for a reader that unwraps (Part 3, 7.3 and 9.2):
// an earlier element after it, or a later one before it, in a child or held below one
// (`propertyOutOfOrder` of the part checks). The test here is the same, so that a worksheet keeps
// its flag and its cells and a workbook is refused before the write, never after. A direct
// property is updated in place: the write does not move it, and core does not refuse it.
import { NS, type Element } from '@xlsx-editor.dev/core/store';
import { markupCandidates } from '../workbook-source/snapshot';

/** The children of the root that come before the property in its schema sequence (sml.xsd). */
const BEFORE: Readonly<Record<'calcPr' | 'sheetCalcPr', ReadonlySet<string>>> = {
  calcPr: new Set([
    'fileVersion',
    'fileSharing',
    'workbookPr',
    'workbookProtection',
    'bookViews',
    'sheets',
    'functionGroups',
    'externalReferences',
    'definedNames',
  ]),
  sheetCalcPr: new Set([
    'sheetPr',
    'dimension',
    'sheetViews',
    'sheetFormatPr',
    'cols',
    'sheetData',
  ]),
};

/**
 * What a child of a part root is, or holds below elements of other namespaces: an element of
 * `before`, and another SpreadsheetML element than `local`. The classification of core.
 */
function classify(
  el: Element,
  before: ReadonlySet<string>,
  local: string
): { before: boolean; after: boolean } {
  const out = { before: false, after: false };
  const note = (n: Element) => {
    if (before.has(n.local)) out.before = true;
    else if (n.local !== local) out.after = true;
  };
  if (el.ns === NS.x) {
    note(el);
    return out;
  }
  const stack: Element[] = [el];
  while (stack.length > 0)
    for (const n of stack.pop()!.children) {
      if (n.type !== 'element') continue;
      if (n.ns === NS.x) note(n);
      else stack.push(n);
    }
  return out;
}

/** Whether a new `local` property, in the place that core gives it, is out of its sequence. */
function newPlaceAmbiguous(root: Element, local: 'calcPr' | 'sheetCalcPr'): boolean {
  const before = BEFORE[local];
  const kinds = root.children.map((n) =>
    n.type === 'element' ? classify(n, before, local) : { before: false, after: false }
  );
  let at = 0;
  if (local === 'calcPr') kinds.forEach((k, i) => k.before && (at = i + 1));
  else {
    const data = root.children.findIndex(
      (n) => n.type === 'element' && n.ns === NS.x && n.local === 'sheetData'
    );
    // No direct x:sheetData: core refuses the worksheet, so its flag has no place.
    if (data < 0) return true;
    at = data + 1;
  }
  return kinds.some((k, i) => (i < at ? k.after : k.before));
}

/**
 * Whether the `local` property of `root` is not one direct child, or there is more than one, or,
 * with none, a new one would be out of its sequence for a reader that unwraps.
 */
export function calcPropertyAmbiguous(
  root: Element | undefined,
  local: 'calcPr' | 'sheetCalcPr'
): boolean {
  if (!root) return true;
  const found = markupCandidates(root, local);
  if (found.length === 0) return newPlaceAmbiguous(root, local);
  return found.length > 1 || !root.children.includes(found[0]!);
}
