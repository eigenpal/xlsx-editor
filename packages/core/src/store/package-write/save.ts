// Save a workbook: the save rules of design D2, then the package writer.
//
// The rules: `x:sst/@count` and `@uniqueCount` (`CT_Sst`, sml.xsd, both optional
// `xsd:unsignedInt`), and the `count` attribute of each collection of the styles part (such as
// `CT_CellXfs` and `CT_Fonts`), are written from the content that is saved. A file states them as
// hints, and an edit that appends a shared string or a cell format makes them stale. A part whose
// counts are already right is not touched, so its fingerprint does not change.
//
// The saved shared string table holds no text of the session that no cell names: text that was
// typed and then undone, overwritten or cleared (`withoutUnusedStrings`). The rule changes only
// the package to write. The live package keeps the items, because a redo names them by index.
// Items that the opened file holds stay, also when no cell names them.

import type { Element, XmlPart } from '../package/tree.ts';
import {
  canonicalPackageFingerprint,
  packageFingerprints,
  readXlsx,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import { writeXlsx, writeXlsxSteps } from './write.ts';
import { attr, child, textOf } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { appendedStrings, withoutUnusedStrings } from '../store/shared-strings.ts';
import { withAttr } from '../store/tree-edit.ts';
import { sharedStringOrder } from '../workbook/shared-string-order.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';

/** The element with `count` set to `value`, when it states another count. */
function counted(el: Element, name: string, value: number): Element {
  const raw = attr(el, name);
  return raw === undefined || Number(raw) === value ? el : withAttr(el, name, String(value));
}

function elementChildren(el: Element): number {
  let n = 0;
  for (const c of el.children) if (c.type === 'element' && c.local !== 'extLst') n += 1;
  return n;
}

function replaced(part: XmlPart, root: Element): PackagePart {
  return { kind: 'xml', partName: part.partName, xml: { ...part, root } };
}

const isMain = (el: Element, local: string): boolean => el.ns === NS.x && el.local === local;

/**
 * Marks in `used` each appended item that a string cell in `el` names. `used[0]` is item `first`.
 * `el` is a cell of `t="s"` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4; `string` is true), or other
 * content of `x:sheetData`, such as `mc:AlternateContent`, whose string cells count in every
 * branch. It reads each `x:v` (18.3.1.96) of a string cell, wrapped or not, so an item in doubt
 * is kept.
 */
function markUsed(el: Element, first: number, used: Uint8Array, string: boolean): void {
  for (const node of el.children) {
    if (node.type !== 'element') continue;
    if (string && isMain(node, 'v')) {
      const only = node.children.length === 1 ? node.children[0]! : undefined;
      // Not a number for text that is no index: both comparisons are then false.
      const index = Number.parseInt(only?.type === 'text' ? only.value : textOf(node), 10);
      if (index >= first && index < first + used.length) used[index - first] = 1;
    } else markUsed(node, first, used, isMain(node, 'c') ? attr(node, 't') === 's' : string);
  }
}

/** The package with the save rules applied. The same package object when nothing changes. */
export function applySaveRules(pkg: XlsxPackage): XlsxPackage {
  const index = workbookIndex(pkg);
  if (!index) return pkg;
  const updates: PackagePart[] = [];
  const sst = xmlPartOf(pkg, index.sharedStringsPart);
  // Only x:si contributes to CT_Sst/@uniqueCount (ECMA-376 Part 1, 18.4.8 and 18.4.9).
  // Preserve the item count when compatibility markup hides the effective order.
  if (sst && sst.root.kind === 'sst') {
    const appended = appendedStrings(sst);
    const used = appended && new Uint8Array(appended.count);
    let references = 0;
    // Every `t="s"` cell element counts, also one that the index leaves out for a problem.
    for (const sheet of index.sheets) {
      const part = xmlPartOf(pkg, sheet.partName);
      const sheetData =
        part && sheet.kind === 'worksheet' ? child(part.root, 'x:sheetData') : undefined;
      for (const row of sheetData?.children ?? []) {
        if (row.type !== 'element') continue;
        if (row.kind !== 'row') {
          if (used) markUsed(row, appended.first, used, false);
          continue;
        }
        for (const cell of row.children) {
          if (cell.type !== 'element') continue;
          const string = cell.kind === 'cell' && attr(cell, 't') === 's';
          if (string) references += 1;
          if (used && (string || cell.kind !== 'cell'))
            markUsed(cell, appended.first, used, string);
        }
      }
    }
    const table = used ? withoutUnusedStrings(sst, appended, used) : sst;
    const order = sharedStringOrder(table.root);
    let root = counted(table.root, 'count', references);
    if (order) root = counted(root, 'uniqueCount', order.count);
    if (root !== sst.root) updates.push(replaced(table, root));
  }
  const styles = xmlPartOf(pkg, index.stylesPart);
  if (styles && styles.root.kind === 'styleSheet') {
    let changed = false;
    const children = styles.root.children.map((node) => {
      if (node.type !== 'element') return node;
      const next = counted(node, 'count', elementChildren(node));
      if (next !== node) changed = true;
      return next;
    });
    if (changed) updates.push(replaced(styles, { ...styles.root, children }));
  }
  if (updates.length === 0) return pkg;
  const parts = new Map(pkg.parts);
  for (const part of updates) parts.set(part.partName, part);
  return { parts };
}

/** Save a workbook to `.xlsx` bytes, with the save rules applied. */
export function saveXlsx(pkg: XlsxPackage): Uint8Array<ArrayBuffer> {
  return writeXlsx(applySaveRules(pkg));
}

/** {@link saveXlsx}, yielding between units of work. The bytes are the same either way. */
export function saveXlsxSteps(pkg: XlsxPackage): Generator<void, Uint8Array<ArrayBuffer>> {
  return writeXlsxSteps(applySaveRules(pkg));
}

/**
 * The fidelity oracles. The canonical fingerprint is what a package holds after the
 * save rules; the semantic digest is the fingerprint of the package that a save reopens to.
 * Equal values prove that save loses nothing the model carries.
 */
export function workbookOracles(
  pkg: XlsxPackage,
  write: (pkg: XlsxPackage) => Uint8Array = saveXlsx
): { fingerprint: string; digest: string; changedParts: readonly string[] } {
  const ruled = applySaveRules(pkg);
  const reopened = readXlsx(write(pkg));
  if (!reopened.ok)
    throw new Error(`save produced an unreadable package: ${reopened.error.reason}`);
  const before = packageFingerprints(ruled);
  const after = packageFingerprints(reopened.pkg);
  const changedParts = [...new Set([...before.keys(), ...after.keys()])].filter(
    (name) => before.get(name) !== after.get(name)
  );
  return {
    fingerprint: canonicalPackageFingerprint(ruled),
    digest: canonicalPackageFingerprint(reopened.pkg),
    changedParts,
  };
}
