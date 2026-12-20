// The shared string table for the store ops (design D2): reuse an item with the same text, or
// append one; create the table, its relationship, and its content type when the workbook has
// none. Existing items are never removed or reordered.
//
// The table is `x:sst` (`CT_Sst`, sml.xsd; ECMA-376 Part 1, 18.4.9), a sequence of `x:si` items
// (`CT_Rst`, 18.4.8). An item holds one `x:t` (`ST_Xstring`, 18.4.12), or `x:r` runs (`CT_RElt`,
// 18.4.4), and optional phonetic runs (`x:rPh`, 18.4.6).

import type { Element, Node, XmlPart } from '../package/tree.ts';
import {
  CONTENT_TYPES_PART,
  equivalentPartName,
  relationshipsOf,
  relsPartName,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { CONTENT_TYPE, NS, REL } from '../package/namespaces.ts';
import { workbookIndex, type WorkbookIndex } from '../workbook/workbook-index.ts';
import {
  builtStringItemList,
  giveFilteredStringItemList,
  giveStringItemList,
  isStringItem,
} from '../workbook/shared-string-list.ts';
import { sharedStringOrder } from '../workbook/shared-string-order.ts';
import { encodeXstring } from '../workbook/xstring.ts';
import { IdSource, makeElement, plainAttr, smlElement, textNode, withChild } from './tree-edit.ts';
import { withPart } from './cells.ts';
import type { HistoryOp, OpRejection } from './ops.ts';
import { countWork } from '../work-probe.ts';
import { TextIndexRevision } from './shared-string-text-index.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

const SST_PART = '/xl/sharedStrings.xml';

/** The text of a plain `x:si` (one `x:t`, no runs), or undefined for a rich or phonetic item. */
export function plainText(si: Element): string | undefined {
  if (si.children.length !== 1) return undefined;
  const t = si.children[0]!;
  if (t.type !== 'element' || t.kind !== 'stringText') return undefined;
  let out = '';
  for (const n of t.children) {
    if (n.type !== 'text') return undefined;
    out += n.value;
  }
  return out;
}

/**
 * What an append needs to know about one revision of the table part: its text index
 * (`shared-string-text-index.ts`), the child position where new items go, and whether every
 * child of the root is an `x:si`. A record holds no part and no earlier record.
 */
interface TableRevision {
  readonly text: TextIndexRevision;
  /** The child position of new items, as `sharedStringOrder` proves it. */
  readonly insertAt: number;
  /** Every child of `x:sst` is an `x:si`, so the child list is the item list. */
  readonly itemsOnly: boolean;
}

const revisions = new WeakMap<XmlPart, TableRevision>();

/**
 * The record of a revision of the table. A part without one is read in full once. The order
 * of the items and the child position of new items come from `sharedStringOrder`
 * (`shared-string-order.ts`): new items go after the last `x:si` and before `x:extLst`
 * (`CT_Sst`, ECMA-376 Part 1, 18.4.9). Undefined when compatibility markup or an unknown child
 * hides the effective order: an append there could shift the index of an existing item.
 */
function tableRevision(part: XmlPart): TableRevision | undefined {
  const hit = revisions.get(part);
  if (hit) return hit;
  const kids = part.root.children;
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('sharedStringIndexBuilds');
    countWork('sharedStringIndexItems', kids.length);
  }
  const texts: (string | undefined)[] = [];
  const order = sharedStringOrder(part.root, (item) => {
    texts.push(plainText(item));
  });
  if (!order) return undefined;
  const rev: TableRevision = {
    text: TextIndexRevision.empty().append(texts),
    insertAt: order.insertAt,
    itemsOnly: order.count === kids.length,
  };
  revisions.set(part, rev);
  return rev;
}

/**
 * @internal The text index that the record of `part` holds, or undefined when the part has no
 * record yet. For the retention tests. Not on any entry.
 */
export function sharedStringTextIndexForTest(part: XmlPart): TextIndexRevision | undefined {
  return revisions.get(part)?.text;
}

/**
 * The index of a shared string with this text, appending one when none exists. A shared
 * string table that does not exist is created with its relationship and content type.
 * Existing items are never removed or reordered: saving never compacts the table (design D2).
 */
export function sharedStringIndex(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  text: string
): { pkg: XlsxPackage; index: number } | OpRejection {
  const r = sharedStringIndices(pkg, index, [text]);
  return 'code' in r ? r : { pkg: r.pkg, index: r.indices.get(text)! };
}

/**
 * The index of a shared string for each text, as {@link sharedStringIndex} gives it, with every
 * missing text appended in one new revision of the table, in the order of `texts`. A batch of
 * cell writes costs the table once, not once per new string.
 *
 * A text matches the first `x:si` that holds only one `x:t` with that text (`ST_Xstring`, ECMA-376
 * Part 1, 18.4.12). A rich item (`x:r`) or a phonetic item (`x:rPh`) never matches, and a
 * duplicate text keeps its first position. An append costs the new items and one copy of the
 * child list of `x:sst`, which the immutable tree needs: the revision before the edit stays as it
 * was, for undo and for a refused transaction. A table with a child that is not an `x:si` also
 * gets a new item list, filled in the same pass. The text index is not copied: the new revision
 * shares it, except for the path to each new text (`shared-string-text-index.ts`).
 */
export function sharedStringIndices(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  texts: readonly string[]
): { pkg: XlsxPackage; indices: ReadonlyMap<string, number> } | OpRejection {
  let next = pkg;
  let partName = index.sharedStringsPart;
  let part = xmlPartOf(pkg, partName);
  if (partName !== undefined && (!part || part.root.kind !== 'sst'))
    return {
      code: 'unsupported-package',
      detail: `${partName} is not a shared string table this change can read, so it cannot add a string`,
    };
  if (!part) {
    const created = createSharedStrings(pkg, index);
    if ('code' in created) return created;
    next = created.pkg;
    partName = created.partName;
    part = xmlPartOf(next, partName)!;
  }
  const rev = tableRevision(part);
  if (!rev)
    return {
      code: 'unsupported-package',
      detail: `${part.partName} has an ambiguous shared string order`,
    };
  const indices = new Map<string, number>();
  const ids = new IdSource(part);
  const added: Element[] = [];
  const addedTexts: string[] = [];
  // The texts that this call appends, by encoded text: two texts can encode to one.
  const pending = new Map<string, number>();
  let count = rev.text.count;
  for (const text of texts) {
    if (indices.has(text)) continue;
    const encoded = encodeXstring(text);
    const hit = rev.text.find(encoded) ?? pending.get(encoded);
    if (hit !== undefined) {
      indices.set(text, hit);
      continue;
    }
    const preserve = encoded !== encoded.trim();
    const t = smlElement(
      ids,
      't',
      'stringItem',
      preserve ? [{ ns: NS.xml, local: 'space', prefix: 'xml', value: 'preserve' }] : [],
      [textNode(ids, encoded)]
    );
    added.push(smlElement(ids, 'si', 'sst', [], [t]));
    addedTexts.push(encoded);
    pending.set(encoded, count);
    indices.set(text, count);
    count += 1;
  }
  if (added.length === 0) return { pkg: next, indices };
  // `x:extLst` is the last child of `x:sst`; new items go before it. The one copy of the child
  // list: each child is written once. When a child is not an `x:si`, the item list of the new
  // revision is a second array, filled in the same pass: no child is read twice.
  const kids = part.root.children;
  const at = rev.insertAt;
  const kidsOut: Node[] = [];
  const listOut: Element[] | undefined = rev.itemsOnly ? undefined : [];
  const take = (node: Node): void => {
    kidsOut.push(node);
    if (listOut && isStringItem(node)) listOut.push(node);
  };
  for (let k = 0; k < at; k += 1) take(kids[k]!);
  for (const item of added) take(item);
  for (let k = at; k < kids.length; k += 1) take(kids[k]!);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('sharedStringCopies');
    countWork('sharedStringItemsCopied', kidsOut.length);
  }
  const root: Element = { ...part.root, children: kidsOut };
  const newPart: XmlPart = { partName: part.partName, root, nextId: ids.next };
  revisions.set(newPart, {
    text: rev.text.append(addedTexts),
    insertAt: at + added.length,
    itemsOnly: rev.itemsOnly,
  });
  // The item list of the new revision: the child list when every child is an `x:si`, else the
  // filtered array of this pass.
  // The list of `part`, when a reader made it, is the start of the new list: a derived reader
  // that read only those items reads the same items (`itemListExtends`).
  const from = builtStringItemList(part);
  if (listOut) giveFilteredStringItemList(newPart, listOut, from);
  else giveStringItemList(newPart, kidsOut as Element[], from);
  return {
    pkg: withPart(next, { kind: 'xml', partName: newPart.partName, xml: newPart }),
    indices,
  };
}

/** Add an empty shared string table, its workbook relationship, and its content type. */
export function createSharedStrings(
  pkg: XlsxPackage,
  index: WorkbookIndex
): { pkg: XlsxPackage; partName: string } | OpRejection {
  const relsName = relsPartName(index.mainPart);
  const rels = xmlPartOf(pkg, relsName);
  const ct = xmlPartOf(pkg, CONTENT_TYPES_PART);
  if (!rels || !ct)
    return {
      code: 'unsupported-package',
      detail: 'a new shared string table needs the workbook relationships and the content types',
    };
  let partName = SST_PART;
  for (let n = 2; equivalentPartName(pkg, partName); n += 1) partName = `/xl/sharedStrings${n}.xml`;
  const sstIds = new IdSource({ partName, root: null as never, nextId: 1 });
  const root: Element = {
    ...smlElement(sstIds, 'sst', null),
    nsDecls: [{ prefix: '', uri: NS.x }],
  };
  let next = withPart(pkg, {
    kind: 'xml',
    partName,
    xml: { partName, root, nextId: sstIds.next },
  });
  // The workbook relationship.
  {
    const used = new Set(relationshipsOf(next, index.mainPart).map((r) => r.id));
    let id = 'rIdSst';
    for (let n = 2; used.has(id); n += 1) id = `rIdSst${n}`;
    const ids = new IdSource(rels);
    const target = relativeTarget(index.mainPart, partName);
    const rel = makeElement(ids, NS.rel, 'Relationship', null, [
      plainAttr('Id', id),
      plainAttr('Type', REL.sharedStrings),
      plainAttr('Target', target),
    ]);
    const relsRoot = withChild(rels.root, rels.root.children.length, rel, true);
    next = withPart(next, {
      kind: 'xml',
      partName: relsName,
      xml: { partName: relsName, root: relsRoot, nextId: ids.next },
    });
  }
  // The content type override.
  {
    const ids = new IdSource(ct);
    const override = makeElement(ids, NS.ct, 'Override', null, [
      plainAttr('PartName', partName),
      plainAttr('ContentType', CONTENT_TYPE.sharedStrings),
    ]);
    const ctRoot = withChild(ct.root, ct.root.children.length, override, true);
    next = withPart(next, {
      kind: 'xml',
      partName: CONTENT_TYPES_PART,
      xml: { partName: CONTENT_TYPES_PART, root: ctRoot, nextId: ids.next },
    });
  }
  return { pkg: next, partName };
}

/**
 * The op that undoes the creation of a shared string table: it removes the table and puts back
 * the workbook relationships and the content types as they were, as the undo of a format edit
 * removes a styles part that it created. Null when `before` already had a table, or when no
 * table was created.
 */
export function sharedStringsUndo(
  before: XlsxPackage,
  index: WorkbookIndex,
  after: XlsxPackage
): HistoryOp | null {
  if (index.sharedStringsPart !== undefined || after === before) return null;
  const created = workbookIndex(after)?.sharedStringsPart;
  if (created === undefined) return null;
  const rels = relsPartName(index.mainPart);
  return {
    op: 'restoreParts',
    parts: [
      { partName: created, part: null },
      { partName: rels, part: before.parts.get(rels) ?? null },
      { partName: CONTENT_TYPES_PART, part: before.parts.get(CONTENT_TYPES_PART) ?? null },
    ],
  };
}

/** The relationship target of `to` from a part in the same folder tree as `from`. */
export function relativeTarget(from: string, to: string): string {
  const fromDir = from.slice(0, from.lastIndexOf('/') + 1);
  return to.startsWith(fromDir) ? to.slice(fromDir.length) : to;
}
