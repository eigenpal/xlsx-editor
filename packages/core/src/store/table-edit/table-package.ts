// The package writes of the table ops: add a table part to a worksheet, remove it, and give back
// the changed parts as one op result with a `restoreParts` inverse (change
// `workbook-table-editing`, task 2.1).
//
// A table part (ECMA-376 Part 1, 12.3.21) is the target of a relationship of its worksheet of
// the type of Part 4, 10.2.21, and the worksheet names that relationship in `x:tablePart/@r:id`
// (`CT_TablePart`, 18.3.1.94) inside `x:tableParts` (`CT_TableParts`, 18.3.1.95), whose `@count`
// is the number of its children. The part has a content type override of 12.3.21.
// `x:tableParts` comes after every child of `x:worksheet` except `x:extLst` (`CT_Worksheet`,
// 18.3.1.99). A relationship id is an `xsd:ID`, unique in its relationship part (Part 2,
// 6.5.3.4).

import { XML_HARD_MAX_BYTES, asciiFold, normalizePartName } from '@eigenpal/ooxml-core';
import {
  CONTENT_TYPES_PART,
  decodeXml,
  equivalentPartName,
  partOf,
  relationshipsOf,
  relsPartName,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import { NS } from '../package/namespaces.ts';
import { attr, child, children } from '../package/query.ts';
import { parseXmlPart, type Element, type NodeKind, type XmlPart } from '../package/tree.ts';
import { editedItems, itemCount, newTablePartsAt, tablePartsAmbiguity } from './list-children.ts';
import type { OpRejection, OpResult } from '../store/ops.ts';
import type { PartRestore } from '../structure/structure.ts';
import { IdSource, makeElement, plainAttr, smlElement, withAttr } from '../store/tree-edit.ts';
import { TABLE_CONTENT_TYPE, TABLE_REL } from '../workbook/table-types.ts';
import { countTableEdit } from './table-edit-work.ts';
import { collapseId, sheetTables } from '../workbook/table-index.ts';

/** The parts that an op changes: a new part object, or `null` for a removed part. */
export type PartChanges = Map<string, PackagePart | null>;

export const xmlPart = (part: XmlPart): PackagePart => ({
  kind: 'xml',
  partName: part.partName,
  xml: part,
});

const blocked = (subject: string, detail: string): OpRejection => ({
  code: 'table-unverified',
  subject,
  detail,
});

/** The package after `changes`, with a `restoreParts` inverse, or unchanged when none differ. */
export function partsResult(pkg: XlsxPackage, changes: PartChanges, value: boolean): OpResult {
  const parts = new Map(pkg.parts);
  const restore: PartRestore[] = [];
  for (const [name, part] of changes) {
    const old = pkg.parts.get(name) ?? null;
    if (old === part) continue;
    restore.push({ partName: name, part: old });
    if (part) parts.set(name, part);
    else parts.delete(name);
  }
  if (restore.length === 0) return { ok: true, pkg, inverse: [], value: false, formula: false };
  const next: XlsxPackage = { parts };
  return {
    ok: true,
    pkg: next,
    inverse: [{ op: 'restoreParts', parts: restore }],
    value,
    formula: false,
  };
}

/** `second` applied after `first`: one result whose inverse undoes `second` first. */
export function chain(first: OpResult, second: OpResult): OpResult {
  if (!first.ok) return first;
  if (!second.ok) return second;
  return {
    ok: true,
    pkg: second.pkg,
    inverse: [...second.inverse, ...first.inverse],
    value: first.value || second.value,
    formula: first.formula || second.formula,
  };
}

declare const __XLSX_SHIPPING__: true | undefined;

/** The XML tree of a table part, read from its bytes when the reader kept it as bytes. */
export function tableTree(pkg: XlsxPackage, partName: string): XmlPart | OpRejection {
  const part = partOf(pkg, partName);
  if (part?.kind === 'xml') return part.xml;
  if (!part) return blocked(partName, 'the table part is missing');
  const read = parseXmlPart(part.partName, decodeXml(part.bytes), { maxBytes: XML_HARD_MAX_BYTES });
  if (!read.ok || read.part.root.ns !== NS.x || read.part.root.local !== 'table')
    return blocked(partName, 'the table part cannot be read as a table');
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('tablePartParses');
  return read.part;
}

/**
 * The worksheet part with one `x:tablePart` added (made by `makeRef` for the kind of its parent)
 * or `remove`d. Every other child of `x:tableParts` stays in place, and `@count` is the number of
 * `x:tablePart` children. `CT_TableParts` (18.3.1.95) permits zero `x:tablePart` children, so a
 * list that is left with none stays, with `@count` 0, when it holds anything else: another child,
 * an attribute other than `@count` (such as `mc:Ignorable` and an attribute of an ignorable
 * namespace, ECMA-376 Part 3, 7.2), or a namespace declaration. Only a list that holds nothing
 * else, apart from text, is removed. A new list goes before `x:extLst`.
 */
function withTableParts(
  sheet: XmlPart,
  ids: IdSource,
  change:
    | { readonly makeRef: (parentKind: NodeKind) => Element; readonly insertAt: number }
    | { readonly remove: Element }
): XmlPart {
  const root = sheet.root;
  const old = child(root, 'x:tableParts');
  const kids = root.children.slice();
  if (!old) {
    if (!('makeRef' in change)) return sheet;
    const list = smlElement(ids, 'tableParts', root.kind);
    const el: Element = { ...withAttr(list, 'count', '1'), children: [change.makeRef(list.kind)] };
    kids.splice(change.insertAt, 0, el);
  } else {
    const next =
      'makeRef' in change
        ? editedItems(old, 'tablePart', new Set(), [change.makeRef(old.kind)])
        : editedItems(old, 'tablePart', new Set([change.remove]), []);
    const count = itemCount(next, 'tablePart');
    const at = kids.indexOf(old);
    const bare =
      count === 0 &&
      !next.some((n) => n.type === 'element') &&
      old.nsDecls.length === 0 &&
      old.attrs.every((a) => a.ns === '' && a.local === 'count');
    if (bare) kids.splice(at, 1);
    else kids[at] = { ...withAttr(old, 'count', String(count)), children: next };
  }
  return { ...sheet, root: { ...root, children: kids }, nextId: ids.next };
}

/**
 * The relative reference from the part `from` to the part `to` (both part names, which start with
 * `/`): `..` for each folder of `from` that `to` does not share, then the rest of `to`. Part names
 * compare without ASCII case (Part 2, 6.2.2.3 and 6.3).
 */
export function relativeTarget(from: string, to: string): string {
  const source = from.split('/').slice(1, -1);
  const dest = to.split('/').slice(1);
  let shared = 0;
  while (
    shared < source.length &&
    shared < dest.length - 1 &&
    asciiFold(source[shared]!) === asciiFold(dest[shared]!)
  )
    shared += 1;
  const steps: string[] = [];
  for (let i = shared; i < source.length; i += 1) steps.push('..');
  for (let i = shared; i < dest.length; i += 1) steps.push(dest[i]!);
  return steps.join('/');
}

/** The keys of the part names that an override or a relationship of the package names. */
function namedParts(types: XmlPart, rels: readonly { target?: string }[]): Set<string> {
  const out = new Set<string>();
  for (const n of children(types.root, { ns: NS.ct, local: 'Override' })) {
    const norm = normalizePartName(attr(n, 'PartName') ?? '');
    if (norm.ok) out.add(asciiFold(norm.partName));
  }
  for (const r of rels) if (r.target) out.add(asciiFold(r.target));
  return out;
}

/**
 * Whether the content type part gives `.rels` parts their content type: a `Default` element
 * (`CT_Default`, Part 2, 7.2.3.2.4) for the extension `rels`.
 */
function hasRelsDefault(types: XmlPart): boolean {
  return children(types.root, { ns: NS.ct, local: 'Default' }).some(
    (d) => asciiFold(attr(d, 'Extension') ?? '') === 'rels'
  );
}

/**
 * The parts that add a new table part, built by `tableXml` from its part name, to the worksheet
 * `sheetPart`: the table part, its content type override, the worksheet relationship (in a new
 * relationship part when the sheet has none), and the `x:tablePart` that names it.
 */
export function addTablePart(
  pkg: XlsxPackage,
  sheetPart: string,
  tableXml: (partName: string) => string
): PartChanges | OpRejection {
  const sheet = xmlPartOf(pkg, sheetPart);
  const types = xmlPartOf(pkg, CONTENT_TYPES_PART);
  if (!sheet || !types)
    return blocked(sheetPart, 'the worksheet or the content type part is missing');
  const ambiguous = tablePartsAmbiguity(sheet.root);
  if (ambiguous) return blocked(sheetPart, ambiguous);
  const insertAt = child(sheet.root, 'x:tableParts') ? 0 : newTablePartsAt(sheet.root);
  if (insertAt === undefined)
    return blocked(sheetPart, 'the worksheet has no clear position for tableParts');
  const relsName = equivalentPartName(pkg, relsPartName(sheetPart)) ?? relsPartName(sheetPart);
  const relsOld = partOf(pkg, relsName);
  if (relsOld && relsOld.kind !== 'xml')
    return blocked(relsName, 'the relationship part of the worksheet cannot be read');
  if (!relsOld && !hasRelsDefault(types))
    return blocked(CONTENT_TYPES_PART, 'the package gives no content type to relationship parts');
  let relsPart: XmlPart;
  if (relsOld?.kind === 'xml') relsPart = relsOld.xml;
  else {
    const made = parseXmlPart(relsName, `<Relationships xmlns="${NS.rel}"/>`);
    if (!made.ok) return blocked(relsName, 'the relationship part cannot be built');
    relsPart = made.part;
  }

  // The smallest free `tableN.xml` beside the worksheets, that no part, override or
  // relationship of the workbook names.
  const dir = sheetPart.slice(0, sheetPart.lastIndexOf('/'));
  const base = dir.slice(0, dir.lastIndexOf('/'));
  const named = namedParts(types, relationshipsOf(pkg, sheetPart));
  let partName = '';
  for (let n = 1; n <= pkg.parts.size + named.size + 1 && !partName; n += 1) {
    const candidate = `${base}/tables/table${n}.xml`;
    if (!equivalentPartName(pkg, candidate) && !named.has(asciiFold(candidate)))
      partName = candidate;
  }
  // `@Id` is an `xsd:ID` (Part 2, 6.5.3.4): ` rId1 ` is the id `rId1`, so a new id is compared
  // with each id after its whitespace collapses, as the table index reads it.
  const relIds = new Set(
    children(relsPart.root, { ns: NS.rel, local: 'Relationship' }).map((r) =>
      collapseId(attr(r, 'Id') ?? '')
    )
  );
  let relId = '';
  for (let n = 1; n <= relIds.size + 1 && !relId; n += 1)
    if (!relIds.has(`rId${n}`)) relId = `rId${n}`;

  const created = parseXmlPart(partName, tableXml(partName));
  if (!created.ok) return blocked(partName, 'the new table part cannot be built');

  const relSource = new IdSource(relsPart);
  const rel = makeElement(relSource, NS.rel, 'Relationship', relsPart.root.kind, [
    plainAttr('Id', relId),
    plainAttr('Type', TABLE_REL),
    plainAttr('Target', relativeTarget(sheetPart, partName)),
  ]);
  const ctSource = new IdSource(types);
  const override = makeElement(ctSource, NS.ct, 'Override', types.root.kind, [
    plainAttr('PartName', partName),
    plainAttr('ContentType', TABLE_CONTENT_TYPE),
  ]);
  const sheetIds = new IdSource(sheet);
  const makeRef = (parentKind: NodeKind) =>
    smlElement(sheetIds, 'tablePart', parentKind, [
      { ns: NS.r, local: 'id', prefix: 'r', value: relId },
    ]);
  const changes = new Map<string, PackagePart | null>([
    [partName, xmlPart(created.part)],
    [sheetPart, xmlPart(withTableParts(sheet, sheetIds, { makeRef, insertAt }))],
    [
      relsName,
      xmlPart({
        ...relsPart,
        root: { ...relsPart.root, children: [...relsPart.root.children, rel] },
        nextId: relSource.next,
      }),
    ],
    [
      types.partName,
      xmlPart({
        ...types,
        root: { ...types.root, children: [...types.root.children, override] },
        nextId: ctSource.next,
      }),
    ],
  ]);
  // The relationship must resolve to the new part from the worksheet (Part 2, 6.5.3.4), at any
  // folder depth; a target that resolves elsewhere is refused before anything changes.
  const trial: XlsxPackage = { parts: new Map(pkg.parts) };
  for (const [name, part] of changes)
    if (part) (trial.parts as Map<string, PackagePart>).set(name, part);
  const found = relationshipsOf(trial, sheetPart).filter((r) => collapseId(r.id) === relId);
  const target = found.length === 1 ? found[0]!.target : undefined;
  if (target === undefined || asciiFold(target) !== asciiFold(partName))
    return blocked(
      sheetPart,
      `the relationship to ${partName} does not resolve from the worksheet`
    );
  // The table index of the sheet must then read each table, the new one included.
  const after = sheetTables(trial, sheetPart);
  if (after.problems.length > 0 || !after.tables.some((t) => t.partName === partName))
    return blocked(
      sheetPart,
      `the table index does not read the new table part ${partName} (${after.problems[0]?.code ?? 'not listed'})`
    );
  return changes;
}

/**
 * A part, other than one relationship of the worksheet, that relates to the table part, or
 * undefined. Removing the table part would leave that relationship without a target. The check
 * reads the relationships of each part of the package; it runs only when a table is removed.
 */
function otherOwner(pkg: XlsxPackage, sheetPart: string, partName: string): string | undefined {
  const key = asciiFold(partName);
  for (const source of ['/', ...pkg.parts.keys()]) {
    if (asciiFold(source).endsWith('.rels')) continue;
    const hits = relationshipsOf(pkg, source).filter(
      (r) => !r.external && r.target !== undefined && asciiFold(r.target) === key
    ).length;
    if (hits > (source === sheetPart ? 1 : 0)) return source;
  }
  return undefined;
}

/**
 * The parts that remove the table part `partName`, which the worksheet names with the
 * relationship `relId`: the part, its override, the relationship, and its `x:tablePart`. A table
 * part with relationships of its own (such as a query table) is refused: its targets would be
 * left without an owner.
 */
export function removeTablePart(
  pkg: XlsxPackage,
  sheetPart: string,
  partName: string,
  relId: string
): PartChanges | OpRejection {
  const sheet = xmlPartOf(pkg, sheetPart);
  const types = xmlPartOf(pkg, CONTENT_TYPES_PART);
  const relsName = equivalentPartName(pkg, relsPartName(sheetPart));
  const rels = xmlPartOf(pkg, relsName);
  if (!sheet || !types || !rels) return blocked(sheetPart, 'a part of the table is missing');
  if (equivalentPartName(pkg, relsPartName(partName)))
    return blocked(partName, 'the table part has relationships of its own');
  const owner = otherOwner(pkg, sheetPart, partName);
  if (owner) return blocked(partName, `${owner} relates to the table part too`);
  const ambiguous = tablePartsAmbiguity(sheet.root);
  if (ambiguous) return blocked(sheetPart, ambiguous);
  const named = children(child(sheet.root, 'x:tableParts'), 'x:tablePart').filter(
    (r) => attr(r, { ns: NS.r, local: 'id' }) === relId
  );
  if (named.length !== 1)
    return blocked(partName, 'the worksheet does not name the table part once');
  const relEls = children(rels.root, { ns: NS.rel, local: 'Relationship' });
  // `x:tablePart/@r:id` is compared as written, and `@Id` after its whitespace collapses
  // (Part 2, 6.5.3.4), as the table index reads them.
  const relEl = relEls.filter((r) => collapseId(attr(r, 'Id') ?? '') === relId);
  if (relEl.length !== 1) return blocked(partName, 'the relationship of the table is not unique');
  const key = asciiFold(partName);
  const overrides = types.root.children.filter((n) => {
    if (n.type !== 'element' || n.ns !== NS.ct || n.local !== 'Override') return false;
    const norm = normalizePartName(attr(n, 'PartName') ?? '');
    return norm.ok && asciiFold(norm.partName) === key;
  });
  const sheetIds = new IdSource(sheet);
  return new Map<string, PackagePart | null>([
    [equivalentPartName(pkg, partName) ?? partName, null],
    [sheetPart, xmlPart(withTableParts(sheet, sheetIds, { remove: named[0]! }))],
    [
      rels.partName,
      xmlPart({
        ...rels,
        root: { ...rels.root, children: rels.root.children.filter((n) => n !== relEl[0]) },
      }),
    ],
    [
      types.partName,
      xmlPart({
        ...types,
        root: {
          ...types.root,
          children: types.root.children.filter((n) => !overrides.includes(n)),
        },
      }),
    ],
  ]);
}
