// Each table definition has a worksheet relationship (ECMA-376 Part 1, 12.3.21,
// and Part 4, 10.2.21). Each x:tablePart (CT_TablePart, 18.3.1.94) in x:tableParts
// (CT_TableParts, 18.3.1.95) names one such relationship. If the list omits a
// relationship, the table index alone cannot identify all occupied ranges.

import { NS } from '../package/namespaces.ts';
import { relsPartName, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, children } from '../package/query.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { collapseId } from '../workbook/table-index.ts';
import { TABLE_REL } from '../workbook/table-types.ts';
import { tablePartsAmbiguity } from './list-children.ts';
import { countTableEdit } from './table-edit-work.ts';

declare const __XLSX_SHIPPING__: true | undefined;

// A value edit shares both immutable inputs. Neither key keeps an old revision alive.
const omissions = new WeakMap<XmlPart, WeakMap<Element, boolean>>();
const idsByPart = new WeakMap<XmlPart, readonly string[]>();

/** Count every table link, even if the relationship reader cannot resolve its target or id. */
export function writtenTableIds(rels: XmlPart): readonly string[] {
  const cached = idsByPart.get(rels);
  if (cached) return cached;
  const ids: string[] = [];
  for (const r of rels.root.children) {
    if (r.type !== 'element' || r.ns !== NS.rel || r.local !== 'Relationship') continue;
    if (attr(r, 'Type') !== TABLE_REL) continue;
    // Relationship/@Id is an xsd:ID (Part 2, 6.5.3.4). The worksheet uses the
    // collapsed id as written in @r:id (ST_RelationshipId, Part 1, 22.8.2.1).
    ids.push(collapseId(attr(r, 'Id') ?? ''));
  }
  idsByPart.set(rels, ids);
  return ids;
}

function omitsTable(rels: XmlPart, list: Element | undefined): boolean {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('tableLinkChecks');
  const links = writtenTableIds(rels);
  if (!links.length) return false;
  if (!list) return true;
  const ids = new Set(children(list, 'x:tablePart').map((el) => attr(el, 'r:id') ?? ''));
  return links.some((id) => !id || !ids.has(id));
}

/** Why an edit must check the worksheet relationships instead of relying on the list. */
export function tableListProblem(pkg: XlsxPackage, sheet: XmlPart): string | undefined {
  const reason = tablePartsAmbiguity(sheet.root);
  if (reason) return reason;
  const rels = xmlPartOf(pkg, relsPartName(sheet.partName));
  if (!rels) return undefined;
  const list = child(sheet.root, 'x:tableParts');
  const key = list ?? rels.root;
  let cache = omissions.get(rels);
  if (!cache) omissions.set(rels, (cache = new WeakMap()));
  let missing = cache.get(key);
  if (missing === undefined) cache.set(key, (missing = omitsTable(rels, list)));
  return missing ? 'the worksheet omits a table relationship from its table list' : undefined;
}
