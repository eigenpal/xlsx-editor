// The relationship lookups by id of the pivot reader (change `workbook-pivot-tables`, task 1.3):
// the records relationship of a cache definition (`@r:id`, ECMA-376 Part 1, 18.10.1.67) and the
// cache relationship of a workbook entry (`x:pivotCache/@r:id`, 18.2.17).
//
// Types: the `Id` of a relationship is an `xsd:ID` (`CT_Relationship`, `opc-relationships.xsd`,
// ECMA-376 Part 2). Its value is the NCName that remains after collapse, so an Id padded with XML
// whitespace is valid and names its unpadded value. A reference (`r:id`, `ST_RelationshipId` in
// `shared-relationshipReference.xsd`) is an `xsd:string`, whose whitespace is kept.
//
// Certainty: other readers compare these values in other ways, so a lookup is `ambiguous`
// whenever two readers could pick different relationships, and the reader then uses none:
//
// - a relationship of the source part has an `Id` that is absent or not an `xsd:ID` (empty,
//   whitespace only, a leading digit, a space, a colon, or a no-break space inside or around it);
// - two relationships have one Id after collapse;
// - the reference is not exactly an NCName, so it is padded or malformed;
// - the relationship part of the source is not XML that the package reader parsed.
//
// The index reads the `x:Relationship` elements as the part holds them, also those that the
// package reader drops because their target does not resolve. Nothing here changes a part: a
// save writes each one as it was.

import { attr, children } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import {
  partOf,
  relationshipsOf,
  relsPartName,
  type Relationship,
  type XlsxPackage,
} from '../package/package.ts';
import { isNcName } from '../package/xml-names.ts';
import { PIVOT_RELS } from './pivot-parts.ts';
import { xsId } from './pivot-lexical.ts';
import type { SheetEntry, WorkbookIndex } from '../workbook/workbook-index.ts';

/** The result of one lookup by id. */
export type RelationshipLookup =
  | { readonly kind: 'found'; readonly rel: Relationship }
  /** No relationship has the id, or the one that has it does not resolve to a target. */
  | { readonly kind: 'none' }
  /** Two readers could pick different relationships, or none: the reader uses none. */
  | { readonly kind: 'ambiguous' };

/** The relationships of one source part by id, built once for many lookups. */
export interface RelationshipIndex {
  /** The `x:Relationship` elements that the index read. */
  readonly visited: number;
  /** The relationship that the reference `ref` names. */
  lookup(ref: string): RelationshipLookup;
}

const NONE: RelationshipLookup = Object.freeze({ kind: 'none' });
const AMBIGUOUS: RelationshipLookup = Object.freeze({ kind: 'ambiguous' });

/** The index of the relationships of `source` in `pkg`. */
export function relationshipIndex(pkg: XlsxPackage, source: string): RelationshipIndex {
  const part = partOf(pkg, relsPartName(source));
  if (!part) return { visited: 0, lookup: () => NONE };
  if (part.kind !== 'xml') return { visited: 0, lookup: () => AMBIGUOUS };
  // The raw Id of each collapsed Id, or null when more than one relationship has it.
  const raw = new Map<string, string | null>();
  let malformed = false;
  let visited = 0;
  for (const el of children(part.xml.root, { ns: NS.rel, local: 'Relationship' })) {
    visited += 1;
    const value = attr(el, 'Id');
    const id = xsId(value);
    if (id === undefined || value === undefined) malformed = true;
    else raw.set(id, raw.has(id) ? null : value);
  }
  // The package reader keeps the raw Id of each relationship whose target resolves.
  const resolved = new Map<string, Relationship>();
  for (const rel of relationshipsOf(pkg, source)) resolved.set(rel.id, rel);
  return {
    visited,
    lookup(ref) {
      if (malformed || !isNcName(ref)) return AMBIGUOUS;
      const value = raw.get(ref);
      if (value === null) return AMBIGUOUS;
      const rel = value === undefined ? undefined : resolved.get(value);
      return rel ? { kind: 'found', rel } : NONE;
    },
  };
}

/** The relationship type of a worksheet part (ECMA-376 Part 1, 12.3.24). */
const WORKSHEET_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';

/**
 * The sheets of `index` whose part is certain: the `r:id` of the sheet names exactly one internal
 * relationship of the workbook part (`relationshipIndex`), of the worksheet type, whose target is
 * the part of the entry, and no other sheet names the same part. A repeated id, a relationship of
 * another type, or a part that two sheets share leaves a sheet out, so the reader never grants an
 * owner or resolves a source through it.
 */
export function checkedWorksheets(pkg: XlsxPackage, index: WorkbookIndex): ReadonlySet<SheetEntry> {
  const rels = relationshipIndex(pkg, index.mainPart);
  const parts = new Map<string, number>();
  for (const sheet of index.sheets)
    if (sheet.partName) parts.set(sheet.partName, (parts.get(sheet.partName) ?? 0) + 1);
  const out = new Set<SheetEntry>();
  for (const sheet of index.sheets) {
    if (sheet.kind !== 'worksheet' || !sheet.partName || sheet.relId === undefined) continue;
    if (parts.get(sheet.partName) !== 1) continue;
    const found = rels.lookup(sheet.relId);
    if (found.kind !== 'found') continue;
    const rel = found.rel;
    if (rel.external || rel.type !== WORKSHEET_REL || rel.target !== sheet.partName) continue;
    out.add(sheet);
  }
  return out;
}

/**
 * A worksheet owns each pivot table through a relationship (ECMA-376 Part 1, 12.3.11).
 * Read each part once even when many sheet entries name it. The first entry only names a
 * refusal. It does not prove ownership. Structural checks also cover unclassified sheets.
 */
export function* pivotTableLinks(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  scope: 'all' | 'worksheets'
): Generator<{ sheet: SheetEntry; rel: Relationship }> {
  const visited = new Set<string>();
  for (const sheet of index.sheets) {
    if (scope === 'worksheets' && sheet.kind !== 'worksheet') continue;
    if (!sheet.partName || visited.has(sheet.partName)) continue;
    visited.add(sheet.partName);
    for (const rel of relationshipsOf(pkg, sheet.partName))
      if (rel.type === PIVOT_RELS.table) yield { sheet, rel };
  }
}
