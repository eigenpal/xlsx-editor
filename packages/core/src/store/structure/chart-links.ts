// The chart parts of a package by relationship type, whatever their content type (change
// `workbook-diagrams`, task 1.4). A structural edit refuses while a Chart part (ECMA-376 Part 1,
// 14.2.1) exists, because its formulas (`c:f`, 21.2.2.65) can name any sheet
// (`workbookPartBlocker`, `blockers.ts`). That rule finds a chart by its content type. A part
// that a drawing relates to with a chart relationship type is a chart too, also when the content
// types part gives it another type, such as the `application/xml` of a default. Without this
// scan, a row insert on the sheet that such a chart names would leave the chart on the old rows.
//
// The scan reads the `Type` of each relationship of each relationships part. It keeps a result
// for each relationships part tree, so an edit that leaves a relationships part as it was does
// not read it again.

import { asciiFold } from '@eigenpal/ooxml-core';
import type { XmlPart } from '../package/tree.ts';
import { attr, children } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { EXTENSION_CHART_REL } from '../package/chart-relationship.ts';
import { contentTypeOf, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { writtenRelationships, writtenTarget } from '../drawing-preview/written-relationships.ts';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

/**
 * The chart relationship types: a Chart part (14.2.1), a Chart Drawing part (14.2.2), and the
 * extension chart, which ECMA-376 does not define. An exact match: an unknown type whose name
 * holds `chart` is opaque content, which `drawing-links.ts` reads.
 */
export const CHART_RELS: ReadonlySet<string> = new Set([
  `${R}chart`,
  `${R}chartUserShapes`,
  EXTENSION_CHART_REL,
]);

const isChartType = (type: string): boolean => CHART_RELS.has(type);

const relsHit = new WeakMap<XmlPart, boolean>();

/** Whether a relationships part holds an internal relationship of a chart type. */
function holdsChartRel(rels: XmlPart): boolean {
  let hit = relsHit.get(rels);
  if (hit === undefined) {
    hit = children(rels.root, { ns: NS.rel, local: 'Relationship' }).some(
      (el) => isChartType(attr(el, 'Type') ?? '') && attr(el, 'TargetMode') !== 'External'
    );
    relsHit.set(rels, hit);
  }
  return hit;
}

/** The source part of a relationships part (`/dir/_rels/name.rels`), or undefined. */
function relsSourceOf(partName: string): string | undefined {
  const folded = asciiFold(partName);
  const slash = folded.lastIndexOf('/_rels/');
  if (slash < 0 || !folded.endsWith('.rels')) return undefined;
  const name = partName.slice(slash + 7, -5);
  if (name.length === 0 || name.includes('/')) return undefined;
  return `${partName.slice(0, slash)}/${name}`;
}

/**
 * The parts of the package that an internal relationship of a chart type names, in the order
 * of the relationships parts. A target that is not a part of the package is left out: it holds
 * no reference.
 */
export function chartLinkedParts(pkg: XlsxPackage): readonly string[] {
  const out: string[] = [];
  const seen = new Set<string>();
  for (const part of pkg.parts.values()) {
    // The part name is checked first, so only a relationships part has its tree read.
    const source = relsSourceOf(part.partName);
    if (source === undefined || part.kind !== 'xml' || !holdsChartRel(part.xml)) continue;
    // As written: two relationships with one id are two charts (`written-relationships.ts`).
    for (const rel of writtenRelationships(pkg, source)?.list ?? []) {
      if (rel.external || !isChartType(rel.type)) continue;
      const target = writtenTarget(pkg, source, rel);
      if (target === undefined || seen.has(target)) continue;
      seen.add(target);
      out.push(target);
    }
  }
  return out;
}

/**
 * The first chart part of the package, by content type or by a chart relationship, for which
 * `mentions` is true, or undefined. A sheet move reads them for a range across sheets
 * (`Data:Third!$B$2:$B$5` in `c:f`, 21.2.2.65): a move can change the sheets that it spans, and
 * the editor does not rewrite a chart.
 */
export function chartPartMentioning(
  pkg: XlsxPackage,
  mentions: (part: PackagePart) => boolean
): string | undefined {
  const names = new Set(chartLinkedParts(pkg));
  for (const name of pkg.parts.keys())
    if ((contentTypeOf(pkg, name) ?? '').includes('chart')) names.add(name);
  for (const name of names) {
    const part = pkg.parts.get(name);
    if (part && mentions(part)) return name;
  }
  return undefined;
}
