// Additional merged ranges, sheet filters and pivot cache sources for table reference checks
// (change `workbook-table-editing`, task 2.1).
//
// `mc:AlternateContent` (ECMA-376 Part 3, 7.5) can hold an element in `mc:Choice` (7.6) and in
// `mc:Fallback` (7.7), and an element of an ignorable namespace with `mc:ProcessContent` (7.3)
// can hold one too. A consumer can read any branch. The merge list and the filter of the sheet
// index and the source of the pivot cache reader are the plain ones, so the table checks also
// read the wrapped ones here and refuse as for a plain one:
// - a merged range (`x:mergeCell/@ref`, `CT_MergeCell`, ECMA-376 Part 1, 18.3.1.54), as a child
//   of a wrapper of the worksheet (`x:worksheet`, 18.3.1.99) or inside the plain `x:mergeCells`
//   (`CT_MergeCells`, 18.3.1.55), which holds only `x:mergeCell` children;
// - the sheet filter (`x:autoFilter/@ref`, `CT_AutoFilter`, 18.3.1.2) in a wrapper of the
//   worksheet. The filter of a custom sheet view (`x:customSheetView`, `CT_CustomSheetView`,
//   18.3.1.25) and the content of an extension list are not the sheet filter, so they stay out;
// - the source of a pivot cache (`x:worksheetSource`, `CT_WorksheetSource`, 18.10.1.95, with
//   `@ref` an `ST_Ref`, 18.18.62, and `@name` and `@sheet`), in a wrapper of the cache root
//   (`x:pivotCacheDefinition`, 18.10.1.67) or of the plain `x:cacheSource` (18.10.1.7);
// - every `x:rangeSet` (CT_RangeSet, 18.10.1.79) in `x:rangeSets` (CT_RangeSets, 18.10.1.80)
//   under `x:consolidation` (CT_Consolidation, 18.10.1.20), including plain ranges. The cache
//   reader only checks the direct worksheet source. Both forms use ST_Xstring (22.9.2.19)
//   for the name and sheet and ST_Ref (18.18.62) for the range.
//
// A wrapper that holds no such element costs nothing more than its walk, and a wrapped element
// that does not meet the table refuses nothing. Skip plain items the reader already covers,
// worksheet cells and cache fields. Each element of a walk counts as `referenceElements`.

import { XML_HARD_MAX_BYTES } from '@eigenpal/ooxml-core';
import { decodeXml, type PackagePart } from '../package/package.ts';
import { NS } from '../package/namespaces.ts';
import { attr, child } from '../package/query.ts';
import { parseXmlPart, type Element } from '../package/tree.ts';
import { xstringAttr } from '../pivot/pivot-lexical.ts';
import { carriers } from './formula-carriers.ts';

/** A container whose content is not the sheet merge list or the sheet filter. */
const OUTSIDE = new Set(['customSheetView', 'extLst', 'sheetData']);

const isX = (e: Element, local?: string): boolean =>
  e.ns === NS.x && (local === undefined || e.local === local);

/** Read wrappers of the root and its list. Skip the list items covered by the plain reader. */
function wrapped(
  root: Element,
  accept: (e: Element) => boolean,
  list?: string,
  skipItem: (e: Element) => boolean = isX
): Element[] {
  const out: Element[] = [];
  const keep = (found: readonly { el: Element; container: Element | undefined }[]) => {
    for (const f of found) if (!f.container) out.push(f.el);
  };
  // The children of the root in another namespace: `mc:AlternateContent`, a wrapper element.
  // A foreign wrapper can have the local name of a worksheet container (Part 3, 7.3).
  const outside = (e: Element) => isX(e) && OUTSIDE.has(e.local);
  keep(carriers(root, accept, outside, isX, OUTSIDE));
  if (list !== undefined)
    for (const n of root.children)
      if (n.type === 'element' && isX(n, list))
        keep(carriers(n, accept, outside, skipItem, OUTSIDE));
  return out;
}

/** The merged ranges of a worksheet in wrapped content, by `@ref` as written. */
export function wrappedMerges(root: Element): (string | undefined)[] {
  return wrapped(root, (e) => isX(e, 'mergeCell'), 'mergeCells').map((e) => attr(e, 'ref'));
}

/** The sheet filters of a worksheet in wrapped content, by `@ref` as written. */
export function wrappedFilters(root: Element): (string | undefined)[] {
  return wrapped(root, (e) => isX(e, 'autoFilter')).map((e) => attr(e, 'ref'));
}

/** An additional worksheet source or a consolidation range. */
export interface WrappedSource {
  readonly name: string | undefined;
  readonly sheet: string | undefined;
  readonly ref: string | undefined;
}

const sources = new WeakMap<PackagePart, readonly WrappedSource[] | null>();

/**
 * The tree of a part, read from its bytes when the reader kept it as bytes, or undefined when it
 * does not read.
 */
export function partRoot(part: PackagePart): Element | undefined {
  if (part.kind === 'xml') return part.xml.root;
  const tree = parseXmlPart(part.partName, decodeXml(part.bytes), { maxBytes: XML_HARD_MAX_BYTES });
  return tree.ok ? tree.part.root : undefined;
}

/**
 * The extra sources of a pivot cache definition part, or undefined when the part
 * does not read. The answer is kept with the part object, so a part is walked once.
 */
export function wrappedSources(part: PackagePart): readonly WrappedSource[] | undefined {
  const kept = sources.get(part);
  if (kept !== undefined) return kept ?? undefined;
  const root = partRoot(part);
  // CT_PivotCacheDefinition (18.10.1.67) permits one x:cacheSource (CT_CacheSource,
  // 18.10.1.7). Only its first direct x:worksheetSource is in the plain reader.
  // Check the rest even if the part repeats a source or its parent.
  const plain = child(child(root, 'x:cacheSource'), 'x:worksheetSource');
  const found = root
    ? wrapped(
        root,
        (e) => isX(e, 'worksheetSource') || isX(e, 'rangeSet'),
        'cacheSource',
        (e) =>
          e === plain || (isX(e) && e.local !== 'consolidation' && e.local !== 'worksheetSource')
      ).map((e) => ({
        name: xstringAttr(e, 'name'),
        sheet: xstringAttr(e, 'sheet'),
        ref: attr(e, 'ref'),
      }))
    : null;
  sources.set(part, found);
  return found ?? undefined;
}
