// The bounded read of the pivot table parts that the package keeps as bytes (change
// `workbook-pivot-tables`, task 1.3). The package reader does not model these parts: it keeps
// each one byte for byte, so a save writes it unchanged. The report preview reads a part here
// with the bounded, entity-free XML reader, once for each part object, and never changes it.
//
// The parts are the Pivot Table part (ECMA-376 Part 1, 12.3.11), the Pivot Table Cache
// Definition part (12.3.12), and the Pivot Table Cache Records part (12.3.13). Their content
// types and relationship types are below. The reader follows only internal relationships: an
// external target is never resolved or fetched (AGENTS.md, "Security").
//
// Security: every byte is file data. The read caps the stored part size and the element count,
// and a part past a cap is refused with its reason, never read in part. A part under another
// content type is refused, so a part that the package reader modeled as XML (and whose stored
// size is no longer known) is never read as a pivot part.

import { asciiFold, XML_HARD_MAX_BYTES } from '@eigenpal/ooxml-core';
import {
  contentTypeOf,
  decodeXml,
  partOf,
  partPastLimit,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import { parseXmlPart, type Element } from '../package/tree.ts';
import { children, elements } from '../package/query.ts';
import { xmlTrim } from './pivot-lexical.ts';
import { NS } from '../package/namespaces.ts';

const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** The content types of ECMA-376 Part 1, 12.3.11, 12.3.12, and 12.3.13. */
export const PIVOT_CONTENT_TYPES = Object.freeze({
  table: `${SML}.pivotTable+xml`,
  cache: `${SML}.pivotCacheDefinition+xml`,
  records: `${SML}.pivotCacheRecords+xml`,
});

/** The relationship types of the same parts. */
export const PIVOT_RELS = Object.freeze({
  table: `${R}/pivotTable`,
  cache: `${R}/pivotCacheDefinition`,
  records: `${R}/pivotCacheRecords`,
});

/**
 * Why a pivot part could not be read:
 *
 * - `missing`: no part of the package has the name.
 * - `wrong-type`: the part does not have the content type of its part type (12.3.11, 12.3.12, or
 *   12.3.13). The engine does not read a part under another type, and the package reader may
 *   have modeled it as another part.
 * - `past-limit`: the stored bytes of the part pass the byte cap, or its XML passes a cap of
 *   the bounded XML reader.
 * - `malformed`: the part is not well-formed XML that the bounded reader accepts.
 * - `wrong-root`: the root element is not the Transitional SpreadsheetML root of the part type.
 *   A part in the Strict namespace gives this reason: the engine reads Transitional only.
 * - `ambiguous-order`: a list that other content indexes by position holds an element that is
 *   not an item of the list, such as a markup compatibility wrapper, or the list is repeated. The
 *   position of each item is then not certain, so the engine reads none of them.
 */
export type PivotPartFailure =
  'missing' | 'wrong-type' | 'past-limit' | 'malformed' | 'wrong-root' | 'ambiguous-order';

export type PivotPartRead =
  | { readonly ok: true; readonly root: Element; readonly bytes: number }
  | { readonly ok: false; readonly reason: PivotPartFailure };

/** The caps of one read. The default is the hard byte cap and the default element budget. */
export interface PivotPartLimits {
  /** The most stored bytes of the part, as the package holds them, before any decoding. */
  readonly maxBytes: number;
  readonly maxElements?: number;
}

const DEFAULT_PART_LIMITS: PivotPartLimits = { maxBytes: XML_HARD_MAX_BYTES };
const PAST_LIMIT = new Set(['too-large', 'too-many-elements', 'too-deep']);

export type PivotRoot = 'pivotTableDefinition' | 'pivotCacheDefinition' | 'pivotCacheRecords';

const TYPE_OF: Readonly<Record<PivotRoot, string>> = {
  pivotTableDefinition: PIVOT_CONTENT_TYPES.table,
  pivotCacheDefinition: PIVOT_CONTENT_TYPES.cache,
  pivotCacheRecords: PIVOT_CONTENT_TYPES.records,
};

/** The stored byte length of a part, or undefined when the package keeps no bytes for it. */
export function storedBytes(pkg: XlsxPackage, partName: string | undefined): number | undefined {
  const part = partOf(pkg, partName);
  return part?.kind === 'binary' ? part.bytes.length : undefined;
}

/**
 * Whether `part` is kept as bytes and has the content type of the part type of `root` in `pkg`.
 * A cache keyed by the part object checks this first: a revision can keep the part object and
 * change its content type.
 */
export function hasPivotType(pkg: XlsxPackage, part: PackagePart, root: PivotRoot): boolean {
  // Only XML whitespace is removed: a content type padded with another space character is not
  // the content type of the part type.
  const type = xmlTrim(contentTypeOf(pkg, part.partName));
  return (
    part.kind === 'binary' && type !== undefined && asciiFold(type) === asciiFold(TYPE_OF[root])
  );
}

/**
 * The items of the ordinal list `x:<list>` under `parent`: an empty list when it is absent, or
 * undefined when its position is not certain. Other content indexes these items by position
 * (a field index, a shared item index), so the list must be one element that holds only `x:<item>`
 * elements, then at most one `x:extLst` when `ext` is set. Any other element, in any namespace,
 * shifts or hides a position, so the list is refused, not skipped.
 */
export function orderedItems(
  parent: Element | undefined,
  list: string,
  item: string,
  ext = false
): Element[] | undefined {
  const lists = children(parent, `x:${list}`);
  if (lists.length > 1) return undefined;
  return lists.length === 0 ? [] : itemsOf(lists[0]!, item, ext);
}

/** The `x:<item>` children of `el`, or undefined when another element is among them. */
export function itemsOf(el: Element, item: string, ext = false): Element[] | undefined {
  const all = elements(el);
  const end = ext && all.length > 0 && isSml(all.at(-1)!) && all.at(-1)!.local === 'extLst';
  const items = end ? all.slice(0, -1) : all;
  return items.every((e) => isSml(e) && e.local === item) ? items : undefined;
}

/**
 * Read the pivot part `partName` with root `x:<root>`. Nothing is cached here: the callers keep
 * what they derive, in bounded caches. The part must have the content type of its part type, and
 * its stored bytes must fit `limits.maxBytes` before they are decoded, so a UTF-16 part cannot
 * pass the cap by its decoded length.
 */
export function readPivotPart(
  pkg: XlsxPackage,
  partName: string | undefined,
  root: PivotRoot,
  limits: PivotPartLimits = DEFAULT_PART_LIMITS
): PivotPartRead {
  const part = partOf(pkg, partName);
  if (!part) return { ok: false, reason: 'missing' };
  if (part.kind !== 'binary' || !hasPivotType(pkg, part, root))
    return { ok: false, reason: 'wrong-type' };
  const maxBytes = Math.min(limits.maxBytes, XML_HARD_MAX_BYTES);
  if (partPastLimit(part) || part.bytes.length > maxBytes)
    return { ok: false, reason: 'past-limit' };
  const parsed = parseXmlPart(part.partName, decodeXml(part.bytes), {
    maxBytes: XML_HARD_MAX_BYTES,
    ...(limits.maxElements === undefined ? {} : { maxElements: limits.maxElements }),
  });
  if (!parsed.ok)
    return { ok: false, reason: PAST_LIMIT.has(parsed.reason) ? 'past-limit' : 'malformed' };
  const el = parsed.part.root;
  if (el.ns !== NS.x || el.local !== root) return { ok: false, reason: 'wrong-root' };
  return { ok: true, root: el, bytes: part.bytes.length };
}

/** Whether an element is in the SpreadsheetML namespace. */
export const isSml = (el: Element): boolean => el.ns === NS.x;
