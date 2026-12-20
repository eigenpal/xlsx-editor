// The checked read of the records of one pivot cache (change `workbook-pivot-tables`, task
// 1.3). The report preview never calls it: a host asks for it explicitly. It validates the
// actual record lengths and every shared item index, and gives typed records, or refuses.
//
// ECMA-376 Part 1: `x:pivotCacheRecords` (`CT_PivotCacheRecords`, 18.10.1.68) holds `x:r`
// (`CT_Record`, 18.10.1.77). Each value of a record is a typed item of its cache field, in field
// order, or `x:x` (`CT_Index`, 18.10.1.97), an index into the shared items of that field
// (`x:sharedItems`, 18.10.1.90).
//
// Security: the read allocates from the elements that exist, never from `@count` or
// `@recordCount`. The element budget of the XML read comes from `maxRecords` and the number of
// fields that exist, with checked arithmetic, so a large part is refused before its tree is
// built. Every count is checked before the records are kept.

import { XML_HARD_MAX_BYTES } from '@eigenpal/ooxml-core';
import type { XlsxPackage } from '../package/package.ts';
import { attr, elements } from '../package/query.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { cacheDefinitionOf, pivotItem, sourceSheetState, type PivotItem } from './pivot-cache.ts';
import { isSml, itemsOf, readPivotPart } from './pivot-parts.ts';
import { xsUnsignedInt } from './pivot-lexical.ts';
import { countPivotWork } from './pivot-work.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`pivot-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The caps of one records read. */
export interface PivotRecordLimits {
  /** The most records to keep. A part with more is refused. */
  readonly maxRecords: number;
  /**
   * The most stored bytes of the records part, before any decoding. Capped at the hard XML byte
   * cap.
   */
  readonly maxBytes: number;
}

/** 100,000 records and 16 MiB. A host can lower or raise them, up to the hard caps. */
export const DEFAULT_PIVOT_RECORD_LIMITS: PivotRecordLimits = Object.freeze({
  maxRecords: 100_000,
  maxBytes: 16 * 1024 * 1024,
});

/**
 * Why the records were refused:
 *
 * - `invalid-limits`: a limit is not a positive safe integer.
 * - `no-cache`: `cachePart` is not a cache definition part of the package that reads.
 * - `not-stored`: the cache has no records part (`records` is `not-saved`, `absent`, or
 *   `unavailable`).
 * - `ambiguous-records`: more than one relationship has the records id (`records` is
 *   `ambiguous`), so the records part is not certain.
 * - `ambiguous-order`: the cache fields, the shared items of a field, or the records are in a
 *   list that holds another element, such as a markup compatibility wrapper. A position is then
 *   not certain, so no index is resolved.
 * - `missing`, `wrong-type`, `past-limit`, `malformed`, `wrong-root`: the records part read
 *   failed (`PivotPartFailure`).
 * - `too-many-records`: the part holds more than `maxRecords` records.
 * - `record-length`: a record does not hold one value for each cache field.
 * - `shared-index`: an `x:x` names no shared item of its field.
 * - `unknown-value`: a record holds an element that is not a value of `CT_Record`.
 */
export type PivotRecordsRefusal =
  | 'invalid-limits'
  | 'no-cache'
  | 'not-stored'
  | 'ambiguous-records'
  | 'ambiguous-order'
  | 'missing'
  | 'wrong-type'
  | 'past-limit'
  | 'malformed'
  | 'wrong-root'
  | 'too-many-records'
  | 'record-length'
  | 'shared-index'
  | 'unknown-value';

/** The records of a cache with every index resolved, or the first refusal. */
export type PivotRecordsResult =
  | { readonly ok: true; readonly records: readonly (readonly PivotItem[])[] }
  | {
      readonly ok: false;
      readonly reason: PivotRecordsRefusal;
      /** The 0-based record and field of a record refusal. */
      readonly record?: number;
      readonly field?: number;
    };

const positive = (n: number) => Number.isSafeInteger(n) && n > 0;

/**
 * The records of the cache definition part `cachePart` of `pkg`, with each shared item index
 * resolved to its item. The definition is read from the same package, so the shared items and the
 * records always come from one revision. Refuses on the first problem; nothing is kept from a
 * refused part, and nothing of a read is cached. The records and their items are frozen.
 */
export function readPivotCacheRecords(
  pkg: XlsxPackage,
  cachePart: string,
  limits: PivotRecordLimits = DEFAULT_PIVOT_RECORD_LIMITS
): PivotRecordsResult {
  if (!positive(limits.maxRecords) || !positive(limits.maxBytes))
    return { ok: false, reason: 'invalid-limits' };
  const index = workbookIndex(pkg);
  const defined = index
    ? cacheDefinitionOf(pkg, cachePart, sourceSheetState(pkg, index))
    : undefined;
  if (!defined?.ok)
    return {
      ok: false,
      reason: defined?.reason === 'ambiguous-order' ? 'ambiguous-order' : 'no-cache',
    };
  const cache = defined.definition;
  if (cache.records === 'ambiguous') return { ok: false, reason: 'ambiguous-records' };
  if (cache.records !== 'stored' || !cache.recordsPart) return { ok: false, reason: 'not-stored' };
  const fields = cache.fields.length;
  // Each record is one `x:r` and one element for each field. A value can hold `x:x` and
  // `x:tpls` children; those count against the budget too, so a part full of them is refused.
  const perRecord = fields + 1;
  const budget = limits.maxRecords * perRecord + 2;
  const maxElements = Number.isSafeInteger(budget) ? budget : Number.MAX_SAFE_INTEGER;
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('recordsPartsRead');
  const read = readPivotPart(pkg, cache.recordsPart, 'pivotCacheRecords', {
    maxBytes: Math.min(limits.maxBytes, XML_HARD_MAX_BYTES),
    maxElements,
  });
  if (!read.ok) return { ok: false, reason: read.reason };
  // `CT_PivotCacheRecords` holds `x:r` elements, then at most one `x:extLst`. Any other element
  // can hide a record, so the part is refused, not skipped.
  const rows = itemsOf(read.root, 'r', true);
  if (!rows) return { ok: false, reason: 'ambiguous-order' };
  if (rows.length > limits.maxRecords) return { ok: false, reason: 'too-many-records' };
  const records: (readonly PivotItem[])[] = [];
  for (let r = 0; r < rows.length; r += 1) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('recordsRead');
    const values = elements(rows[r]!);
    if (values.length !== fields) return { ok: false, reason: 'record-length', record: r };
    const out: PivotItem[] = [];
    for (let f = 0; f < fields; f += 1) {
      const el = values[f]!;
      if (isSml(el) && el.local === 'x') {
        // `CT_Index/@v` is an `xsd:unsignedInt`: spaces, a sign, and leading zeros are valid.
        const v = xsUnsignedInt(attr(el, 'v'));
        const items = cache.fields[f]!.items;
        if (v === undefined || v >= items.length)
          return { ok: false, reason: 'shared-index', record: r, field: f };
        out.push(items[v]!);
        continue;
      }
      const item = pivotItem(el);
      if (!item) return { ok: false, reason: 'unknown-value', record: r, field: f };
      out.push(item);
    }
    records.push(Object.freeze(out));
  }
  return { ok: true, records: Object.freeze(records) };
}
