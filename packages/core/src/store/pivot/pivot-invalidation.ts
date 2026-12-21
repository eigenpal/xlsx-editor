// The cache invalidation of the save copy (change `workbook-pivot-tables`, task 1.4; design,
// "Standalone and connected saves"). After a session edit that can have changed the source of a
// pivot cache, a save writes `@invalid="1"` on that cache, so a reopened copy shows its reports as
// stale. Core never refreshes a cache, so it never clears the flag.
//
// ECMA-376 Part 1, 18.10.1.67: `x:pivotCacheDefinition/@invalid` (`CT_PivotCacheDefinition`, an
// optional `xsd:boolean` with the default `false` in sml.xsd) states that the cache needs to be
// refreshed. The value written is `1`, a lexical form of `xsd:boolean` true.
//
// Ownership: the save copy flags each cache the way the report preview finds it
// (`pivot-preview.ts`):
//
// - A cache whose source is a range of a worksheet of this workbook is flagged when the stored
//   content of that range changed (`rangeChanged`), or when the range can hold a formula
//   (`formulaIn`) and a worksheet or the workbook part changed. Core evaluates no formula, so the
//   result of such a formula can have changed.
// - A cache whose source the preview cannot resolve (a defined name, a table, a relationship, a
//   missing or uncertain sheet, a damaged definition) is flagged when any worksheet or the
//   workbook part changed. An external source is never flagged: a workbook edit does not change
//   it.
// - A report whose cache is not certain (its relationship and the workbook's one entry for its
//   `@cacheId` do not name the same part, 12.3.11 and 18.2.17) gets each candidate flagged when
//   any worksheet or the workbook part changed: the preview counts any edit as a source edit for
//   it.
//
// "Changed" compares content, not part identity, so an undo back to the opened content, a save
// with no edit, and an edit that writes the value back flag nothing. A cache that already states
// `@invalid` (or a damaged value, which the preview reads as set) is not written again.
//
// Writes: the cache definition part is kept as bytes (`pivot-parts.ts`). The op changes only the
// root start tag: it replaces the value of `@invalid`, or inserts ` invalid="1"` after the
// element name. Every other byte stays, also the records part and `@refreshOnLoad`. A part that
// the bounded reader does not parse (missing, another content type, past a cap, malformed, or
// another root) cannot be written safely and keeps its bytes. Its reports already have the
// problem `unreadable-cache` or `missing-cache`, so the preview does not read the flag there
// either. An unresolved report permits that incomplete save (design, "Standalone and connected
// saves"). After the write, the part is read again, and a part that does not read with the flag
// set refuses the save copy.
//
// Work: nothing is read for a package that is the opened package. Otherwise one content check of
// the worksheets and the workbook part comes first, and a package whose content did not change
// reads no pivot part. The cell walks share one cell budget, and a walk that the budget stops
// counts as a change. The candidates of each uncertain `@cacheId` are walked once, and counted in
// `candidateEntries`. The report and cache parts are read through the bounded caches of the
// preview. No records part is read.

import {
  relationshipsOf,
  xmlPartOf,
  type XlsxPackage,
  type PackagePart,
} from '../package/package.ts';
import type { XmlPart } from '../package/tree.ts';
import { attr } from '../package/query.ts';
import {
  sharedStringItems,
  workbookIndex,
  type WorkbookIndex,
} from '../workbook/workbook-index.ts';
import { sameNode } from '../store/calc.ts';
import { cacheDefinitionOf, sourceSheetState } from './pivot-cache.ts';
import {
  formulaIn,
  rangeChanged,
  sheetIndexProblems,
  type CellBudget,
  type StringTables,
} from './pivot-cells.ts';
import { xsBoolean } from './pivot-lexical.ts';
import { pivotTableLinks } from './pivot-rels.ts';
import { PIVOT_RELS, hasPivotType, readPivotPart } from './pivot-parts.ts';
import { listedCaches, sourcePart } from './pivot-preview.ts';
import { reportOf } from './pivot-report.ts';
import { countPivotWork } from './pivot-work.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`pivot-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * An op of the save copy: it changes the package that a save writes, never the live package.
 * No transaction takes it, so no user edit and no history entry can hold it.
 *
 * - `invalidatePivotCache`: set `x:pivotCacheDefinition/@invalid` to `1` in the cache definition
 *   part `part` (ECMA-376 Part 1, 18.10.1.67).
 */
export type SaveCopyOp = { readonly op: 'invalidatePivotCache'; readonly part: string };

/** The cells that one plan may visit over every comparison, as the preview allows. */
const SAVE_CELL_BUDGET = 2_000_000;

/** Whether a package holds a part that a save copy can flag: a pivot cache definition part. */
export function holdsPivotCache(pkg: XlsxPackage): boolean {
  for (const part of pkg.parts.values())
    if (part.kind === 'binary' && hasPivotType(pkg, part, 'pivotCacheDefinition')) return true;
  return false;
}

/** Whether two parts hold the same XML content. The same object costs nothing. */
const samePart = (a: XmlPart | undefined, b: XmlPart | undefined) =>
  a === b || (!!a && !!b && sameNode(a.root, b.root));

/**
 * Whether the workbook, a worksheet or the shared string table differs between the packages, or
 * the sheets differ in number, name, or part. A sheet with the same part object costs one step.
 */
function contentChanged(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  opened: XlsxPackage,
  before: WorkbookIndex | undefined
): boolean {
  if (!before || before.sheets.length !== index.sheets.length) return true;
  if (!samePart(xmlPartOf(opened, before.mainPart), xmlPartOf(pkg, index.mainPart))) return true;
  const compared = new Set<string>();
  let visited = 0;
  const found = index.sheets.some((sheet, i) => {
    visited += 1;
    const was = before.sheets[i]!;
    if (was.name !== sheet.name || was.partName !== sheet.partName) return true;
    // Check each sheet binding, but compare a shared part only once across aliases.
    if (!sheet.partName || compared.has(sheet.partName)) return false;
    compared.add(sheet.partName);
    return !samePart(xmlPartOf(opened, was.partName), xmlPartOf(pkg, sheet.partName));
  });
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('sheetPartsChecked', visited);
  // A restored x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96) can keep its index while
  // x:sst (CT_Sst, 18.4.9) holds a different x:si (CT_Rst, 18.4.8). Let rangeChanged
  // compare the referenced items before deciding whether to flag a resolved source.
  return (
    found ||
    !samePart(xmlPartOf(opened, before.sharedStringsPart), xmlPartOf(pkg, index.sharedStringsPart))
  );
}

/** Whether the root of a cache definition states `@invalid`, as the preview reads it. */
const statesInvalid = (raw: string | undefined) => raw !== undefined && xsBoolean(raw) !== false;

/**
 * The save copy ops of `pkg`, a revision of `opened` in one session: one `invalidatePivotCache`
 * for each cache whose source an edit can have changed, in part name order. Empty when the
 * workbook, worksheets and shared string table have the same content as on open.
 */
export function pivotCacheInvalidations(
  pkg: XlsxPackage,
  opened: XlsxPackage
): readonly SaveCopyOp[] {
  if (pkg === opened) return [];
  const index = workbookIndex(pkg);
  if (!index) return [];
  const before = workbookIndex(opened);
  if (!contentChanged(pkg, index, opened, before)) return [];
  const sheetState = sourceSheetState(pkg, index);
  const budget: CellBudget = { left: SAVE_CELL_BUDGET };
  let strings: StringTables | undefined;
  const tables = (): StringTables =>
    (strings ??= {
      before: before ? sharedStringItems(opened, before) : [],
      after: sharedStringItems(pkg, index),
    });
  /** The cache parts to flag. A part that does not parse is left out at the end. */
  const flag = new Set<string>();

  // Each cache definition part of the package, by its own source.
  for (const part of pkg.parts.values()) {
    if (part.kind !== 'binary' || !hasPivotType(pkg, part, 'pivotCacheDefinition')) continue;
    const read = cacheDefinitionOf(pkg, part.partName, sheetState);
    const source = read.ok ? read.definition.source : undefined;
    if (source?.availability === 'external') continue;
    if (source?.availability !== 'workbook' || !source.sheet || !source.box) {
      flag.add(part.partName);
      continue;
    }
    const now = sourcePart(pkg, index, source.sheet);
    const was = before ? sourcePart(opened, before, source.sheet) : undefined;
    // A source sheet whose index has problems hides cells: the source is not certain.
    const changed =
      !now ||
      !was ||
      sheetIndexProblems(now) ||
      sheetIndexProblems(was) ||
      rangeChanged(was, now, source.box, budget, tables()) ||
      formulaIn(now, source.box, budget);
    if (changed) flag.add(part.partName);
  }

  // Each report whose cache is not certain: its related parts, and every part that the workbook
  // lists for its `@cacheId`. Each such id is walked once after the reports, however many
  // reports name it, so the work grows with reports plus candidates, never with their product.
  const listed = listedCaches(pkg, index);
  const unboundIds = new Set<number>();
  const seen = new Set<string>();
  for (const { rel } of pivotTableLinks(pkg, index, 'worksheets')) {
    if (rel.external || !rel.target) continue;
    if (seen.has(rel.target)) continue;
    seen.add(rel.target);
    const reportPart = pkg.parts.get(rel.target);
    const read = reportPart ? reportOf(pkg, reportPart) : undefined;
    const cacheId = read && 'parsed' in read ? read.parsed.cacheId : undefined;
    const related = relationshipsOf(pkg, rel.target)
      .filter((r) => r.type === PIVOT_RELS.cache && !r.external && r.target)
      .map((r) => r.target!);
    const ids = cacheId === undefined ? undefined : listed.byId.get(cacheId);
    const only = ids?.size === 1 ? ids.values().next().value : undefined;
    if (related.length === 1 && only !== undefined && only === related[0]) continue;
    for (const target of related) if (pkg.parts.has(target)) flag.add(target);
    if (cacheId !== undefined) unboundIds.add(cacheId);
  }
  for (const cacheId of unboundIds) {
    const candidates = listed.byId.get(cacheId);
    if (!candidates) continue;
    // The same counter as the preview's summary of the candidates of one id.
    if (typeof __XLSX_SHIPPING__ === 'undefined')
      countPivotWork('candidateEntries', candidates.size);
    for (const target of candidates)
      if (target !== undefined && pkg.parts.has(target)) flag.add(target);
  }

  const ops: SaveCopyOp[] = [];
  for (const partName of [...flag].sort()) {
    const read = cacheDefinitionOf(pkg, partName, sheetState);
    // Already flagged, also with a damaged value: nothing to write.
    if (read.ok ? read.definition.invalid : read.invalid === true) continue;
    // Only a part whose root the bounded reader parses can be written safely.
    if (!read.ok && read.reason !== 'ambiguous-order') continue;
    ops.push({ op: 'invalidatePivotCache', part: partName });
  }
  return ops;
}

/** Why a save copy op was refused. */
export interface SaveCopyRejection {
  /** The part of the op. */
  readonly part: string;
  /** What the op could not do. */
  readonly detail: string;
}

const refused = (part: string, detail: string) => ({
  ok: false as const,
  rejection: { part, detail },
});

/**
 * Applies save copy ops to `pkg`. Atomic: the first op that cannot apply refuses the whole list,
 * and nothing is returned for it. Each touched part is read again with the bounded reader and
 * must state `@invalid` as set.
 */
export function applySaveCopyOps(
  pkg: XlsxPackage,
  ops: readonly SaveCopyOp[]
):
  | { readonly ok: true; readonly pkg: XlsxPackage }
  | { readonly ok: false; readonly rejection: SaveCopyRejection } {
  if (ops.length === 0) return { ok: true, pkg };
  const parts = new Map(pkg.parts);
  for (const op of ops) {
    const part = parts.get(op.part);
    if (!part || part.kind !== 'binary' || !hasPivotType(pkg, part, 'pivotCacheDefinition'))
      return refused(
        op.part,
        'it is not a pivot cache definition part that the package keeps as bytes'
      );
    const bytes = withInvalidFlag(part.bytes);
    if (!bytes) return refused(op.part, 'its root start tag cannot be read');
    const next: PackagePart = { kind: 'binary', partName: part.partName, bytes };
    parts.set(op.part, next);
  }
  const out: XlsxPackage = { parts };
  for (const op of ops) {
    const read = readPivotPart(out, op.part, 'pivotCacheDefinition');
    if (!read.ok) return refused(op.part, `the written part does not read (${read.reason})`);
    if (!statesInvalid(attr(read.root, 'invalid')))
      return refused(op.part, 'the written part does not state the flag');
  }
  return { ok: true, pkg: out };
}

/**
 * The save copy of `pkg`, a revision of `opened`: `pkg` with the ops of
 * {@link pivotCacheInvalidations} applied, or `pkg` itself when there are none. Throws when an op
 * cannot apply, so a save writes nothing rather than a part that it could not check.
 */
export function pivotSaveCopy(pkg: XlsxPackage, opened: XlsxPackage): XlsxPackage {
  const r = applySaveCopyOps(pkg, pivotCacheInvalidations(pkg, opened));
  if (!r.ok) throw new Error(`${r.rejection.part}: ${r.rejection.detail}`);
  return r.pkg;
}

// ------------------------------------------------------------------ the byte edit

const LT = 0x3c;
const GT = 0x3e;
const SLASH = 0x2f;
const QUESTION = 0x3f;
const BANG = 0x21;
const DASH = 0x2d;
const EQUALS = 0x3d;
const QUOT = 0x22;
const APOS = 0x27;
const isSpace = (u: number) => u === 0x20 || u === 0x09 || u === 0x0a || u === 0x0d;

/** The local name of the root that the op writes. */
const ROOT = 'pivotCacheDefinition';

/**
 * `bytes` with `@invalid="1"` on the root start tag, or undefined when the start tag cannot be
 * found. The bytes are read in the encoding that `decodeXml` uses: UTF-16 with its byte order
 * mark, UTF-8 otherwise. Every delimiter that the scan looks for is an ASCII character, which no
 * other code unit of either encoding contains. A DOCTYPE is refused, as the XML reader refuses it.
 */
export function withInvalidFlag(bytes: Uint8Array): Uint8Array | undefined {
  const le = bytes[0] === 0xff && bytes[1] === 0xfe;
  const be = bytes[0] === 0xfe && bytes[1] === 0xff;
  const w = le || be ? 2 : 1;
  const bom = le || be ? 2 : bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
  const end = bytes.length - ((bytes.length - bom) % w);
  /** The code unit at byte offset `p`, or -1 past the end. */
  const at = (p: number): number =>
    p + w > end
      ? -1
      : w === 1
        ? bytes[p]!
        : le
          ? bytes[p]! | (bytes[p + 1]! << 8)
          : (bytes[p]! << 8) | bytes[p + 1]!;
  const text = (from: number, to: number) => {
    let s = '';
    for (let p = from; p < to; p += w) s += String.fromCharCode(at(p));
    return s;
  };
  /** The offset after the first `close` at or after `p`, or -1. */
  const after = (p: number, close: readonly number[]): number => {
    for (let q = p; q + close.length * w <= end; q += w)
      if (close.every((u, k) => at(q + k * w) === u)) return q + close.length * w;
    return -1;
  };
  let p = bom;
  const skipSpace = () => {
    while (isSpace(at(p))) p += w;
  };
  // The prolog: the XML declaration, processing instructions, comments, and white space.
  for (;;) {
    skipSpace();
    if (at(p) !== LT) return undefined;
    const next = at(p + w);
    if (next === QUESTION) p = after(p + 2 * w, [QUESTION, GT]);
    else if (next === BANG) {
      if (at(p + 2 * w) !== DASH || at(p + 3 * w) !== DASH) return undefined;
      p = after(p + 4 * w, [DASH, DASH, GT]);
    } else break;
    if (p < 0) return undefined;
  }
  // The root start tag: its name, then its attributes.
  const nameStart = p + w;
  p = nameStart;
  while (p < end && !isSpace(at(p)) && at(p) !== SLASH && at(p) !== GT) p += w;
  const nameEnd = p;
  const name = text(nameStart, nameEnd);
  if (name !== ROOT && !name.endsWith(`:${ROOT}`)) return undefined;
  let value: { start: number; end: number } | undefined;
  for (;;) {
    skipSpace();
    const u = at(p);
    if (u === GT || u === SLASH) break;
    if (u < 0) return undefined;
    const attrStart = p;
    while (p < end && !isSpace(at(p)) && at(p) !== EQUALS && at(p) !== GT && at(p) !== SLASH)
      p += w;
    const attrName = text(attrStart, p);
    skipSpace();
    if (at(p) !== EQUALS || attrName === '') return undefined;
    p += w;
    skipSpace();
    const quote = at(p);
    if (quote !== QUOT && quote !== APOS) return undefined;
    const start = p + w;
    const close = after(start, [quote]);
    if (close < 0) return undefined;
    // An unprefixed attribute has no namespace: only `invalid` itself is the flag.
    if (attrName === 'invalid') {
      if (value) return undefined;
      value = { start, end: close - w };
    }
    p = close;
  }
  const encode = (s: string) => {
    const out = new Uint8Array(s.length * w);
    for (let i = 0; i < s.length; i += 1) {
      const u = s.charCodeAt(i);
      if (w === 1) out[i] = u;
      else if (le) out[2 * i] = u;
      else out[2 * i + 1] = u;
    }
    return out;
  };
  const [from, to, insert] = value
    ? [value.start, value.end, encode('1')]
    : [nameEnd, nameEnd, encode(' invalid="1"')];
  const out = new Uint8Array(bytes.length - (to - from) + insert.length);
  out.set(bytes.subarray(0, from), 0);
  out.set(insert, from);
  out.set(bytes.subarray(to), from + insert.length);
  return out;
}
