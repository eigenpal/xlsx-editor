// The OPC package: bounded read, part classification, relationships, and save.
//
// Adapted from pptx-editor/packages/core/src/store/package/package.ts at 1943d2c9 (EigenPal).
// Differences: the parts the engine models are the SpreadsheetML ones (workbook, worksheets,
// shared strings, styles, theme, drawings, and relationships); there is no deferred read and no
// PresentationML repair.
//
// Pipeline: bytes → readZip (bounded, OPC names normalized) → [Content_Types].xml → each XML
// part the engine models through parseXmlPart (bounded, entity-free) → XlsxPackage. Every
// other part (media, charts, comments, macros, embeddings, XML the engine does not read) is
// carried as bytes and re-emitted byte-identical. Nothing here fetches anything: external
// relationship targets are recorded, never resolved.

import {
  asciiFold,
  normalizePartName,
  partNameKey,
  readZip,
  resolveInternalTarget,
  sha256FontBytes,
  validateExternalTarget,
  DEFAULT_ZIP_LIMITS,
  XML_HARD_MAX_BYTES,
  type XmlLimits,
  type ZipLimits,
} from '@eigenpal/ooxml-core';
import {
  parseXmlPart,
  parseXmlPartSteps,
  type Element,
  type XmlPart,
  type XmlPartRejection,
  type XmlPartResult,
} from './tree.ts';
import { type ParseTally, talliedLimits } from './parse-tally.ts';
import { canonicalFingerprint, bytesFingerprint } from '../package-write/serialize.ts';
import { attr, children, elements } from './query.ts';
import { CONTENT_TYPE, NS, REL } from './namespaces.ts';
import { isWorkbookType, WORKBOOK_TYPES } from './main-part-type.ts';
import { workbookBytes } from './workbook-bytes.ts';

/** One part of the package. */
export type PackagePart =
  | { readonly kind: 'xml'; readonly partName: string; readonly xml: XmlPart }
  | { readonly kind: 'binary'; readonly partName: string; readonly bytes: Uint8Array };

/** The whole package. Immutable: an edit produces a new package that shares untouched parts. */
export interface XlsxPackage {
  readonly parts: ReadonlyMap<string, PackagePart>;
}

/**
 * Why a file was refused. The `reason` is one of these values:
 *
 * - `zip`: the bytes are not a zip archive, or the archive is damaged or crosses a limit.
 *   `detail` gives the zip reader's reason, such as `inflate-error`.
 * - `no-content-types`: the archive has no `[Content_Types].xml` part.
 * - `not-a-workbook`: the package has no workbook part of a known content type. `detail` gives
 *   the content type that was found, or what is missing.
 * - `workbook`: the workbook part passes a limit of the read. `limit` names it:
 *   `workbook.maxSheetNameLength` for a stored sheet name of more than `MAX_STORED_SHEET_NAME`
 *   UTF-16 code units.
 * - `xml`: the XML of the part `partName` is malformed or crosses a limit. `detail` gives the
 *   XML reader's reason.
 */
export type PackageRejection =
  | {
      readonly reason: 'zip';
      readonly detail: string;
      /** With the detail `too-large`, the size limit that the package passed. */
      readonly limit?: 'zip.maxTotalBytes' | 'zip.maxRatio';
    }
  | { readonly reason: 'no-content-types' }
  | { readonly reason: 'not-a-workbook'; readonly detail?: string }
  | {
      readonly reason: 'workbook';
      readonly detail: 'sheet-name-too-long';
      readonly limit: 'workbook.maxSheetNameLength';
    }
  | { readonly reason: 'xml'; readonly partName: string; readonly detail: XmlPartRejection };

export type PackageResult =
  | { readonly ok: true; readonly pkg: XlsxPackage }
  | { readonly ok: false; readonly error: PackageRejection };

export const CONTENT_TYPES_PART = '/[Content_Types].xml';
const decoder = new TextDecoder('utf-8', { fatal: false });

/** Content types the engine models. A part that does not parse refuses the workbook. */
const REQUIRED_TYPES = new Set([...WORKBOOK_TYPES, asciiFold(CONTENT_TYPE.worksheet)]);

/** Content types the engine models but can do without. A part that does not parse stays bytes. */
const OPTIONAL_TYPES = new Set(
  [CONTENT_TYPE.sharedStrings, CONTENT_TYPE.styles, CONTENT_TYPE.theme, CONTENT_TYPE.drawing].map(
    asciiFold
  )
);

/** The reasons of a part that passes an XML part limit. */
const LIMIT_REASONS: ReadonlySet<XmlPartRejection> = new Set([
  'too-large',
  'too-many-elements',
  'too-deep',
]);

/**
 * The XML part limit that each kept part passed, keyed by the part. An edit keeps the object of
 * each part that it does not change, so the mark stays until an edit replaces the part.
 */
const pastLimit = new WeakMap<PackagePart, XmlPartRejection>();

/**
 * The XML part limit that `part` passed when the read kept it as bytes, as the reason of the
 * bounded reader (`too-large`, `too-many-elements`, or `too-deep`), or undefined.
 */
export function partPastLimit(part: PackagePart): XmlPartRejection | undefined {
  return pastLimit.get(part);
}

/**
 * Whether a part that did not parse refuses the workbook. A shared string table past a limit
 * refuses it too: without the table, each string cell would show no text, as DOCX Editor refuses
 * a part past its limit. The part is found by its content type, also when no relationship uses
 * it: DOCX Editor reads each part with an XML content type, and refuses the file when one does not
 * read (`readOoxmlPackageSteps` in `packages/core/src/store/package/ooxml-package.ts`, commit
 * 13be4797).
 */
function refusesWorkbook(
  role: PartRole,
  reason: XmlPartRejection,
  type: string | undefined
): boolean {
  if (role === 'required') return true;
  const sst = asciiFold(type?.trim() ?? '') === asciiFold(CONTENT_TYPE.sharedStrings);
  return sst && LIMIT_REASONS.has(reason);
}

/**
 * How the reader treats a part.
 *
 * - `required`: parsed; a part that does not parse refuses the workbook.
 * - `optional`: parsed; a part that does not parse is kept as opaque bytes.
 * - `binary`: never parsed. Every XML part the engine does not model is re-emitted
 *   byte-identical instead of normalized.
 */
type PartRole = 'required' | 'optional' | 'binary';

/** The source part of a `.rels` part (`/` for the package), or undefined if the name is not one. */
function relsSource(partName: string): string | undefined {
  // OPC part names compare without ASCII case, so `/_RELS/.RELS` is the package relationships.
  const folded = asciiFold(partName);
  if (folded === '/_rels/.rels') return '/';
  const slash = folded.lastIndexOf('/_rels/');
  if (slash < 0 || !folded.endsWith('.rels')) return undefined;
  const name = partName.slice(slash + 7, -5);
  if (name.length === 0 || name.includes('/')) return undefined;
  return `${partName.slice(0, slash)}/${name}`;
}

function roleByType(contentType: string | undefined): PartRole {
  if (contentType === undefined) return 'binary';
  const type = asciiFold(contentType.trim());
  if (REQUIRED_TYPES.has(type)) return 'required';
  if (OPTIONAL_TYPES.has(type)) return 'optional';
  return 'binary';
}

function partRole(partName: string, types: ContentTypeIndex): PartRole {
  if (asciiFold(partName) === asciiFold(CONTENT_TYPES_PART)) return 'required';
  if (asciiFold(partName).endsWith('.rels')) {
    // Relationships are always parsed. Those of the package and of required parts must parse.
    const source = relsSource(partName);
    if (source === '/') return 'required';
    if (source === undefined) return 'optional';
    return roleByType(lookupContentType(types, source)) === 'required' ? 'required' : 'optional';
  }
  return roleByType(lookupContentType(types, partName));
}

/** Decode the bytes of an XML part: a UTF-16 byte order mark is honored, UTF-8 otherwise. */
export function decodeXml(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  let text = decoder.decode(bytes);
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  return text;
}

/**
 * Read a `.xlsx` at the trust boundary. Never throws. The bytes are a `Uint8Array` or an
 * `ArrayBuffer`, of this window or of another one.
 */
export function readXlsx(
  bytes: Uint8Array | ArrayBuffer,
  limits: ZipLimits = DEFAULT_ZIP_LIMITS
): PackageResult {
  const steps = readXlsxSteps(bytes, limits);
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
  }
}

/**
 * The work of one package read, counted where the read already visits it: no scan and no parse
 * of its own. Each value is a count, never file text. A refused read gives the work done before
 * its refusal: every item that the ZIP read inflated, and the parts parsed before the refusal.
 */
export interface PackageReadCounts {
  /** The byte length of the given package: the compressed ZIP file (ECMA-376 Part 2, 7.3). */
  readonly compressedBytes: number;
  /**
   * `complete`: `entries` and `expandedBytes` are the totals of the items that the ZIP read
   * inflated, also when a later step refuses the package. `indeterminate`: the ZIP read itself
   * refused, after it may have inflated some items; `entries` and `expandedBytes` are then 0 and
   * are not totals.
   */
  readonly inflation: 'complete' | 'indeterminate';
  /** ZIP items read as parts (Part 2, 7.3.2: one item for each part). At most `maxEntries`. */
  readonly entries: number;
  /** The inflated bytes of those items. At most `maxTotalBytes`. */
  readonly expandedBytes: number;
  /** XML parts that parsed into a tree. */
  readonly xmlParts: number;
  /** Elements that the tree builder made in those parts. At most each part's element budget. */
  readonly parsedElements: number;
  /**
   * Typed cells in those parts: `x:c` (`CT_Cell`, Part 1, 18.3.1.4) in `x:row` (`CT_Row`,
   * 18.3.1.73) in `x:sheetData` (`CT_SheetData`, 18.3.1.80) of a worksheet, as stored. A cell
   * inside a markup-compatibility wrapper (Part 3, 7.5) is not typed and not counted.
   */
  readonly cells: number;
  /**
   * The largest decoded XML part, accounted as 2 bytes for each UTF-16 code unit of its text. One
   * part's text is decoded at a time. An accounting bound, not a measured allocation.
   */
  readonly peakXmlDecodeBytes: number;
}

// workbookBytes normalizes views from other windows. A host may shadow byteLength
// on a view. Count the view's own bytes and leave other values to the ZIP reader.
const viewByteLength = Object.getOwnPropertyDescriptor(
  Object.getPrototypeOf(Uint8Array.prototype),
  'byteLength'
)!.get!;

type MutableCounts = { -readonly [K in keyof PackageReadCounts]: PackageReadCounts[K] };

/**
 * {@link readXlsx}, with the work of the read. The same result as `readXlsx` for the same bytes
 * and limits. For a server open that reports its work; the editor reads with `readXlsx`, which
 * counts nothing.
 */
export function readXlsxCounted(
  bytes: Uint8Array | ArrayBuffer,
  limits: ZipLimits = DEFAULT_ZIP_LIMITS
): { readonly result: PackageResult; readonly counts: PackageReadCounts } {
  const counts: MutableCounts = {
    compressedBytes: 0,
    inflation: 'complete',
    entries: 0,
    expandedBytes: 0,
    xmlParts: 0,
    parsedElements: 0,
    cells: 0,
    peakXmlDecodeBytes: 0,
  };
  const steps = readPackageSteps(bytes, limits, counts);
  for (;;) {
    const next = steps.next();
    if (next.done) return Object.freeze({ result: next.value, counts: Object.freeze(counts) });
  }
}

/**
 * {@link readXlsx}, yielding between parts and inside a long part. The ZIP read and the content
 * types part come first, in one step each. A caller that stops between yields gives the page a
 * turn. The result is the same either way.
 */
export function* readXlsxSteps(
  bytes: Uint8Array | ArrayBuffer,
  limits: ZipLimits = DEFAULT_ZIP_LIMITS
): Generator<void, PackageResult> {
  return yield* readPackageSteps(bytes, limits, null);
}

/** Decodes one XML part and accounts its text as 2 bytes for each UTF-16 code unit. */
function decodeCounted(data: Uint8Array, counts: MutableCounts | null): string {
  const text = decodeXml(data);
  if (counts !== null)
    counts.peakXmlDecodeBytes = Math.max(counts.peakXmlDecodeBytes, 2 * text.length);
  return text;
}

/** The limits of one part read, with a fresh tally when the read counts. */
function partLimits(
  xmlLimits: XmlLimits,
  counts: MutableCounts | null
): { readonly limits: XmlLimits; readonly tally: ParseTally | null } {
  if (counts === null) return { limits: xmlLimits, tally: null };
  const tally: ParseTally = { elements: 0, cells: 0 };
  return { limits: talliedLimits(xmlLimits, tally), tally };
}

/** Adds the tally of a part that parsed. A part that did not parse adds nothing. */
function addPart(counts: MutableCounts | null, tally: ParseTally | null, parsed: boolean): void {
  if (counts === null || tally === null || !parsed) return;
  counts.xmlParts += 1;
  counts.parsedElements += tally.elements;
  counts.cells += tally.cells;
}

/** The body of {@link readXlsxSteps}. `counts`, when given, takes the work of the read. */
function* readPackageSteps(
  bytes: Uint8Array | ArrayBuffer,
  limits: ZipLimits,
  counts: MutableCounts | null
): Generator<void, PackageResult> {
  const input = workbookBytes(bytes);
  if (counts !== null && ArrayBuffer.isView(input) && input instanceof Uint8Array)
    counts.compressedBytes = viewByteLength.call(input) as number;
  const zip = readZip(input, limits);
  if (!zip.ok) {
    if (counts !== null) counts.inflation = 'indeterminate';
    const limit = zip.reason === 'too-large' ? zip.limit : undefined;
    return { ok: false, error: { reason: 'zip', detail: zip.reason, ...(limit ? { limit } : {}) } };
  }
  const result = yield* readPartsSteps(zip.entries, counts);
  // The part loop counts each item it visits. A refusal before the loop ends leaves items that
  // the ZIP read already inflated: add their lengths, once. A read that completes adds nothing.
  if (counts !== null && counts.entries < zip.entries.size) addUnvisited(counts, zip.entries);
  return result;
}

/** Adds the items after the first `counts.entries` items, in the order of the part loop. */
function addUnvisited(counts: MutableCounts, entries: ReadonlyMap<string, Uint8Array>): void {
  let at = 0;
  for (const data of entries.values()) {
    if (at++ < counts.entries) continue;
    counts.expandedBytes += data.byteLength;
  }
  counts.entries = entries.size;
}

/** The parts of an inflated package: the content types part first, then each item in order. */
function* readPartsSteps(
  entries: ReadonlyMap<string, Uint8Array>,
  counts: MutableCounts | null
): Generator<void, PackageResult> {
  // The content types part is matched without ASCII case, as every OPC part name is.
  const ctName = [...entries.keys()].find(
    (name) => asciiFold(name) === asciiFold(CONTENT_TYPES_PART)
  );
  const ctBytes = ctName === undefined ? undefined : entries.get(ctName);
  if (!ctBytes) return { ok: false, error: { reason: 'no-content-types' } };
  const xmlLimits = { maxBytes: XML_HARD_MAX_BYTES };
  const ctRead = partLimits(xmlLimits, counts);
  const ct = parseXmlPart(ctName!, decodeCounted(ctBytes, counts), ctRead.limits);
  addPart(counts, ctRead.tally, ct.ok);
  if (!ct.ok)
    return { ok: false, error: { reason: 'xml', partName: CONTENT_TYPES_PART, detail: ct.reason } };
  const types = contentTypeIndex(ct.part);
  const parts = new Map<string, PackagePart>();
  for (const [partName, data] of entries) {
    yield;
    if (counts !== null) {
      counts.entries += 1;
      counts.expandedBytes += data.byteLength;
    }
    const role = partRole(partName, types);
    if (role === 'binary') {
      parts.set(partName, { kind: 'binary', partName, bytes: data });
      continue;
    }
    // The content types part was read and counted above.
    let tree: XmlPartResult = ct;
    if (partName !== ctName) {
      const read = partLimits(xmlLimits, counts);
      tree = yield* parseXmlPartSteps(partName, decodeCounted(data, counts), read.limits);
      addPart(counts, read.tally, tree.ok);
    }
    if (tree.ok) parts.set(partName, { kind: 'xml', partName, xml: tree.part });
    else if (refusesWorkbook(role, tree.reason, lookupContentType(types, partName)))
      return { ok: false, error: { reason: 'xml', partName, detail: tree.reason } };
    else {
      const kept: PackagePart = { kind: 'binary', partName, bytes: data };
      if (LIMIT_REASONS.has(tree.reason)) pastLimit.set(kept, tree.reason);
      parts.set(partName, kept);
    }
  }
  const pkg: XlsxPackage = { parts };
  const main = mainWorkbookPart(pkg);
  if (!main) return { ok: false, error: { reason: 'not-a-workbook', detail: 'no main part' } };
  const mainType = contentTypeOf(pkg, main);
  if (!isWorkbookType(mainType))
    return {
      ok: false,
      error: { reason: 'not-a-workbook', detail: mainType ?? 'no content type' },
    };
  const root = xmlPartOf(pkg, main)?.root;
  if (!root || root.ns !== NS.x || root.local !== 'workbook')
    return {
      ok: false,
      error: { reason: 'not-a-workbook', detail: 'the main part is not x:workbook' },
    };
  if (hasLongSheetName(root))
    return {
      ok: false,
      error: {
        reason: 'workbook',
        detail: 'sheet-name-too-long',
        limit: 'workbook.maxSheetNameLength',
      },
    };
  return { ok: true, pkg };
}

/**
 * The longest sheet name that a read takes (`workbook.maxSheetNameLength`): 32,767 UTF-16 code
 * units, as the file stores the name. The schema types `x:sheet/@name` (`CT_Sheet`, ECMA-376
 * Part 1, 18.2.19) as `ST_Xstring` (22.9.2.19), and the standard states no length limit. The
 * length counts the stored name, so each `_xHHHH_` escape counts as its seven stored code
 * units. The value is the most text that one cell holds (`MAX_CELL_TEXT`), so a sheet name
 * never holds more text than a cell. It is far above the 31 code units that a new name may
 * have (`MAX_SHEET_NAME`), so a stored name that is longer than a new name still opens. Each op
 * on a sheet names it, so the limit also bounds the cost of each sheet name lookup.
 */
export const MAX_STORED_SHEET_NAME = 32_767;

/** Whether a sheet name of a workbook part passes `MAX_STORED_SHEET_NAME`. */
function hasLongSheetName(root: Element): boolean {
  for (const sheets of children(root, 'x:sheets'))
    for (const sheet of children(sheets, 'x:sheet'))
      if ((attr(sheet, 'name')?.length ?? 0) > MAX_STORED_SHEET_NAME) return true;
  return false;
}

// ---------------------------------------------------------------- content types

interface ContentTypeIndex {
  readonly defaults: ReadonlyMap<string, string>;
  readonly overrides: ReadonlyMap<string, string>;
}

const ctCache = new WeakMap<XmlPart, ContentTypeIndex>();

function contentTypeIndex(part: XmlPart): ContentTypeIndex {
  const hit = ctCache.get(part);
  if (hit) return hit;
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  for (const el of elements(part.root)) {
    if (el.ns !== NS.ct) continue;
    const type = attr(el, 'ContentType');
    if (!type) continue;
    if (el.local === 'Default') {
      const ext = attr(el, 'Extension');
      if (ext) defaults.set(asciiFold(ext), type);
    } else if (el.local === 'Override') {
      // `PartName` is a URI, percent-encoded as the ZIP item name is. Decode it the same way,
      // once, so it matches the canonical part name the reader keys parts by.
      const name = attr(el, 'PartName');
      const norm = name ? normalizePartName(name) : undefined;
      if (norm?.ok) overrides.set(asciiFold(norm.partName), type);
    }
  }
  const index = { defaults, overrides };
  ctCache.set(part, index);
  return index;
}

function lookupContentType(index: ContentTypeIndex, partName: string): string | undefined {
  const over = index.overrides.get(asciiFold(partName));
  if (over) return over;
  const dot = partName.lastIndexOf('.');
  return dot < 0 ? undefined : index.defaults.get(asciiFold(partName.slice(dot + 1)));
}

/** The content type of a part, from `[Content_Types].xml`. */
export function contentTypeOf(pkg: XlsxPackage, partName: string): string | undefined {
  const ct = partOf(pkg, CONTENT_TYPES_PART);
  if (!ct || ct.kind !== 'xml') return undefined;
  return lookupContentType(contentTypeIndex(ct.xml), partName);
}

// ---------------------------------------------------------------- relationships

/** One relationship, resolved against its source part. */
export interface Relationship {
  readonly id: string;
  readonly type: string;
  /** Internal: the resolved part name. External: undefined. */
  readonly target?: string;
  /** External: the raw URI, retained verbatim and NEVER fetched. */
  readonly externalTarget?: string;
  readonly external: boolean;
}

/** The `.rels` part name for a source part (`/` for the package). */
export function relsPartName(source: string): string {
  // The writer and the fixtures use lowercase `_rels`; the reader keys parts as named.
  if (source === '/') return '/_rels/.rels';
  const slash = source.lastIndexOf('/');
  return `${source.slice(0, slash)}/_rels/${source.slice(slash + 1)}.rels`;
}

const relCache = new WeakMap<XmlPart, readonly Relationship[]>();

/** All relationships of a source part. Unsafe or unresolvable targets are dropped. */
export function relationshipsOf(pkg: XlsxPackage, source: string): readonly Relationship[] {
  const part = partOf(pkg, relsPartName(source));
  if (!part || part.kind !== 'xml') return [];
  const raw = relCache.get(part.xml) ?? readRelationships(part.xml, source);
  relCache.set(part.xml, raw);
  // The cache holds targets as the relationship spells them; the package's spelling of each
  // part is resolved here, per package, so a later revision never reads a stale spelling.
  return raw.map((r) =>
    r.external || r.target === undefined
      ? r
      : { ...r, target: equivalentPartName(pkg, r.target) ?? r.target }
  );
}

function readRelationships(part: XmlPart, source: string): readonly Relationship[] {
  const out: Relationship[] = [];
  const owner = source === '/' ? '/x' : source;
  for (const el of children(part.root, { ns: NS.rel, local: 'Relationship' })) {
    const id = attr(el, 'Id');
    const type = attr(el, 'Type');
    const target = attr(el, 'Target');
    if (!id || !type || target === undefined) continue;
    if (attr(el, 'TargetMode') === 'External') {
      const ok = validateExternalTarget(target);
      out.push({ id, type, external: true, ...(ok.ok ? { externalTarget: target } : {}) });
      continue;
    }
    const resolved = resolveInternalTarget(owner, target);
    if (resolved.ok) out.push({ id, type, target: resolved.partName, external: false });
  }
  return out;
}

/** The relationship of a source part with id `id`: the first one with that id. */
export function relationshipById(
  pkg: XlsxPackage,
  source: string,
  id: string
): Relationship | undefined {
  return relationshipsOf(pkg, source).find((r) => r.id === id);
}

/** The internal target of a relationship id, or undefined. */
export function relTarget(pkg: XlsxPackage, source: string, id: string): string | undefined {
  const rel = relationshipById(pkg, source, id);
  return rel && !rel.external ? rel.target : undefined;
}

/** The first internal target of a relationship type. */
export function relTargetByType(
  pkg: XlsxPackage,
  source: string,
  type: string
): string | undefined {
  return relationshipsOf(pkg, source).find((r) => r.type === type && !r.external)?.target;
}

/** `/xl/workbook.xml`, or wherever the package relationships point. */
export function mainWorkbookPart(pkg: XlsxPackage): string | undefined {
  return relTargetByType(pkg, '/', REL.officeDocument);
}

const keyMaps = new WeakMap<ReadonlyMap<string, PackagePart>, Map<string, string>>();

/**
 * The existing part whose name is OPC-equivalent to `partName` (ASCII case-insensitive), or
 * undefined. Part names compare without case (OPC), so a relationship to `sheet1.xml` names a
 * zip entry `Sheet1.xml`. A new part name must not match one: the writer folds case. One key
 * map per part map, built on first use.
 */
export function equivalentPartName(pkg: XlsxPackage, partName: string): string | undefined {
  if (pkg.parts.has(partName)) return partName;
  let map = keyMaps.get(pkg.parts);
  if (!map) {
    map = new Map();
    for (const name of pkg.parts.keys()) {
      const key = partNameKey(name);
      if (!map.has(key)) map.set(key, name);
    }
    keyMaps.set(pkg.parts, map);
  }
  return map.get(partNameKey(partName));
}

/** The part with a name OPC-equivalent to `partName`, or undefined. */
export function partOf(pkg: XlsxPackage, partName: string | undefined): PackagePart | undefined {
  if (!partName) return undefined;
  const exact = pkg.parts.get(partName);
  if (exact) return exact;
  const name = equivalentPartName(pkg, partName);
  return name === undefined ? undefined : pkg.parts.get(name);
}

/** The XML tree of a part, or undefined. */
export function xmlPartOf(pkg: XlsxPackage, partName: string | undefined): XmlPart | undefined {
  const part = partOf(pkg, partName);
  return part && part.kind === 'xml' ? part.xml : undefined;
}

/** The bytes of a binary part, or undefined. */
export function binaryPartOf(
  pkg: XlsxPackage,
  partName: string | undefined
): Uint8Array | undefined {
  const part = partOf(pkg, partName);
  return part && part.kind === 'binary' ? part.bytes : undefined;
}

// ---------------------------------------------------------------- round-trip fingerprints

/**
 * Per-part canonical fingerprints. XML parts hash their canonical form; binaries hash bytes.
 * Two packages with the same map are the same document content, however each was written.
 */
export function packageFingerprints(pkg: XlsxPackage): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (const part of [...pkg.parts.values()].sort((a, b) => (a.partName < b.partName ? -1 : 1)))
    out.set(
      part.partName,
      part.kind === 'xml' ? canonicalFingerprint(part.xml) : bytesFingerprint(part.bytes)
    );
  return out;
}

/** One hash over all part fingerprints: the package's canonical fingerprint. */
export function canonicalPackageFingerprint(pkg: XlsxPackage): string {
  const lines = [...packageFingerprints(pkg)].map(([k, v]) => `${k}\t${v}`).join('\n');
  return sha256FontBytes(new TextEncoder().encode(lines));
}
