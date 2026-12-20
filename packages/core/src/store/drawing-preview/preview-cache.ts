// The bounded, lazy decode of the parts that a stored drawing preview reads (change
// `workbook-diagrams`, task 1.3; design "Load, edit and save", step 1). The reader keeps chart,
// chart sheet, and diagram parts as bytes (`package.ts`), so a preview parses a part only when a
// visible frame asks for it. The cache belongs to one owner, such as one editor instance: it
// holds no global state, and `dispose` releases everything that it retained.
//
// Each limit is checked before the work that it bounds: the byte size of a part before its
// decode, and the element count inside the bounded XML reader. A part that the package reader
// parsed already has no bytes here: the cache measures its tree once, with a walk that stops
// past `maxElements` or past `maxPartBytes` of estimated text, before a reader builds a model
// from it. A part past a limit is refused, never truncated. Every entry has a cost in bytes: the
// decoded size, or the estimate of a parsed tree. The cache keeps an entry only while the costs
// stay within `maxRetainedBytes` and the count within `maxEntries`, so a limit of 0 keeps
// nothing. A refusal is not an entry: the cache records it in a `WeakMap` by its part, so the
// record never keeps the part or its bytes alive, and a later read of the same part does not
// decode or measure it again. The cache keys each entry by the identity of its `PackagePart`:
// an edit that leaves a part as it was keeps its entry, and an edit that replaces the part makes
// a new one. `prune` drops the entries of parts that a package no longer holds.
//
// A preview pass (`beginPass`) protects the entries that it reads. When the cache is full of
// entries that the current pass read, a new part is read and not kept, and no entry is evicted.
// So a pass over more visible parts than `maxEntries` keeps the first parts, and a repeated pass
// decodes only the parts past the limit again, instead of every part. Outside a pass, the least
// recently read entry goes first.
//
// Work counters (work check `drawing.preview`, `openspec/changes/workbook-pro-modules/
// work-checks.md`): the visible anchors that a preview pass reads, the parts that it decodes,
// the bytes that it decodes, the models that it builds, the cache hits, and the stored bindings
// that have no cache. A count is exact, not a time, so a test can bound it. Each count sits
// behind `typeof __XLSX_SHIPPING__ === 'undefined'`, as the work probes of the store do: the
// package build defines the identifier as `true`, so a shipped build drops every count and the
// counter names, and `work()` gives an empty record there. The limits and `retainedBytes` are
// not counters: they run in every build.

import { XML_HARD_MAX_BYTES } from '@eigenpal/ooxml-core';
import { decodeXml, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { parseXmlPart, type Element, type XmlPart } from '../package/tree.ts';

// Defined as `true` in the package build, so each count below is dead code there.
declare const __XLSX_SHIPPING__: true | undefined;

/** The limits of one preview reader. Every limit is checked before the work that it bounds. */
export interface DrawingPreviewLimits {
  /** The largest part, in bytes, that a preview decodes. */
  readonly maxPartBytes: number;
  /** The most elements that the bounded XML reader builds for one part. */
  readonly maxElements: number;
  /**
   * The most bytes of decoded parts that one cache retains. The least recently read entries go
   * first. A part larger than this is read and not retained.
   */
  readonly maxRetainedBytes: number;
  /** The most decoded parts that one cache retains. Refusals have separate weak keys. */
  readonly maxEntries: number;
  /** The most series that a chart preview reads, over all its chart groups. */
  readonly maxSeries: number;
  /** The most stored points that one data source of a series reads. */
  readonly maxPoints: number;
  /** The most stored points that one chart preview reads, over all its series. */
  readonly maxChartPoints: number;
  /** The most UTF-16 code units of one stored text value, formula, or title. */
  readonly maxText: number;
  /** The most points (`dgm:pt`) and connections (`dgm:cxn`) that a diagram preview reads. */
  readonly maxDiagramItems: number;
}

export const DRAWING_PREVIEW_LIMITS: DrawingPreviewLimits = Object.freeze({
  maxPartBytes: 4 * 1024 * 1024,
  maxElements: 250_000,
  maxRetainedBytes: 32 * 1024 * 1024,
  maxEntries: 256,
  maxSeries: 256,
  maxPoints: 4096,
  maxChartPoints: 65_536,
  maxText: 1024,
  maxDiagramItems: 4096,
});

/** Why a preview does not read a part. */
export type PreviewRefusalReason =
  /** The relationship is external. A preview never loads an external target. */
  | 'external'
  /** The source part has no relationship with the id. */
  | 'missing-relationship'
  /** The source part has more than one relationship with the id. */
  | 'duplicate-relationship'
  /** The relationship has a type that the reference does not allow. */
  | 'wrong-type'
  /** The relationship names a part that the package does not hold. */
  | 'missing-part'
  /** The part is larger than `maxPartBytes`. */
  | 'too-large'
  /** The part is not well-formed XML, or it passes a limit of the bounded XML reader. */
  | 'malformed'
  /** The root element of the part is not the one that the reference requires. */
  | 'wrong-root'
  /** The reference cannot be read: an attribute is missing or not valid. */
  | 'unreadable';

export interface PreviewRefusal {
  readonly kind: 'refused';
  readonly reason: PreviewRefusalReason;
  /** The part that the refusal is about, when it has one. */
  readonly partName?: string;
}

export const refused = (reason: PreviewRefusalReason, partName?: string): PreviewRefusal => ({
  kind: 'refused',
  reason,
  ...(partName === undefined ? {} : { partName }),
});

export const isRefusal = (value: unknown): value is PreviewRefusal =>
  typeof value === 'object' && value !== null && (value as { kind?: unknown }).kind === 'refused';

/** The work counters of one cache (work check `drawing.preview`). */
export interface DrawingPreviewWork {
  /** Visible drawings that a preview pass read. */
  visibleAnchors: number;
  /** Graphic frames whose reference a preview pass resolved. */
  framesResolved: number;
  /** Parts decoded: each is one bounded XML parse of a part that the cache did not hold. */
  decodedObjects: number;
  /** The bytes of the parts decoded. */
  decodedBytes: number;
  /** Reads that the cache answered without a decode. */
  cacheHits: number;
  /** Read models (a chart or a diagram preview) built from a decoded part. */
  modelsBuilt: number;
  /** Parts refused before or during a decode. */
  refusedParts: number;
  /** Data sources with a formula (`c:f`) and no stored cache, over the previews built. */
  unresolvedBindings: number;
  /** Entries dropped to stay under `maxRetainedBytes` and `maxEntries`. */
  evictions: number;
  /**
   * Entries read and not kept: alone they pass a retention limit, or the entries that the current
   * pass read fill the cache.
   */
  notRetained: number;
  /** Trees that the package reader parsed, measured against the limits before a read. */
  measuredTrees: number;
}

const zeroWork = (): DrawingPreviewWork => ({
  visibleAnchors: 0,
  framesResolved: 0,
  decodedObjects: 0,
  decodedBytes: 0,
  cacheHits: 0,
  modelsBuilt: 0,
  refusedParts: 0,
  unresolvedBindings: 0,
  evictions: 0,
  notRetained: 0,
  measuredTrees: 0,
});

/**
 * The size of a parsed tree as text, estimated from its names, attribute values, and text, or
 * undefined when it has more than `maxElements` elements or the estimate passes `maxBytes`. The
 * walk stops at the first limit that it passes.
 */
export function measureTree(
  root: Element,
  maxElements: number,
  maxBytes: number
): number | undefined {
  let bytes = 0;
  // Elements counted when they are put on the stack, so the walk refuses at the first element
  // past the limit and never holds more than `maxElements` of them.
  let count = 1;
  if (count > maxElements) return undefined;
  const stack: Element[] = [root];
  while (stack.length > 0) {
    const el = stack.pop()!;
    const name = (el.prefix?.length ?? 0) + el.local.length + 1;
    bytes += 2 * name + 5;
    for (const a of el.attrs)
      bytes += (a.prefix?.length ?? 0) + a.local.length + a.value.length + 5;
    for (const d of el.nsDecls) bytes += d.uri.length + d.prefix.length + 10;
    // Checked before the children: an element that alone passes the limit reads none of them.
    if (bytes > maxBytes) return undefined;
    for (const c of el.children) {
      if (c.type !== 'element') {
        bytes += c.value.length;
        if (bytes > maxBytes) return undefined;
        continue;
      }
      count += 1;
      if (count > maxElements) return undefined;
      stack.push(c);
    }
    if (bytes > maxBytes) return undefined;
  }
  return bytes;
}

interface Entry {
  /** The retained cost: the decoded size, or the estimate of a parsed tree. 0 for a refusal. */
  readonly bytes: number;
  readonly xml: XmlPart | PreviewRefusal;
  /** Read models built from the part, by reader name: built once for each part. */
  readonly derived: Map<string, unknown>;
  /** The pass that read the entry last, 0 outside a pass. */
  pass?: number;
}

/** The bounded decode of preview parts for one owner. */
export class DrawingPreviewCache {
  readonly limits: DrawingPreviewLimits;
  readonly #entries = new Map<PackagePart, Entry>();
  /** Refusals by part, held weakly: a record never keeps its part alive. */
  #refusals = new WeakMap<PackagePart, PreviewRefusal>();
  #retained = 0;
  #work: Partial<DrawingPreviewWork> = typeof __XLSX_SHIPPING__ === 'undefined' ? zeroWork() : {};
  #disposed = false;
  /** The current preview pass, 0 before the first one (`beginPass`). */
  #pass = 0;

  /**
   * A cache with `limits` over the defaults. A limit that is not a nonnegative integer is
   * refused: the limits bound memory and work, so a wrong one must not pass silently.
   */
  constructor(limits: Partial<DrawingPreviewLimits> = {}) {
    for (const [name, value] of Object.entries(limits))
      if (!Number.isSafeInteger(value) || (value as number) < 0)
        throw new RangeError(`drawing preview limit ${name} must be a nonnegative integer`);
    this.limits = Object.freeze({ ...DRAWING_PREVIEW_LIMITS, ...limits });
  }

  /** A copy of the work counters. Empty in a shipped build. */
  work(): Readonly<DrawingPreviewWork> {
    return Object.freeze({ ...this.#work }) as DrawingPreviewWork;
  }

  /** Set every work counter to 0. The entries stay. */
  resetWork(): void {
    if (typeof __XLSX_SHIPPING__ === 'undefined') this.#work = zeroWork();
  }

  /**
   * @internal Add to a work counter. Call it only behind the build guard, as the header of this
   * file shows, so that a shipped build holds no counter name.
   */
  count(counter: keyof DrawingPreviewWork, units = 1): void {
    this.#work[counter] = (this.#work[counter] ?? 0) + units;
  }

  /**
   * Start a preview pass: the entries that the pass reads are not evicted for a later read of
   * the same pass. A frame of the editor is one pass.
   */
  beginPass(): void {
    this.#pass += 1;
  }

  /** The cost, in bytes, of the entries that the cache holds now. */
  retainedBytes(): number {
    return this.#retained;
  }

  /** The number of parts that the cache holds now. */
  size(): number {
    return this.#entries.size;
  }

  /**
   * The parsed tree of a part, or the refusal. A part that the package reader parsed is used as
   * it is, once its measure is within the limits. A part kept as bytes is decoded once, within
   * the limits, and kept while the retention limits allow.
   */
  xml(part: PackagePart): XmlPart | PreviewRefusal {
    return this.#entry(part).xml;
  }

  /**
   * A read model of a part, built once by `build` and kept with the part. `name` keys the
   * reader, so two readers of one part keep two models.
   */
  derived<T>(part: PackagePart, name: string, build: (xml: XmlPart) => T): T | PreviewRefusal {
    const entry = this.#entry(part);
    if (isRefusal(entry.xml)) return entry.xml;
    if (entry.derived.has(name)) return entry.derived.get(name) as T;
    if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('modelsBuilt');
    const out = build(entry.xml);
    entry.derived.set(name, out);
    return out;
  }

  /** Drop the entries of parts that `pkg` does not hold, by identity. */
  prune(pkg: XlsxPackage): void {
    for (const [part, entry] of this.#entries)
      if (pkg.parts.get(part.partName) !== part) this.#drop(part, entry);
  }

  /** Release every entry. A later read decodes again. */
  dispose(): void {
    this.#disposed = true;
    this.#entries.clear();
    this.#refusals = new WeakMap();
    this.#retained = 0;
  }

  #drop(part: PackagePart, entry: Entry): void {
    this.#entries.delete(part);
    this.#retained -= entry.bytes;
  }

  #entry(part: PackagePart): Entry {
    const hit = this.#entries.get(part);
    if (hit) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('cacheHits');
      // Map order is the eviction order: a read moves the entry to the end.
      this.#entries.delete(part);
      this.#entries.set(part, hit);
      hit.pass = this.#pass;
      return hit;
    }
    const known = this.#refusals.get(part);
    if (known) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('cacheHits');
      return { bytes: 0, xml: known, derived: new Map() };
    }
    const entry = this.#decode(part);
    if (isRefusal(entry.xml)) {
      if (!this.#disposed) this.#refusals.set(part, entry.xml);
      return entry;
    }
    // An entry that alone passes a retention limit is read and not kept.
    if (
      this.#disposed ||
      this.limits.maxEntries === 0 ||
      entry.bytes > this.limits.maxRetainedBytes
    ) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('notRetained');
      return entry;
    }
    const { maxRetainedBytes, maxEntries } = this.limits;
    const fits = (bytes: number, size: number) =>
      bytes + entry.bytes <= maxRetainedBytes && size + 1 <= maxEntries;
    // The entries that must go, oldest first. An entry that the current pass read stays, and
    // the new part is then not kept: map order is the read order, so every later entry is of
    // the current pass too.
    let bytes = this.#retained;
    let size = this.#entries.size;
    const evicted: [PackagePart, Entry][] = [];
    for (const [old, e] of this.#entries) {
      if (fits(bytes, size)) break;
      if (this.#pass !== 0 && e.pass === this.#pass) break;
      evicted.push([old, e]);
      bytes -= e.bytes;
      size -= 1;
    }
    if (!fits(bytes, size)) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('notRetained');
      return entry;
    }
    for (const [old, e] of evicted) {
      this.#drop(old, e);
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('evictions');
    }
    entry.pass = this.#pass;
    this.#entries.set(part, entry);
    this.#retained += entry.bytes;
    return entry;
  }

  #decode(part: PackagePart): Entry {
    const refuse = (reason: PreviewRefusalReason): Entry => {
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('refusedParts');
      return { bytes: 0, xml: refused(reason, part.partName), derived: new Map() };
    };
    if (part.kind === 'xml') {
      const max = Math.min(this.limits.maxPartBytes, XML_HARD_MAX_BYTES);
      const bytes = measureTree(part.xml.root, this.limits.maxElements, max);
      if (typeof __XLSX_SHIPPING__ === 'undefined') this.count('measuredTrees');
      if (bytes === undefined) return refuse('too-large');
      return { bytes, xml: part.xml, derived: new Map() };
    }
    const size = part.bytes.byteLength;
    if (size > this.limits.maxPartBytes || size > XML_HARD_MAX_BYTES) return refuse('too-large');
    if (typeof __XLSX_SHIPPING__ === 'undefined') {
      this.count('decodedObjects');
      this.count('decodedBytes', size);
    }
    const tree = parseXmlPart(part.partName, decodeXml(part.bytes), {
      maxBytes: Math.min(this.limits.maxPartBytes, XML_HARD_MAX_BYTES),
      maxElements: this.limits.maxElements,
    });
    if (!tree.ok) return refuse('malformed');
    return { bytes: size, xml: tree.part, derived: new Map() };
  }
}
