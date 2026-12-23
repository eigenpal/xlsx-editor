/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The workbook protocol between the supervisor and the worker for open and bounded reads
 * (server task 2.2; design section 2, items 1 and 6). Each body has one fixed binary layout with
 * exact lengths and bounds. A decoder never allocates from a declared size and returns
 * `undefined` on any fault. There is no generic call: the supervisor encodes each body from typed
 * fields, so a client never sends bytes that the worker runs.
 *
 * A value is the stored value of `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4; `ST_CellType`,
 * 18.18.11), or a proven result. A formula cell (`x:f`, `CT_CellFormula`, 18.3.1.40) shows its
 * cached `x:v` (18.3.1.96, `ST_Xstring`): "the last calculated result of the formula", an imported
 * cache with origin `stored`, never a proven result. A formula with no cached value is `none`,
 * never a blank. Version 3 adds origin `proven`: a result of the published result generation of
 * the same revision (server task 2.4), which only a writer session reads and never an open. Each
 * query, cursor and page names its revision and its result generation (0: no result layer); a
 * query of another generation is refused as `stale-generation`, with the generation that the
 * worker holds. Stale flags come from `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, 18.2.2) and
 * `x:sheetCalcPr/@fullCalcOnLoad` (`CT_SheetCalcPr`, 18.3.1.79), or from a committed edit since the
 * package was read. A date (`t="d"`) is its stored ISO 8601 text. A text longer than
 * `VIEW_MAX_TEXT_BYTES` is `too-large` with its length, never cut.
 *
 * Version 4 adds the calculation mode of the workbook (`x:calcPr/@calcMode`, `ST_CalcMode`,
 * 18.18.4) to the open summary. The frame, the query and the page keep the layouts of version 3.
 * The mode is a fact of the file: it starts no calculation and approves none.
 *
 * All layouts are big-endian. The worker and supervisor share only the types of the read counts
 * and of the calculation mode.
 */

import type { PackageReadCounts } from '@xlsx-editor.dev/core/store';
import type { CalcMode } from '../workbook-source/calc-mode';

export const WORKBOOK_PROTOCOL_VERSION = 4;
/** The logical edit revision of a workbook after open. Residency accepts only positive ones. */
export const OPEN_REVISION = 1;
/** The result generation of a read with no result layer: an open, or a revision with no proof. */
export const NO_GENERATION = 0;

/** Application grid bounds, 0-based exclusive (1,048,576 rows and 16,384 columns). */
export const GRID_ROWS = 1_048_576;
export const GRID_COLS = 16_384;
/** Sheet ordinals on the wire. A reader with more sheets refuses at open. */
export const MAX_SHEETS = 65_535;
export const VIEW_MAX_CELLS = 4_096;
/** The longest text of one value, in UTF-8 bytes. A longer one is `too-large`. */
export const VIEW_MAX_TEXT_BYTES = 64 * 1024;
/** Pages of one read. The counter never wraps. */
export const VIEW_MAX_SEQUENCE = 0xffff_fffe;

const U32_MAX = 0xffff_ffff;
const TWO_32 = 0x1_0000_0000;
const HI_MAX = 0x1f_ffff;

const MAGIC_FRAME = 0x5857_4231; // "XWB1"
const MAGIC_SUMMARY = 0x5857_5331; // "XWS1"
const MAGIC_QUERY = 0x5857_5131; // "XWQ1"

// ---- Types -------------------------------------------------------------------------------------

/** The host's input. Read once. `declaredBytes` is checked first and never sizes an allocation. */
export interface WorkbookInput {
  readonly declaredBytes: number;
  readonly chunks: AsyncIterable<Uint8Array>;
}

/** What the worker read at open. Numbers and flags only. */
export interface OpenSummary {
  readonly revision: number;
  readonly generation: typeof NO_GENERATION;
  readonly sheets: number;
  /** Known in constant work, or `null`: open never scans the workbook to count formulas. */
  readonly formulaCells: number | null;
  /** `x:calcPr/@fullCalcOnLoad` (18.2.2). */
  readonly workbookStale: boolean;
  /** Sheets with a full calculation request, from x:calcPr (18.2.2) or x:sheetCalcPr
   * (18.3.1.79), including sheets without formula cells. */
  readonly staleSheets: number;
  /**
   * `x:calcPr/@calcMode` (18.2.2) at this revision; `auto`, its default, when the file has none.
   * `null` when the file does not state one mode: the visible values disagree, one is not an
   * `ST_CalcMode` (18.18.4), or an `x:calcPr` is in a markup-compatibility branch. The worker
   * refuses each calculation of such a workbook.
   */
  readonly calcMode: CalcMode | null;
  /** Always 0: open never evaluates. A decoder refuses any other value. */
  readonly evaluations: 0;
}

/** A rectangle of 0-based rows and columns, both ends inclusive. */
export interface CellArea {
  readonly r0: number;
  readonly c0: number;
  readonly r1: number;
  readonly c1: number;
}

/**
 * The exact continuation of a read: the first row-major position inside the area that the
 * previous page did not examine. A read from it has no gap and no repeat. Valid only for the same
 * revision, generation, sheet and area. `sequence` counts the pages already returned.
 */
export interface ViewCursor {
  /** The writer lease of a calculated page. Absent for stored values. */
  readonly writerToken?: number;
  readonly revision: number;
  /** The result generation of the pages: 0 for none. */
  readonly generation: number;
  readonly sheet: number;
  readonly area: CellArea;
  readonly row: number;
  readonly col: number;
  readonly sequence: number;
}

/** The only fields that a client chooses for a read. */
export interface ViewQuery {
  /** A replacement worker can start its own result sequence at one. */
  readonly writerToken?: number;
  readonly revision: number;
  /** The result generation that the reader serves for `revision`: 0 for none. */
  readonly generation: number;
  /** The 0-based sheet ordinal of the workbook, never a name. */
  readonly sheet: number;
  readonly area: CellArea;
  readonly maxCells: number;
  readonly after: ViewCursor | null;
}

/** A stored value. Text kinds carry the text as stored, at most `VIEW_MAX_TEXT_BYTES`. */
export type ViewValue =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly value: string }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error'; readonly value: string }
  /** `t="d"`: the ISO 8601 text as stored. */
  | { readonly kind: 'date'; readonly value: string }
  /** A formula with no cached value. Only on a formula cell. */
  | { readonly kind: 'none' }
  /** A value that the reader cannot read. */
  | { readonly kind: 'unknown' }
  /** A text longer than `VIEW_MAX_TEXT_BYTES`, with its UTF-16 code unit count. */
  | { readonly kind: 'too-large'; readonly codeUnits: number };

/**
 * One listed cell. The page states derive from it: `unknown` (value unknown), `proven` (a result
 * of the result generation of the page: a formula cell, never stale, never output of a range),
 * `stale` (a flag of the file or a committed edit marks it), else `stored`.
 */
export interface ViewCell {
  readonly row: number;
  readonly col: number;
  readonly value: ViewValue;
  readonly formula: boolean;
  readonly stale: boolean;
  readonly origin: 'stored' | 'proven';
  /** Output owned by an array or data table (x:f, CT_CellFormula, 18.3.1.40), or by a
   * pivot table (x:location, CT_Location, 18.10.1.49). See ECMA-376 Part 1. */
  readonly derived?: 'array' | 'report';
}

export const VIEW_REFUSALS = [
  'no-workbook',
  'stale-revision',
  'stale-cursor',
  'unknown-sheet',
  'bad-area',
  /** The first cell of the page does not fit the reply budget: a caller may retry with more. */
  'page-too-small',
  'unavailable-sheet',
  /** The query names another result generation than the one the worker serves for its revision. */
  'stale-generation',
] as const;
export type ViewRefusal = (typeof VIEW_REFUSALS)[number];

export type ViewPage =
  | {
      readonly ok: true;
      readonly revision: number;
      readonly generation: number;
      readonly writerToken?: number;
      readonly sheet: number;
      readonly sequence: number;
      /** Strictly row-major, inside the area, at or after the start of the page. */
      readonly cells: readonly ViewCell[];
      /** `null`: the area is complete. */
      readonly next: ViewCursor | null;
    }
  | {
      readonly ok: false;
      readonly refusal: ViewRefusal;
      /** The query's revision, or the worker's for `stale-revision`. */
      readonly revision: number;
      /** Only for `stale-generation`: the generation that the worker serves for the revision. */
      readonly generation?: number;
      readonly writerToken?: number;
    };

// ---- Shared checks ------------------------------------------------------------------------------

export const isU32 = (v: unknown): v is number =>
  typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= U32_MAX;
export const isRevision = (v: unknown): v is number => isU32(v) && v > 0;

export function isArea(a: unknown): a is CellArea {
  if (a === null || typeof a !== 'object') return false;
  const { r0, c0, r1, c1 } = a as CellArea;
  return (
    isU32(r0) &&
    isU32(c0) &&
    isU32(r1) &&
    isU32(c1) &&
    r0 <= r1 &&
    c0 <= c1 &&
    r1 < GRID_ROWS &&
    c1 < GRID_COLS
  );
}

export const inArea = (a: CellArea, row: number, col: number): boolean =>
  row >= a.r0 && row <= a.r1 && col >= a.c0 && col <= a.c1;

/** Row-major order: negative when (r1, c1) comes first. */
export const order = (r1: number, c1: number, r2: number, c2: number): number =>
  r1 === r2 ? c1 - c2 : r1 - r2;

/** The first position of a page: the cursor, or the top left of the area. */
export function startOf(query: ViewQuery): { readonly row: number; readonly col: number } {
  return query.after === null
    ? { row: query.area.r0, col: query.area.c0 }
    : { row: query.after.row, col: query.after.col };
}

/** The row-major position after (row, col) inside the area, or `null` at its last cell. */
export function after(
  area: CellArea,
  row: number,
  col: number
): { readonly row: number; readonly col: number } | null {
  if (col < area.c1) return { row, col: col + 1 };
  if (row < area.r1) return { row: row + 1, col: area.c0 };
  return null;
}

const sameArea = (a: CellArea, b: CellArea): boolean =>
  a.r0 === b.r0 && a.c0 === b.c0 && a.r1 === b.r1 && a.c1 === b.c1;

// Bind a published generation to its worker lease. Stored-only pages
// have neither a sequence nor a token. The journal fences the writer
// with positive safe integers, so carry all 53 bits of its identity.
export function validPublication(generation: number, token?: number): boolean {
  return (
    isU32(generation) &&
    (generation === NO_GENERATION
      ? token === undefined
      : typeof token === 'number' && Number.isSafeInteger(token) && token > 0)
  );
}

/** Checks every field of a query, including that its cursor belongs to it. */
export function isViewQuery(q: unknown): q is ViewQuery {
  if (q === null || typeof q !== 'object') return false;
  const v = q as ViewQuery;
  if (!isRevision(v.revision) || !validPublication(v.generation, v.writerToken)) return false;
  if (!isU32(v.sheet) || v.sheet >= MAX_SHEETS || !isArea(v.area)) return false;
  if (!isU32(v.maxCells) || v.maxCells < 1 || v.maxCells > VIEW_MAX_CELLS) return false;
  const c = v.after;
  if (c === null) return true;
  if (c === undefined || typeof c !== 'object') return false;
  return (
    c.revision === v.revision &&
    c.generation === v.generation &&
    c.writerToken === v.writerToken &&
    c.sheet === v.sheet &&
    isArea(c.area) &&
    sameArea(c.area, v.area) &&
    isU32(c.row) &&
    isU32(c.col) &&
    inArea(v.area, c.row, c.col) &&
    isU32(c.sequence) &&
    c.sequence >= 1 &&
    c.sequence <= VIEW_MAX_SEQUENCE
  );
}

// ---- Open frame ---------------------------------------------------------------------------------

/**
 * The header of an open stream, 52 bytes, followed by exactly `length` package bytes:
 * magic, version, 3 reserved, revision, length (u53), SHA-256 of the package bytes.
 */
export const OPEN_FRAME_BYTES = 52;

export interface OpenFrame {
  readonly revision: number;
  readonly length: number;
  readonly sha256: Uint8Array;
}

export function encodeOpenFrame(frame: OpenFrame): Uint8Array | undefined {
  if (!isRevision(frame.revision) || !Number.isSafeInteger(frame.length) || frame.length < 1)
    return undefined;
  if (!(frame.sha256 instanceof Uint8Array) || frame.sha256.length !== 32) return undefined;
  const out = new Uint8Array(OPEN_FRAME_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC_FRAME);
  view.setUint8(4, WORKBOOK_PROTOCOL_VERSION);
  view.setUint32(8, frame.revision);
  view.setUint32(12, Math.floor(frame.length / TWO_32));
  view.setUint32(16, frame.length % TWO_32);
  out.set(frame.sha256, 20);
  return out;
}

export function decodeOpenFrame(bytes: Uint8Array): OpenFrame | undefined {
  if (!(bytes instanceof Uint8Array) || bytes.length !== OPEN_FRAME_BYTES) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== MAGIC_FRAME || view.getUint8(4) !== WORKBOOK_PROTOCOL_VERSION)
    return undefined;
  if (view.getUint8(5) !== 0 || view.getUint16(6) !== 0) return undefined;
  const revision = view.getUint32(8);
  const hi = view.getUint32(12);
  if (!isRevision(revision) || hi > HI_MAX) return undefined;
  const length = hi * TWO_32 + view.getUint32(16);
  if (length < 1) return undefined;
  return Object.freeze({ revision, length, sha256: bytes.slice(20, 52) });
}

// ---- Open summary -------------------------------------------------------------------------------

/**
 * 60 bytes: magic, version, flags (bit 0 `workbookStale`), calculation mode (its position in
 * `CALC_MODE_CODES`), 1 reserved, revision, generation, sheets, formula cells (`0xffffffff`: not known), stale sheets, evaluations and seven work counts.
 */
export const OPEN_SUMMARY_BYTES = 60;

/** The mode codes on the wire. 0: the file has no one supported mode. Any other byte is a fault. */
const CALC_MODE_CODES: readonly (CalcMode | null)[] = Object.freeze([
  null,
  'manual',
  'auto',
  'autoNoTable',
]);

// A successful open always has a complete inflation count. No status crosses
// the worker boundary. A refused package never produces an open reply.
export type OpenCounts = Omit<PackageReadCounts, 'inflation'>;

/** Private to the worker and supervisor. The host sees only OpenSummary. */
export interface OpenReply extends OpenSummary {
  readonly work: OpenCounts;
}

// Protocol v2 has one fixed field per counter. No entry or node from the package crosses here.
const COUNT_FIELDS = [
  'compressedBytes',
  'entries',
  'expandedBytes',
  'xmlParts',
  'parsedElements',
  'cells',
  'peakXmlDecodeBytes',
] as const satisfies readonly (keyof OpenCounts)[];

function validWork({ work: counts, formulaCells }: OpenReply): boolean {
  if (!counts || !COUNT_FIELDS.every((field) => isU32(counts[field]))) return false;
  const {
    compressedBytes,
    entries,
    expandedBytes,
    xmlParts,
    parsedElements,
    cells,
    peakXmlDecodeBytes,
  } = counts;
  // A workbook has a parsed content-types part and XML elements. Each typed cell
  // is one such element. Decoding can at most double the uncompressed byte count.
  return (
    compressedBytes > 0 &&
    xmlParts > 0 &&
    xmlParts <= entries &&
    xmlParts <= parsedElements &&
    cells <= parsedElements &&
    // x:f (CT_CellFormula, 18.3.1.40) belongs to one typed cell.
    (formulaCells === null || formulaCells <= cells) &&
    parsedElements <= expandedBytes &&
    peakXmlDecodeBytes > 0 &&
    peakXmlDecodeBytes % 2 === 0 &&
    peakXmlDecodeBytes <= expandedBytes * 2
  );
}

export function isOpenSummary(s: unknown): s is OpenSummary {
  if (s === null || typeof s !== 'object') return false;
  const v = s as OpenSummary;
  return (
    isRevision(v.revision) &&
    v.generation === NO_GENERATION &&
    isU32(v.sheets) &&
    v.sheets <= MAX_SHEETS &&
    (v.formulaCells === null || (isU32(v.formulaCells) && v.formulaCells < U32_MAX)) &&
    typeof v.workbookStale === 'boolean' &&
    isU32(v.staleSheets) &&
    v.staleSheets <= v.sheets &&
    // A workbook request (x:calcPr, CT_CalcPr, 18.2.2) covers all sheets,
    // including those without a local x:sheetCalcPr (CT_SheetCalcPr, 18.3.1.79).
    (!v.workbookStale || v.staleSheets === v.sheets) &&
    CALC_MODE_CODES.includes(v.calcMode) &&
    v.evaluations === 0
  );
}

export function encodeOpenSummary(s: OpenReply): Uint8Array | undefined {
  if (!isOpenSummary(s) || !validWork(s)) return undefined;
  const out = new Uint8Array(OPEN_SUMMARY_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC_SUMMARY);
  view.setUint8(4, WORKBOOK_PROTOCOL_VERSION);
  view.setUint8(5, s.workbookStale ? 1 : 0);
  view.setUint8(6, CALC_MODE_CODES.indexOf(s.calcMode));
  view.setUint32(8, s.revision);
  view.setUint32(12, s.generation);
  view.setUint32(16, s.sheets);
  view.setUint32(20, s.formulaCells ?? U32_MAX);
  view.setUint32(24, s.staleSheets);
  view.setUint32(28, s.evaluations);
  COUNT_FIELDS.forEach((field, i) => view.setUint32(32 + 4 * i, s.work[field]));
  return out;
}

export function decodeOpenSummary(bytes: Uint8Array): OpenReply | undefined {
  if (!(bytes instanceof Uint8Array) || bytes.length !== OPEN_SUMMARY_BYTES) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== MAGIC_SUMMARY || view.getUint8(4) !== WORKBOOK_PROTOCOL_VERSION)
    return undefined;
  const flags = view.getUint8(5);
  const calcMode = CALC_MODE_CODES[view.getUint8(6)];
  if (flags > 1 || calcMode === undefined || view.getUint8(7) !== 0) return undefined;
  const summary = {
    revision: view.getUint32(8),
    generation: view.getUint32(12),
    sheets: view.getUint32(16),
    formulaCells: view.getUint32(20) === U32_MAX ? null : view.getUint32(20),
    workbookStale: flags === 1,
    staleSheets: view.getUint32(24),
    calcMode,
    evaluations: view.getUint32(28),
    work: Object.freeze({
      compressedBytes: view.getUint32(32),
      entries: view.getUint32(36),
      expandedBytes: view.getUint32(40),
      xmlParts: view.getUint32(44),
      parsedElements: view.getUint32(48),
      cells: view.getUint32(52),
      peakXmlDecodeBytes: view.getUint32(56),
    }),
  };
  return isOpenSummary(summary) && validWork(summary) ? Object.freeze(summary) : undefined;
}

// ---- View query ---------------------------------------------------------------------------------

/**
 * 60 bytes: magic, version, flags (bit 0: a cursor follows), 2 reserved, revision, generation,
 * sheet, r0, c0, r1, c1, max cells, cursor row, column, sequence, and the 8-byte writer token. Without a cursor
 * its three fields are 0. A cursor repeats the query's revision, generation, sheet and area, so
 * the layout carries them once.
 */
export const VIEW_QUERY_BYTES = 60;

export function encodeViewQuery(q: ViewQuery): Uint8Array | undefined {
  if (!isViewQuery(q)) return undefined;
  const out = new Uint8Array(VIEW_QUERY_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC_QUERY);
  view.setUint8(4, WORKBOOK_PROTOCOL_VERSION);
  view.setUint8(5, q.after === null ? 0 : 1);
  view.setUint32(8, q.revision);
  view.setUint32(12, q.generation);
  view.setUint32(16, q.sheet);
  view.setUint32(20, q.area.r0);
  view.setUint32(24, q.area.c0);
  view.setUint32(28, q.area.r1);
  view.setUint32(32, q.area.c1);
  view.setUint32(36, q.maxCells);
  view.setBigUint64(52, BigInt(q.writerToken ?? 0));
  if (q.after !== null) {
    view.setUint32(40, q.after.row);
    view.setUint32(44, q.after.col);
    view.setUint32(48, q.after.sequence);
  }
  return out;
}

export function decodeViewQuery(bytes: Uint8Array): ViewQuery | undefined {
  if (!(bytes instanceof Uint8Array) || bytes.length !== VIEW_QUERY_BYTES) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== MAGIC_QUERY || view.getUint8(4) !== WORKBOOK_PROTOCOL_VERSION)
    return undefined;
  const flags = view.getUint8(5);
  if (flags > 1 || view.getUint16(6) !== 0) return undefined;
  const revision = view.getUint32(8);
  const generation = view.getUint32(12);
  const sheet = view.getUint32(16);
  const area = Object.freeze({
    r0: view.getUint32(20),
    c0: view.getUint32(24),
    r1: view.getUint32(28),
    c1: view.getUint32(32),
  });
  const writerToken = Number(view.getBigUint64(52));
  const owner = writerToken ? { writerToken } : {};
  const cursor = [view.getUint32(40), view.getUint32(44), view.getUint32(48)];
  if (flags === 0 && cursor.some((v) => v !== 0)) return undefined;
  const query = {
    revision,
    generation,
    ...owner,
    sheet,
    area,
    maxCells: view.getUint32(36),
    after:
      flags === 0
        ? null
        : Object.freeze({
            revision,
            generation,
            ...owner,
            sheet,
            area,
            row: cursor[0] as number,
            col: cursor[1] as number,
            sequence: cursor[2] as number,
          }),
  };
  return isViewQuery(query) ? (Object.freeze(query) as ViewQuery) : undefined;
}
