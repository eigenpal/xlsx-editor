/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The view page codec (server task 2.2; design section 2, item 6: "Send ordered, byte-limited
 * pages with generation, revision, run ID, sequence and a completion marker"). The worker writes
 * one page per read with `PageWriter`, which charges the exact encoded size of each cell before it
 * appends it. The supervisor decodes the page against the query that it sent before it releases
 * the reply, so no unchecked byte reaches a host.
 *
 * Header, 48 bytes including the trailing 8-byte writer token: magic, version, status (0 ok, else 1 + index in `VIEW_REFUSALS`), flags
 * (bit 0: a next cursor follows), reserved, revision, generation, sheet, sequence, cell count,
 * next row, next column, reserved. The generation of an ok page is the generation of its query.
 * Each cell, 12 bytes and its value: row, column, kind, flags (bit 0 formula, bit 1 stale, bit 2
 * array output or bit 3 report output), origin (1 stored, 2 proven), reserved. A proven cell is a
 * formula cell that is not stale and not output of a range, so it holds a value of the result
 * generation of the page. A number is a float64, a boolean one byte, a text kind (string, error,
 * date) a u32 length and UTF-8 text, `too-large` a u32 UTF-16 code unit count, and `none` and
 * `unknown` nothing. A cell takes at most 24 bytes beside its text, and the header
 * at most 64, so a reader page within those estimates always fits its byte bound.
 *
 * Continuation: `next` is the first position that the page did not examine. It comes after the
 * start of the page and after its last cell, inside the area, so every read advances and no
 * value is lost or repeated. A page can hold no cell and still advance, when the reader stopped
 * on its visit budget.
 */
import {
  type CellArea,
  NO_GENERATION,
  WORKBOOK_PROTOCOL_VERSION as VERSION,
  VIEW_MAX_SEQUENCE,
  VIEW_MAX_TEXT_BYTES,
  VIEW_REFUSALS,
  type ViewCell,
  type ViewCursor,
  type ViewPage,
  type ViewQuery,
  type ViewRefusal,
  type ViewValue,
  inArea,
  isRevision,
  isU32,
  isViewQuery,
  validPublication,
  order,
  startOf,
} from './protocol';

const MAGIC_PAGE = 0x5857_5031; // "XWP1"
export const VIEW_PAGE_HEADER_BYTES = 48;
const CELL_HEAD_BYTES = 12;
const ORIGIN_STORED = 1;
const ORIGIN_PROVEN = 2;

const KINDS = [
  'number',
  'string',
  'boolean',
  'error',
  'date',
  'none',
  'unknown',
  'too-large',
] as const;
const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

/** A lone surrogate has no UTF-8 form: the reader gives `unknown` for such a text. */
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
const isText = (v: unknown): v is string =>
  typeof v === 'string' && v.length <= VIEW_MAX_TEXT_BYTES && !LONE_SURROGATE.test(v);

/** A well-formed cell: its value is valid for its kind. Position not checked. */
export function isViewCell(cell: unknown): cell is ViewCell {
  if (cell === null || typeof cell !== 'object') return false;
  const c = cell as ViewCell;
  if (!isU32(c.row) || !isU32(c.col) || typeof c.formula !== 'boolean') return false;
  if (typeof c.stale !== 'boolean' || (c.origin !== 'stored' && c.origin !== 'proven'))
    return false;
  if (c.derived !== undefined && c.derived !== 'array' && c.derived !== 'report') return false;
  if (c.derived === 'array' && c.formula) return false;
  // A proven value is a current result of a formula cell: never stale, never range output, and
  // never a stored date or a missing cache.
  if (c.origin === 'proven' && (!c.formula || c.stale || c.derived !== undefined)) return false;
  const v = c.value as ViewValue | null;
  if (v === null || typeof v !== 'object') return false;
  switch (v.kind) {
    case 'number':
      return typeof v.value === 'number' && Number.isFinite(v.value);
    case 'string':
    case 'error':
      return isText(v.value);
    case 'date':
      return c.origin === 'stored' && isText(v.value);
    case 'boolean':
      return typeof v.value === 'boolean';
    case 'none':
      // Only a formula can lack its cached value.
      return c.formula && c.stale && c.origin === 'stored';
    case 'unknown':
      return true;
    case 'too-large':
      // One UTF-16 code unit needs at most three UTF-8 bytes. Do not scan overlong text.
      return isU32(v.codeUnits) && v.codeUnits * 3 > VIEW_MAX_TEXT_BYTES;
    default:
      return false;
  }
}

interface Part {
  readonly cell: ViewCell;
  readonly text: Uint8Array | null;
}

/** Builds one page within `maxBytes`. Use once. */
export class PageWriter {
  readonly #query: ViewQuery;
  readonly #maxBytes: number;
  readonly #parts: Part[] = [];
  #bytes = VIEW_PAGE_HEADER_BYTES;

  constructor(query: ViewQuery, maxBytes: number) {
    if (!isViewQuery(query) || !isU32(maxBytes) || maxBytes < VIEW_PAGE_HEADER_BYTES)
      throw new RangeError('page writer');
    this.#query = query;
    this.#maxBytes = maxBytes;
  }

  get count(): number {
    return this.#parts.length;
  }

  /** The last cell, or null. */
  get last(): ViewCell | null {
    return this.#parts[this.#parts.length - 1]?.cell ?? null;
  }

  /**
   * Appends a cell if it fits `maxCells` and the byte bound. Throws for a cell out of order,
   * outside the area, before the start or malformed: a reader fault, never file data.
   */
  add(cell: ViewCell): boolean {
    const q = this.#query;
    if (!isViewCell(cell) || !inArea(q.area, cell.row, cell.col)) throw new RangeError('cell');
    // A proven value belongs to a result generation: a page of none holds no proven cell.
    if (cell.origin === 'proven' && q.generation === NO_GENERATION)
      throw new RangeError('proven cell without a generation');
    const prev = this.last;
    const start = startOf(q);
    if (prev === null && order(cell.row, cell.col, start.row, start.col) < 0)
      throw new RangeError('cell before start');
    if (prev !== null && order(cell.row, cell.col, prev.row, prev.col) <= 0)
      throw new RangeError('cell order');
    if (this.#parts.length >= q.maxCells) return false;
    const v = cell.value;
    const text = 'value' in v && typeof v.value === 'string' ? encoder.encode(v.value) : null;
    if (text !== null && text.length > VIEW_MAX_TEXT_BYTES) throw new RangeError('text');
    const size = CELL_HEAD_BYTES + valueBytes(v, text);
    if (this.#bytes + size > this.#maxBytes) return false;
    this.#bytes += size;
    this.#parts.push({ cell, text });
    return true;
  }

  /**
   * Encodes the page. `next`: the first position not examined, or null when the area is done.
   * Throws for a cursor that does not advance past the start and the last cell.
   */
  finish(next: { readonly row: number; readonly col: number } | null): Uint8Array {
    const q = this.#query;
    const sequence = q.after === null ? 0 : q.after.sequence;
    if (next !== null && !validNext(q, this.last, next.row, next.col, sequence))
      throw new RangeError('next');
    const out = new Uint8Array(this.#bytes);
    const view = new DataView(out.buffer);
    header(
      view,
      0,
      next !== null ? 1 : 0,
      q.revision,
      q.generation,
      q.sheet,
      sequence,
      this.#parts.length,
      q.writerToken
    );
    if (next !== null) {
      view.setUint32(28, next.row);
      view.setUint32(32, next.col);
    }
    let at = VIEW_PAGE_HEADER_BYTES;
    for (const part of this.#parts) at = putCell(view, out, at, part);
    return out;
  }
}

/** A cursor advances: inside the area, after the start, after the last cell, sequence bounded. */
function validNext(
  q: ViewQuery,
  last: ViewCell | null,
  row: number,
  col: number,
  sequence: number
): boolean {
  const start = startOf(q);
  return (
    isU32(row) &&
    isU32(col) &&
    inArea(q.area, row, col) &&
    order(row, col, start.row, start.col) > 0 &&
    (last === null || order(row, col, last.row, last.col) > 0) &&
    sequence + 1 <= VIEW_MAX_SEQUENCE
  );
}

/**
 * A typed refusal page. `revision` and `generation`: the worker's loaded ones for `stale-revision`
 * (both) and `stale-generation` (the generation), else the query's.
 */
export function encodeViewRefusal(
  refusal: ViewRefusal,
  revision: number,
  sheet: number,
  generation: number = NO_GENERATION,
  writerToken?: number
): Uint8Array {
  const index = VIEW_REFUSALS.indexOf(refusal);
  if (
    index < 0 ||
    !isRevision(revision) ||
    !isU32(sheet) ||
    !validPublication(generation, writerToken)
  )
    throw new RangeError('refusal');
  const out = new Uint8Array(VIEW_PAGE_HEADER_BYTES);
  header(new DataView(out.buffer), index + 1, 0, revision, generation, sheet, 0, 0, writerToken);
  return out;
}

/**
 * Decodes a page against its query: exact length, order, area, start, count, sequence, revision,
 * generation, sheet and cursor. Returns `undefined` on any fault.
 */
export function decodeViewPage(bytes: Uint8Array, query: ViewQuery): ViewPage | undefined {
  if (!(bytes instanceof Uint8Array) || !isViewQuery(query)) return undefined;
  if (bytes.length < VIEW_PAGE_HEADER_BYTES) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== MAGIC_PAGE || view.getUint8(4) !== VERSION) return undefined;
  const status = view.getUint8(5);
  const flags = view.getUint8(6);
  if (view.getUint8(7) !== 0 || view.getUint32(36) !== 0 || flags > 1) return undefined;
  const revision = view.getUint32(8);
  const sheet = view.getUint32(16);
  const sequence = view.getUint32(20);
  const count = view.getUint32(24);
  const nextRow = view.getUint32(28);
  const nextCol = view.getUint32(32);
  const generation = view.getUint32(12);
  const writerToken = Number(view.getBigUint64(40)) || undefined;
  if (!validPublication(generation, writerToken)) return undefined;
  const owner = writerToken ? { writerToken } : {};
  const same = generation === query.generation && writerToken === query.writerToken;
  if (!isRevision(revision) || sheet !== query.sheet) return undefined;
  if (status !== 0) {
    const refusal = VIEW_REFUSALS[status - 1];
    if (refusal === undefined || flags !== 0 || sequence !== 0 || count !== 0) return undefined;
    if (nextRow !== 0 || nextCol !== 0 || bytes.length !== VIEW_PAGE_HEADER_BYTES) return undefined;
    // Only a stale revision may name another revision: the one that the worker holds. A stale
    // revision or a stale generation may name another generation; a stale generation names
    // another one, of the revision of the query.
    if (refusal !== 'stale-revision' && revision !== query.revision) return undefined;
    if (refusal === 'stale-generation' && same) return undefined;
    if (refusal !== 'stale-revision' && refusal !== 'stale-generation') if (!same) return undefined;
    return Object.freeze(
      refusal === 'stale-generation'
        ? { ok: false, refusal, revision, generation, ...owner }
        : { ok: false, refusal, revision }
    );
  }
  const expected = query.after === null ? 0 : query.after.sequence;
  if (revision !== query.revision || !same) return undefined;
  if (sequence !== expected || count > query.maxCells) return undefined;
  const cells: ViewCell[] = [];
  let at = VIEW_PAGE_HEADER_BYTES;
  const start = startOf(query);
  for (let i = 0; i < count; i++) {
    const read = readCell(view, bytes, at);
    if (read === undefined) return undefined;
    const { cell } = read;
    const prev = cells[cells.length - 1] ?? null;
    if (!inArea(query.area, cell.row, cell.col)) return undefined;
    if (cell.origin === 'proven' && generation === NO_GENERATION) return undefined;
    if (
      prev === null
        ? order(cell.row, cell.col, start.row, start.col) < 0
        : order(cell.row, cell.col, prev.row, prev.col) <= 0
    )
      return undefined;
    cells.push(cell);
    at = read.end;
  }
  if (at !== bytes.length) return undefined;
  let next: ViewCursor | null = null;
  if (flags === 1) {
    if (!validNext(query, cells[cells.length - 1] ?? null, nextRow, nextCol, sequence))
      return undefined;
    next = Object.freeze({
      ...owner,
      revision,
      generation,
      sheet,
      area: query.area as CellArea,
      row: nextRow,
      col: nextCol,
      sequence: sequence + 1,
    });
  } else if (nextRow !== 0 || nextCol !== 0) return undefined;
  return Object.freeze({
    ok: true,
    ...owner,
    revision,
    generation,
    sheet,
    sequence,
    cells: Object.freeze(cells),
    next,
  });
}

// ---- Layout helpers -----------------------------------------------------------------------------

function header(
  view: DataView,
  status: number,
  flags: number,
  revision: number,
  generation: number,
  sheet: number,
  sequence: number,
  count: number,
  writerToken?: number
): void {
  view.setUint32(0, MAGIC_PAGE);
  view.setUint8(4, VERSION);
  view.setUint8(5, status);
  view.setUint8(6, flags);
  view.setUint32(8, revision);
  view.setUint32(12, generation);
  view.setUint32(16, sheet);
  view.setUint32(20, sequence);
  view.setUint32(24, count);
  view.setBigUint64(40, BigInt(writerToken ?? 0));
}

function valueBytes(v: ViewValue, text: Uint8Array | null): number {
  switch (v.kind) {
    case 'number':
      return 8;
    case 'boolean':
      return 1;
    case 'too-large':
      return 4;
    case 'none':
    case 'unknown':
      return 0;
    default:
      return 4 + (text?.length ?? 0);
  }
}

function putCell(view: DataView, out: Uint8Array, at: number, part: Part): number {
  const { cell, text } = part;
  const v = cell.value;
  view.setUint32(at, cell.row);
  view.setUint32(at + 4, cell.col);
  view.setUint8(at + 8, KINDS.indexOf(v.kind) + 1);
  const output = cell.derived === 'array' ? 4 : cell.derived === 'report' ? 8 : 0;
  view.setUint8(at + 9, (cell.formula ? 1 : 0) | (cell.stale ? 2 : 0) | output);
  view.setUint8(at + 10, cell.origin === 'proven' ? ORIGIN_PROVEN : ORIGIN_STORED);
  let p = at + CELL_HEAD_BYTES;
  if (v.kind === 'number') {
    view.setFloat64(p, v.value);
    p += 8;
  } else if (v.kind === 'boolean') {
    view.setUint8(p++, v.value ? 1 : 0);
  } else if (v.kind === 'too-large') {
    view.setUint32(p, v.codeUnits);
    p += 4;
  } else if (text !== null) {
    view.setUint32(p, text.length);
    out.set(text, p + 4);
    p += 4 + text.length;
  }
  return p;
}

function readCell(
  view: DataView,
  bytes: Uint8Array,
  at: number
): { readonly cell: ViewCell; readonly end: number } | undefined {
  if (at + CELL_HEAD_BYTES > bytes.length) return undefined;
  const row = view.getUint32(at);
  const col = view.getUint32(at + 4);
  const kind = KINDS[view.getUint8(at + 8) - 1];
  const flags = view.getUint8(at + 9);
  const originByte = view.getUint8(at + 10);
  if (kind === undefined || flags >= 12) return undefined;
  if (originByte !== ORIGIN_STORED && originByte !== ORIGIN_PROVEN) return undefined;
  if (view.getUint8(at + 11) !== 0) return undefined;
  let p = at + CELL_HEAD_BYTES;
  let value: ViewValue;
  switch (kind) {
    case 'number': {
      if (p + 8 > bytes.length) return undefined;
      value = { kind, value: view.getFloat64(p) };
      p += 8;
      break;
    }
    case 'boolean': {
      if (p + 1 > bytes.length) return undefined;
      const b = view.getUint8(p++);
      if (b > 1) return undefined;
      value = { kind, value: b === 1 };
      break;
    }
    case 'too-large': {
      if (p + 4 > bytes.length) return undefined;
      value = { kind, codeUnits: view.getUint32(p) };
      p += 4;
      break;
    }
    case 'none':
    case 'unknown':
      value = { kind };
      break;
    default: {
      if (p + 4 > bytes.length) return undefined;
      const n = view.getUint32(p);
      if (n > VIEW_MAX_TEXT_BYTES || p + 4 + n > bytes.length) return undefined;
      let text: string;
      try {
        text = decoder.decode(bytes.subarray(p + 4, p + 4 + n));
      } catch {
        return undefined;
      }
      value = { kind, value: text };
      p += 4 + n;
    }
  }
  const cell: ViewCell = {
    row,
    col,
    value: Object.freeze(value),
    ...((flags & 4) !== 0
      ? { derived: 'array' as const }
      : (flags & 8) !== 0
        ? { derived: 'report' as const }
        : {}),
    formula: (flags & 1) === 1,
    stale: (flags & 2) === 2,
    origin: originByte === ORIGIN_PROVEN ? ('proven' as const) : ('stored' as const),
  };
  return isViewCell(cell) ? { cell: Object.freeze(cell), end: p } : undefined;
}
