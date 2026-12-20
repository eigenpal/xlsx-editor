/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The worker handlers of open and bounded reads (server task 2.2). They run inside the isolated
 * worker, behind the capsule. The workbook reader is injected: this module never imports a
 * package reader, the store or the formula engine, so open and read cannot evaluate a formula
 * (spec "Open with or without a connection": neither path calculates on open).
 *
 * - `open` takes the framed stream of the stored input (`OPEN_FRAME_BYTES` header and the exact
 *   package bytes). It checks the frame, the revision and the SHA-256 of the bytes before the
 *   reader sees them. It keeps one workbook per worker, in this closure only, never in a module
 *   global, and replies with the fixed `OpenSummary`.
 * - `view` takes one fixed `ViewQuery`. It refuses a query of another revision with a typed page.
 *   It asks the reader for one page within `maxCells` and the reply bound, then checks every cell
 *   (order, area, start, kind and value) and the cursor (inside the area, after the start and the
 *   last cell), and charges the exact encoded size of each cell before it appends it. If the
 *   exact size passes the bound first, the page ends after the last cell that fit.
 *
 * Counters are worker-local and bounded: they count, they never record a value or an address.
 */
import { createHash } from 'node:crypto';
import type { HandlerReply, WorkbookHandlerContext } from '../supervisor/capsule';
import { collectBody } from '../transport/incoming';
import {
  type CellArea,
  type OpenCounts,
  MAX_SHEETS,
  OPEN_FRAME_BYTES,
  OPEN_SUMMARY_BYTES,
  VIEW_QUERY_BYTES,
  type ViewCell,
  decodeOpenFrame,
  decodeViewQuery,
  encodeOpenSummary,
  after,
  isU32,
  startOf,
} from './protocol';
import { PageWriter, VIEW_PAGE_HEADER_BYTES, encodeViewRefusal } from './view-page';

/** What a reader reports at open, in constant work. `evaluations` must be 0, or the open fails. */
export interface ReaderFacts {
  readonly work: OpenCounts;
  readonly sheets: number;
  /** Known without a scan, or `null`. */
  readonly formulaCells: number | null;
  readonly workbookStale: boolean;
  readonly staleSheets: number;
  readonly evaluations: number;
}

/**
 * One page of a reader. `cells`: listed cells in row-major order, inside the area, from the start.
 * `next`: the first position that the reader did not examine, or `null` when the area is done.
 * A page may list no cell and still name `next`, when the reader stopped on its visit budget.
 */
export interface ReaderPage {
  readonly cells: readonly ViewCell[];
  readonly next: { readonly row: number; readonly col: number } | null;
}

/** One opened workbook at one revision. Worker-local. Never sent. */
export interface ReadableWorkbook {
  readonly revision: number;
  facts(): ReaderFacts;
  /**
   * At most `maxCells` cells of one sheet inside `area`, from `from` inclusive, within `maxBytes`
   * by the reader's estimate (at most 64 bytes of header and 24 bytes per cell beside its text).
   * Never iterates empty positions without a visit budget.
   */
  cells(
    sheet: number,
    area: CellArea,
    from: { readonly row: number; readonly col: number },
    maxCells: number,
    maxBytes: number
  ): ReaderPage | 'unknown-sheet' | 'unavailable-sheet' | 'page-too-small';
}

export type ReaderOpen =
  | { readonly ok: true; readonly workbook: ReadableWorkbook }
  | {
      readonly ok: false;
      readonly refusal: 'unreadable-package' | 'no-workbook' | 'ambiguous-workbook' | 'limit';
    };

/** The injected reader. A file problem is a typed refusal, never a throw. */
export interface WorkbookReader {
  open(bytes: Uint8Array, revision: number): ReaderOpen;
}

export interface WorkbookHandlerLimits {
  /** The largest package. At most the active region and the job channel body. */
  readonly maxInputBytes: number;
  /** The largest page. At most one edit channel page. */
  readonly maxPageBytes: number;
}

export interface WorkbookHandlerCounters {
  readonly opens: number;
  readonly openRefusals: number;
  readonly framesRejected: number;
  readonly views: number;
  readonly viewRefusals: number;
  /** Pages that advanced without a cell: the reader's visit budget ended them. */
  readonly emptyPages: number;
  /** Pages cut before the reader's end because the exact encoding passed the byte bound. */
  readonly pagesCut: number;
  readonly cellsSent: number;
  readonly pageBytes: number;
}

type HandlerContext = WorkbookHandlerContext;

export interface WorkbookHandlers {
  open(context: HandlerContext): Promise<HandlerReply>;
  view(context: HandlerContext): Promise<HandlerReply>;
  counters(): WorkbookHandlerCounters;
}

const INVALID: HandlerReply = Object.freeze({ ok: false, reason: 'invalid' });
const TOO_LARGE: HandlerReply = Object.freeze({ ok: false, reason: 'too-large' });
const ok = (bytes: Uint8Array): HandlerReply => ({ ok: true, bytes });

function validLimits(limits: WorkbookHandlerLimits): boolean {
  return (
    limits !== null &&
    typeof limits === 'object' &&
    Number.isSafeInteger(limits.maxInputBytes) &&
    limits.maxInputBytes > 0 &&
    isU32(limits.maxPageBytes) &&
    limits.maxPageBytes >= VIEW_PAGE_HEADER_BYTES
  );
}

function cancelled(): never {
  throw new Error('cancelled');
}

/** Builds the handlers for one worker. */
export function workbookHandlers(
  reader: WorkbookReader,
  limits: WorkbookHandlerLimits
): WorkbookHandlers {
  if (reader === null || typeof reader?.open !== 'function' || !validLimits(limits))
    throw new TypeError('workbook handlers');
  const maxInput = limits.maxInputBytes;
  const maxPage = limits.maxPageBytes;
  let current: ReadableWorkbook | null = null;
  /** `x:calcPr/@fullCalcOnLoad` of the open workbook: every formula of it is stale. */
  let currentStale = false;
  const c = {
    opens: 0,
    openRefusals: 0,
    framesRejected: 0,
    views: 0,
    viewRefusals: 0,
    emptyPages: 0,
    pagesCut: 0,
    cellsSent: 0,
    pageBytes: 0,
  };

  async function open(context: HandlerContext): Promise<HandlerReply> {
    c.opens++;
    // Any open, also one refused early, leaves no workbook: a later read refuses rather than
    // show an older one.
    current = null;
    if (context.limitBytes < OPEN_SUMMARY_BYTES) return TOO_LARGE;
    const read = await collectBody(context.body, maxInput + OPEN_FRAME_BYTES);
    if (context.signal.aborted) cancelled();
    if (!read.ok) return read.reason === 'body-too-large' ? TOO_LARGE : cancelled();
    const bytes = read.bytes;
    const frame =
      bytes.length > OPEN_FRAME_BYTES ? decodeOpenFrame(bytes.subarray(0, OPEN_FRAME_BYTES)) : null;
    const pkg = bytes.subarray(OPEN_FRAME_BYTES);
    if (
      frame == null ||
      frame.revision !== context.revision ||
      frame.length !== pkg.length ||
      !equalBytes(createHash('sha256').update(pkg).digest(), frame.sha256)
    ) {
      c.framesRejected++;
      return INVALID;
    }
    const opened = reader.open(pkg, frame.revision);
    if (!opened.ok || opened.workbook.revision !== frame.revision) {
      c.openRefusals++;
      return INVALID;
    }
    const facts = opened.workbook.facts();
    const summary = encodeOpenSummary({
      revision: frame.revision,
      generation: 0,
      work: facts.work,
      sheets: facts.sheets,
      formulaCells: facts.formulaCells,
      workbookStale: facts.workbookStale,
      staleSheets: facts.staleSheets,
      evaluations: facts.evaluations as 0,
    });
    if (
      summary === undefined ||
      facts.sheets > MAX_SHEETS ||
      facts.work.compressedBytes !== pkg.byteLength
    ) {
      c.openRefusals++;
      return INVALID;
    }
    current = opened.workbook;
    currentStale = facts.workbookStale;
    return ok(summary);
  }

  async function view(context: HandlerContext): Promise<HandlerReply> {
    c.views++;
    const read = await collectBody(context.body, VIEW_QUERY_BYTES);
    if (context.signal.aborted) cancelled();
    if (!read.ok) return read.reason === 'body-too-large' ? INVALID : cancelled();
    const query = decodeViewQuery(read.bytes);
    if (query === undefined || query.revision !== context.revision) return INVALID;
    const maxBytes = Math.min(context.limitBytes, maxPage);
    if (maxBytes < VIEW_PAGE_HEADER_BYTES) return TOO_LARGE;
    const refuse = (
      refusal:
        'no-workbook' | 'stale-revision' | 'unknown-sheet' | 'unavailable-sheet' | 'page-too-small',
      revision: number
    ): HandlerReply => {
      c.viewRefusals++;
      return ok(encodeViewRefusal(refusal, revision, query.sheet));
    };
    const book = current;
    if (book === null) return refuse('no-workbook', query.revision);
    if (book.revision !== query.revision) return refuse('stale-revision', book.revision);
    const got = book.cells(query.sheet, query.area, startOf(query), query.maxCells, maxBytes);
    if (got === 'unknown-sheet' || got === 'unavailable-sheet') return refuse(got, query.revision);
    if (got === 'page-too-small') return refuse('page-too-small', query.revision);
    if (!Array.isArray(got?.cells) || got.cells.length > query.maxCells)
      throw new RangeError('reader page');
    const writer = new PageWriter(query, maxBytes);
    let next = got.next;
    for (const cell of got.cells) {
      if (context.signal.aborted) cancelled();
      // A workbook marked for full calculation on load (`CT_CalcPr`, 18.2.2) has no fresh formula
      // value. A reader that says otherwise breaks its contract: the read fails, nothing is sent.
      if (
        currentStale &&
        (cell?.formula === true || cell?.derived === 'array') &&
        cell.stale !== true
      )
        throw new RangeError('reader page');
      if (writer.add(cell)) continue;
      // The exact encoding passed the bound: stop after the last cell that fit. The rest is read
      // again from there, so nothing is lost.
      const last = writer.last;
      if (last === null) return refuse('page-too-small', query.revision);
      next = after(query.area, last.row, last.col);
      c.pagesCut++;
      break;
    }
    // `finish` refuses a cursor that does not advance past the start and the last cell.
    const page = writer.finish(next);
    if (writer.count === 0 && next !== null) c.emptyPages++;
    c.cellsSent += writer.count;
    c.pageBytes += page.length;
    return ok(page);
  }

  return Object.freeze({ open, view, counters: () => Object.freeze({ ...c }) });
}

function equalBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= (a[i] as number) ^ (b[i] as number);
  return diff === 0;
}
