// Check a message from the host before the controller reads it. The host decodes the wire, but a
// message still crosses a trust boundary: every field is checked for its type and its bound, and
// anything else is refused whole (`bad-message`), never repaired. The checks read only own fields,
// and their cost is bounded by the caps below, never by a number that the message states.

import type {
  CalculationReason,
  CalculationState,
  ConnectionCell,
  ConnectionInvalidation,
  ConnectionRange,
  ConnectionReceipt,
  ConnectionRefusalCode,
  HostMessage,
  ViewRefusalCode,
} from './types.ts';

/** The longest generation: the server writes 32 hexadecimal characters. */
export const MAX_GENERATION_LENGTH = 64;
/** The largest encoded page: the server transport sends pages of at most 256 KiB. */
export const MAX_PAGE_BYTES = 256 * 1024;
/** The most cells of one page. */
export const MAX_PAGE_CELLS = 4096;
/** The longest shown text of a cell, in UTF-16 code units (`x:v`, 32,767 characters). */
export const MAX_CELL_TEXT = 32767;
/** The most ranges of one invalidation: more is sent as a whole-workbook invalidation. */
export const MAX_INVALIDATION_RANGES = 64;
/** The most receipts of one opened message: the receipt window keeps 1,024. */
export const MAX_RECEIPTS = 1024;
/** The longest sheet name (`x:sheet/@name`, 31 characters), with room for a host error. */
const MAX_SHEET_LENGTH = 31;
const MAX_DIGEST_LENGTH = 128;
const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;

const CALCULATION_STATES: readonly CalculationState[] = [
  'stored',
  'stale',
  'queued',
  'calculating',
  'current',
  'unsupported',
  'cancelled',
  'failed',
];
const REFUSAL_CODES: readonly ConnectionRefusalCode[] = [
  'malformed',
  'too-large',
  'unsupported-operation',
  'internal-operation',
  'mixed-sheets',
  'too-many-ranges',
  'stale-generation',
  'request-gap',
  'request-reused',
  'request-expired',
  'stale-revision',
  'busy',
  'closed',
  'store-refused',
  'forbidden',
];
const CELL_STATES = ['stored', 'stale', 'current', 'error'] as const;
const RESULT_KINDS = ['number', 'string', 'boolean', 'error', 'date', 'none'] as const;
const CALCULATION_REASONS: readonly CalculationReason[] = [
  'forbidden',
  'busy',
  'limits',
  'unavailable',
  'text-conversion',
];
const VIEW_REFUSALS: readonly ViewRefusalCode[] = [
  'unknown-sheet',
  'too-large',
  'forbidden',
  'unavailable',
  'closed',
];
const DENIED = ['unauthorized', 'revoked', 'expired'] as const;

type Fields = Readonly<Record<string, unknown>>;

const isRecord = (v: unknown): v is Fields =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
/** An own field, so a prototype never supplies a value. */
const own = (o: Fields, key: string): unknown => (Object.hasOwn(o, key) ? o[key] : undefined);
const isCount = (v: unknown, max = Number.MAX_SAFE_INTEGER): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v <= max;
const isText = (v: unknown, max: number): v is string =>
  typeof v === 'string' && v.length > 0 && v.length <= max;
const oneOf = <T extends string>(list: readonly T[], v: unknown): v is T =>
  typeof v === 'string' && (list as readonly string[]).includes(v);

function range(v: unknown): ConnectionRange | null {
  if (!isRecord(v)) return null;
  const [top, left, bottom, right] = ['top', 'left', 'bottom', 'right'].map((k) => own(v, k));
  if (!isCount(top, MAX_ROW) || !isCount(bottom, MAX_ROW) || top > bottom) return null;
  if (!isCount(left, MAX_COL) || !isCount(right, MAX_COL) || left > right) return null;
  return { top, left, bottom, right };
}

function invalidation(v: unknown): ConnectionInvalidation | null {
  if (!isRecord(v)) return null;
  const scope = own(v, 'scope');
  if (scope === 'workbook') return { scope };
  const list = own(v, 'ranges');
  if (scope !== 'ranges' || !Array.isArray(list) || list.length > MAX_INVALIDATION_RANGES)
    return null;
  const ranges: { sheet: string; range: ConnectionRange }[] = [];
  for (const item of list) {
    if (!isRecord(item)) return null;
    const sheet = own(item, 'sheet');
    const r = range(own(item, 'range'));
    if (!isText(sheet, MAX_SHEET_LENGTH) || !r) return null;
    ranges.push({ sheet, range: r });
  }
  return { scope, ranges };
}

function receipt(v: unknown): ConnectionReceipt | null {
  if (!isRecord(v)) return null;
  const requestId = own(v, 'requestId');
  const baseRevision = own(v, 'baseRevision');
  const revision = own(v, 'revision');
  const outcome = own(v, 'outcome');
  const contentDigest = own(v, 'contentDigest');
  if (!isCount(requestId) || requestId < 1 || !isCount(baseRevision) || !isCount(revision))
    return null;
  if (outcome !== 'accepted' && outcome !== 'no-op') return null;
  if (revision !== (outcome === 'accepted' ? baseRevision + 1 : baseRevision)) return null;
  if (!isText(contentDigest, MAX_DIGEST_LENGTH)) return null;
  return { requestId, baseRevision, revision, outcome, contentDigest };
}

function cells(v: unknown): ConnectionCell[] | null {
  if (!Array.isArray(v) || v.length > MAX_PAGE_CELLS) return null;
  const out: ConnectionCell[] = [];
  for (const c of v) {
    if (!isRecord(c)) return null;
    const row = own(c, 'row');
    const col = own(c, 'col');
    const text = own(c, 'text');
    const state = own(c, 'state');
    if (!isCount(row, MAX_ROW) || !isCount(col, MAX_COL) || !oneOf(CELL_STATES, state)) return null;
    if (typeof text !== 'string' || text.length > MAX_CELL_TEXT) return null;
    const valueKind = own(c, 'valueKind');
    if (valueKind === undefined) out.push({ row, col, text, state });
    else {
      if (state !== 'current' || !oneOf(RESULT_KINDS, valueKind)) return null;
      if (
        valueKind === 'number' &&
        (text.length > 32 || !Number.isFinite(Number(text)) || String(Number(text)) !== text)
      )
        return null;
      if (valueKind === 'boolean' && text !== 'TRUE' && text !== 'FALSE') return null;
      if (valueKind === 'none' && text !== '') return null;
      out.push({ row, col, text, state, valueKind });
    }
  }
  return out;
}

/** The message as a typed host message, or null when any field is out of its type or bound. */
export function hostMessage(v: unknown): HostMessage | null {
  if (!isRecord(v)) return null;
  const kind = own(v, 'kind');
  if (kind === 'denied') {
    const code = own(v, 'code');
    return oneOf(DENIED, code) ? { kind, code } : null;
  }
  const generation = own(v, 'generation');
  if (!isText(generation, MAX_GENERATION_LENGTH)) return null;
  const revision = own(v, 'revision');
  switch (kind) {
    case 'opened': {
      const lastRequestId = own(v, 'lastRequestId');
      const oldestRequestId = own(v, 'oldestRequestId');
      const list = own(v, 'receipts');
      const calculation = own(v, 'calculation');
      if (!isCount(revision) || !isCount(lastRequestId) || !isCount(oldestRequestId)) return null;
      if (oldestRequestId > lastRequestId || !oneOf(CALCULATION_STATES, calculation)) return null;
      if (!Array.isArray(list) || list.length > MAX_RECEIPTS) return null;
      const receipts: ConnectionReceipt[] = [];
      for (const r of list) {
        const read = receipt(r);
        // Contiguous, oldest first, ending at the last request id.
        if (!read || (receipts.length > 0 && read.requestId !== receipts.at(-1)!.requestId + 1))
          return null;
        receipts.push(read);
      }
      if (receipts.length > 0 && receipts.at(-1)!.requestId !== lastRequestId) return null;
      const calculationReason = own(v, 'calculationReason');
      const read = {
        kind,
        generation,
        revision,
        lastRequestId,
        oldestRequestId,
        receipts,
        calculation,
      } as const;
      if (calculationReason === undefined) return read;
      if (
        !oneOf(CALCULATION_REASONS, calculationReason) ||
        (calculationReason === 'text-conversion' && calculation !== 'current')
      )
        return null;
      return { ...read, calculationReason };
    }
    case 'receipt': {
      const read = receipt(own(v, 'receipt'));
      const duplicate = own(v, 'duplicate');
      const inv = invalidation(own(v, 'invalidation'));
      if (!read || typeof duplicate !== 'boolean' || !inv) return null;
      return { kind, generation, receipt: read, duplicate, invalidation: inv };
    }
    case 'refused': {
      const requestId = own(v, 'requestId');
      const code = own(v, 'code');
      if (!isCount(requestId) || requestId < 1 || !isCount(revision) || !oneOf(REFUSAL_CODES, code))
        return null;
      return { kind, generation, requestId, code, revision };
    }
    case 'invalidated': {
      const inv = invalidation(own(v, 'invalidation'));
      if (!isCount(revision) || !inv) return null;
      return { kind, generation, revision, invalidation: inv };
    }
    case 'calculation': {
      const runId = own(v, 'runId');
      const state = own(v, 'state');
      const reason = own(v, 'reason');
      if (!isCount(revision) || !isCount(runId) || runId < 1 || !oneOf(CALCULATION_STATES, state))
        return null;
      if (reason === undefined) return { kind, generation, revision, runId, state };
      if (
        !oneOf(CALCULATION_REASONS, reason) ||
        (reason === 'text-conversion' && state !== 'current')
      )
        return null;
      return { kind, generation, revision, runId, state, reason };
    }
    case 'view-refused': {
      const viewId = own(v, 'viewId');
      const code = own(v, 'code');
      if (!isCount(revision) || !isCount(viewId) || viewId < 1 || !oneOf(VIEW_REFUSALS, code))
        return null;
      return { kind, generation, viewId, revision, code };
    }
    case 'page': {
      const runId = own(v, 'runId');
      const viewId = own(v, 'viewId');
      const sequence = own(v, 'sequence');
      const last = own(v, 'last');
      const bytes = own(v, 'bytes');
      const read = cells(own(v, 'cells'));
      if (!isCount(revision) || !isCount(runId) || !isCount(viewId) || viewId < 1) return null;
      if (!isCount(sequence) || typeof last !== 'boolean' || !read) return null;
      if (!isCount(bytes, MAX_PAGE_BYTES) || bytes < 1) return null;
      return { kind, generation, revision, runId, viewId, sequence, last, bytes, cells: read };
    }
    default:
      return null;
  }
}
