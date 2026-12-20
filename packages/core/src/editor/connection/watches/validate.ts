// Check a watch message from the host before the client reads it (`types.ts`). Every field is
// checked for its type and its bound, and anything else is refused whole (null), never repaired.
// Only own fields are read. The cells, the page size and the sheet and range bounds are those of
// the connection contract: a page is checked as a connection `page` message, and a target as the
// range of an invalidation (`../validate.ts`), so both protocols share one set of rules.

import { hostMessage, MAX_GENERATION_LENGTH } from '../validate.ts';
import type { ConnectionCell } from '../types.ts';
import type { WatchDenialCode, WatchHostMessage, WatchRefusalCode, WatchTarget } from './types.ts';

const U32_MAX = 0xffff_ffff;
const REFUSALS: readonly WatchRefusalCode[] = [
  'forbidden',
  'unknown-sheet',
  'too-large',
  'too-many',
  'busy',
  'unavailable',
];
const DENIALS: readonly WatchDenialCode[] = ['unauthorized', 'revoked', 'expired'];
const CLOSED = ['shutdown', 'epoch', 'closed'] as const;

type Fields = Readonly<Record<string, unknown>>;
const isRecord = (v: unknown): v is Fields =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
const own = (o: Fields, key: string): unknown => (Object.hasOwn(o, key) ? o[key] : undefined);
const isU32 = (v: unknown, min = 0): v is number =>
  typeof v === 'number' && Number.isInteger(v) && v >= min && v <= U32_MAX;
const oneOf = <T extends string>(list: readonly T[], v: unknown): v is T =>
  typeof v === 'string' && (list as readonly string[]).includes(v);

/** A session generation as the connection reads it: non-empty text of at most 64 characters. */
export const isGeneration = (v: unknown): v is string =>
  typeof v === 'string' && v.length > 0 && v.length <= MAX_GENERATION_LENGTH;

/** A copy of a watch target in the bounds of the connection, or null. */
export function checkedTarget(v: unknown, generation: string): WatchTarget | null {
  if (!isRecord(v)) return null;
  const read = hostMessage({
    kind: 'invalidated',
    generation,
    revision: 0,
    invalidation: { scope: 'ranges', ranges: [{ sheet: own(v, 'sheet'), range: own(v, 'range') }] },
  });
  if (read?.kind !== 'invalidated' || read.invalidation.scope !== 'ranges') return null;
  const { sheet, range } = read.invalidation.ranges[0]!;
  return Object.freeze({ sheet, range: Object.freeze({ ...range }) });
}

/** The cells of a page in the bounds of a connection page, or null. */
function pageCells(v: Fields, generation: string, watchId: number): ConnectionCell[] | null {
  const read = hostMessage({
    kind: 'page',
    generation,
    revision: own(v, 'revision'),
    runId: own(v, 'runId'),
    viewId: watchId,
    sequence: own(v, 'sequence'),
    last: own(v, 'last'),
    bytes: own(v, 'bytes'),
    cells: own(v, 'cells'),
  });
  return read?.kind === 'page' ? [...read.cells] : null;
}

/**
 * The message as a typed watch message, or null when any field is out of its type or bound.
 * `generation` is the session of the client: the page check of the connection needs one.
 */
export function watchHostMessage(v: unknown, generation: string): WatchHostMessage | null {
  if (!isRecord(v)) return null;
  const kind = own(v, 'kind');
  const channel = own(v, 'channel');
  if (!isU32(channel, 1)) return null;
  switch (kind) {
    case 'watch-ready': {
      const [maxWatches, maxWatchCells, maxTotalCells, maxCredit] = [
        'maxWatches',
        'maxWatchCells',
        'maxTotalCells',
        'maxCredit',
      ].map((k) => own(v, k));
      if (!isU32(maxWatches, 1) || !isU32(maxWatchCells, 1) || !isU32(maxTotalCells, 1))
        return null;
      if (!isU32(maxCredit, 1)) return null;
      return { kind, channel, maxWatches, maxWatchCells, maxTotalCells, maxCredit };
    }
    case 'watch-page': {
      const watchId = own(v, 'watchId');
      const version = own(v, 'version');
      if (!isU32(watchId, 1) || !isU32(version, 1)) return null;
      const cells = pageCells(v, generation, watchId);
      if (!cells) return null;
      const [revision, runId, sequence, last, bytes] = [
        'revision',
        'runId',
        'sequence',
        'last',
        'bytes',
      ].map((k) => own(v, k)) as [number, number, number, boolean, number];
      if (!isU32(revision) || !isU32(runId) || !isU32(sequence)) return null;
      return { kind, channel, watchId, version, revision, runId, sequence, last, bytes, cells };
    }
    case 'watch-stale': {
      const watchId = own(v, 'watchId');
      const version = own(v, 'version');
      const revision = own(v, 'revision');
      if (!isU32(watchId, 1) || !isU32(version, 1) || !isU32(revision)) return null;
      return { kind, channel, watchId, version, revision };
    }
    case 'watch-refused': {
      const watchId = own(v, 'watchId');
      const code = own(v, 'code');
      if (!isU32(watchId, 1) || !oneOf(REFUSALS, code)) return null;
      return { kind, channel, watchId, code };
    }
    case 'watch-removed': {
      const watchId = own(v, 'watchId');
      if (!isU32(watchId, 1)) return null;
      return { kind, channel, watchId };
    }
    case 'watch-denied': {
      const code = own(v, 'code');
      return oneOf(DENIALS, code) ? { kind, channel, code } : null;
    }
    case 'watch-closed': {
      const code = own(v, 'code');
      return oneOf(CLOSED, code) ? { kind, channel, code } : null;
    }
    default:
      return null;
  }
}
