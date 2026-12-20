// The read of a save source (change `workbook-everyday-editing`, task 1.2). The session owns
// the bytes of a request from the moment that the source gives them: in a synchronous result,
// or through `capture`, which copies them at once. A source can then reuse, change, or transfer
// its array, also in the same turn, before the session waits for anything. Bytes in a deferred
// result are refused: the source can have reused them before the session reads them.

import { takeBytes } from './owned-bytes.ts';
import type {
  WorkbookSaveResult,
  WorkbookSaveSource,
  WorkbookSourceRefusal,
} from './save-session.ts';

/**
 * Give the bytes of a request to the session. The session copies them in the call, so the
 * source can reuse or transfer its array when the call returns. Only the first call of a request
 * counts, and only before the session processes the result or drops the request. Call it before
 * the source resolves.
 *
 * @public
 */
export type WorkbookByteCapture = (bytes: Uint8Array) => void;

/**
 * The result of `WorkbookSaveSource.bytes`: the bytes of the revision (a synchronous result
 * only), the revision of bytes given through `capture`, or the reason the source refuses them.
 *
 * @public
 */
export type WorkbookSourceBytes =
  | { readonly bytes?: Uint8Array; readonly revision: number }
  | { readonly refused: WorkbookSourceRefusal };

/** The bytes of one request, owned by the session, or the refusal of the source. */
export type SourceBytes =
  | { readonly bytes: Uint8Array; readonly revision: number }
  | { readonly refused: WorkbookSourceRefusal };

/**
 * One request to write: a save over the destination or a copy. It takes its place in the queue
 * at the call, before its bytes are pinned and before any listener hears of it.
 */
export interface SaveRequest {
  /** The revision and the overwrite consent of a save over the destination; null for a copy. */
  readonly key: string | null;
  readonly task: (req: SaveRequest) => Promise<WorkbookSaveResult>;
  /** The order of the call, taken before the pin. */
  readonly ticket: number;
  pinned: Promise<SourceBytes> | null;
  /** The read of the source while its result has not settled: its captured bytes count. */
  read: SourceRead | null;
  /** False once the request staged, was dropped, or ended: its bytes are no longer held. */
  live: boolean;
  /** False once its source refused the pin, such as for an open cell edit: no call joins it. */
  joinable: boolean;
  readonly result: Promise<WorkbookSaveResult>;
  readonly settle: (result: WorkbookSaveResult) => void;
}

const deferredBytes =
  'a deferred source result gives its bytes through capture, never in the result';

/** One read of a save source, which the session can count and drop. */
export interface SourceRead {
  /** The bytes of the request, owned by the session, or the refusal of the source. */
  readonly result: Promise<SourceBytes>;
  /**
   * The size of the bytes of the request that the session holds: those taken through `capture`,
   * then those of the result, until the consumer calls `take()`.
   */
  held(): number;
  /** The consumer owns the bytes of the result now, and counts them itself. */
  take(): void;
  /** End the request: release its bytes, ignore any later capture, and give `document-changed`. */
  drop(): void;
}

const mixedBytes =
  'a source result gives its bytes once: through capture, or in a synchronous result';

/**
 * The state of one read. The capture function closes over this state only, never over the source
 * or the session: a source that keeps the function after the request ends keeps a small record
 * with no bytes.
 */
interface ReadState {
  live: boolean;
  dropped: boolean;
  captured: Uint8Array | null;
  /** The size of the result's bytes until the consumer takes them. */
  settled: number;
}

/** The capture function of one read, made apart from the source. */
function captureInto(state: ReadState): WorkbookByteCapture {
  return (bytes) => {
    if (!state.live || state.captured) return;
    const own = takeBytes(bytes);
    state.captured = own.ok ? own.bytes : new Uint8Array(0);
  };
}

/** End the read on every path: no later capture counts, and the state holds no bytes. */
function finish(state: ReadState): Uint8Array | null {
  state.live = false;
  const got = state.captured;
  state.captured = null;
  return got;
}

/** The result of the source as the session's own bytes, counted until the consumer takes them. */
function owned(state: ReadState, given: WorkbookSourceBytes, deferred: boolean): SourceBytes {
  const got = finish(state);
  if (state.dropped) return { refused: 'document-changed' };
  if (given === null || typeof given !== 'object') throw new TypeError('the source gave no result');
  if ('refused' in given) return { refused: given.refused };
  const { revision } = given;
  if (got && given.bytes !== undefined) throw new TypeError(mixedBytes);
  if (!got && deferred) throw new TypeError(deferredBytes);
  const own = got ? null : takeBytes(given.bytes);
  const bytes = got ?? (own?.ok ? own.bytes : new Uint8Array(0));
  state.settled = bytes.length;
  return { bytes, revision };
}

/** A deferred result, settled into the session's own bytes. */
function settleDeferred(state: ReadState, given: PromiseLike<WorkbookSourceBytes>) {
  return Promise.resolve(given).then(
    (result) => owned(state, result, true),
    (cause: unknown) => {
      finish(state);
      if (state.dropped) return { refused: 'document-changed' } as const;
      throw cause;
    }
  );
}

/** Call the source once. Only this call sees the source; the read keeps no reference to it. */
function callSource(
  source: WorkbookSaveSource,
  automatic: boolean,
  state: ReadState
): Promise<SourceBytes> {
  try {
    const given = source.bytes(automatic, captureInto(state));
    if (typeof (given as { then?: unknown } | null)?.then !== 'function')
      return Promise.resolve(owned(state, given as WorkbookSourceBytes, false));
    return settleDeferred(state, given as PromiseLike<WorkbookSourceBytes>);
  } catch (cause) {
    finish(state);
    return Promise.reject(cause);
  }
}

/** The handle of a read, made apart from the source. */
function handleOf(state: ReadState, result: Promise<SourceBytes>): SourceRead {
  return {
    result,
    held: () => (state.live ? (state.captured?.length ?? 0) : state.settled),
    take: () => {
      state.settled = 0;
    },
    drop: () => {
      state.dropped = true;
      state.settled = 0;
      finish(state);
    },
  };
}

/**
 * The bytes of `source` for one request, as the session's own copy (`takeBytes`). The source is
 * called here, synchronously, so it takes its revision at the call. A synchronous result is
 * copied before this returns. A value that is no byte array, or that is past the read limit,
 * gives no bytes, and so `output-unreadable`, with no copy made. A deferred result with bytes
 * rejects with a `TypeError`, and so `save-failed`, as does a result that has bytes after a
 * capture. The session takes a capture until it processes the result; the exact moment that a
 * promise settles is not visible to it, so a source captures before it resolves.
 */
export function readSource(source: WorkbookSaveSource, automatic: boolean): SourceRead {
  const state: ReadState = { live: true, dropped: false, captured: null, settled: 0 };
  return handleOf(state, callSource(source, automatic, state));
}
