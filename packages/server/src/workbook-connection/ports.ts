/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The ports, limits and counters of the host bridge (`bridge.ts`, server task 5.1). Declarations
 * and the limit check only. Every port is structural: the supervised edit facade, the host's
 * calculation callback and the channel fit them without an import in either direction.
 */
import type { CellArea, ViewCell, ViewCursor } from '../workbook/protocol';
import type { CellText } from './cells';
import type { BridgeHostMessage, BridgeInvalidation } from './contract';
import type {
  AuditCheck,
  AuditDecision,
  WatchCounters,
  WatchHostMessage,
  WatchLimits,
} from './watches/types';

// ---- Ports ------------------------------------------------------------------------------------

/** A session handle of the facade. The bridge passes it unchanged and never copies it. */
export interface BridgeHandle {
  readonly session: string;
  readonly generation: string;
}

export type BridgeAccessResult<T> =
  { readonly ok: true; readonly value: T } | { readonly ok: false; readonly failure: string };

/** A cursor of the facade: an opaque capability that the bridge passes back unchanged. */
export type BridgeCursor = ViewCursor & { readonly writerToken?: number };

/**
 * A read of the facade: the version 3 view query. `writerToken` names the writer that serves a
 * nonzero generation, and is absent for generation 0.
 */
export interface BridgeViewQuery {
  readonly revision: number;
  readonly generation: number;
  readonly writerToken?: number;
  readonly sheet: number;
  readonly area: CellArea;
  readonly maxCells: number;
  readonly after: BridgeCursor | null;
}

export type BridgeViewPage =
  | {
      readonly ok: true;
      readonly revision: number;
      readonly generation: number;
      readonly writerToken?: number;
      readonly sheet: number;
      readonly sequence: number;
      readonly cells: readonly ViewCell[];
      readonly next: BridgeCursor | null;
    }
  | {
      readonly ok: false;
      readonly refusal: string;
      readonly revision: number;
      readonly generation?: number;
      readonly writerToken?: number;
    };

export interface BridgeWireReceipt {
  readonly requestId: number;
  readonly baseRevision: number;
  readonly revision: number;
  readonly outcome: 'accepted' | 'no-op';
  readonly contentDigest: string;
}

/** The writer's answer to one write, as the facade delivers it. */
export type BridgeWriterAnswer =
  | { readonly kind: 'committed'; readonly receipt: BridgeWireReceipt }
  | { readonly kind: 'duplicate'; readonly receipt: BridgeWireReceipt }
  | { readonly kind: 'refused'; readonly code: string; readonly revision: number };

/** The supervised edit facade (`workbook-access`), structurally: reads and writes of one session. */
export interface BridgeAccess {
  read(
    handle: BridgeHandle,
    token: string,
    request: BridgeViewQuery
  ): Promise<BridgeAccessResult<{ readonly revision: number; readonly page: BridgeViewPage }>>;
  write(
    handle: BridgeHandle,
    token: string,
    input: Uint8Array
  ): Promise<
    BridgeAccessResult<{ readonly revision: number; readonly answer: BridgeWriterAnswer }>
  >;
}

export interface BridgeCalculationRequest {
  readonly revision: number;
  readonly scope:
    { readonly kind: 'workbook' } | { readonly kind: 'sheet'; readonly sheet: number };
}

export type BridgeCalculationResult =
  | {
      readonly ok: true;
      readonly revision: number;
      readonly generation: number;
      readonly writerToken: number;
      /** The diagnostic of the run, mapped to a client reason. Never shown as text. */
      readonly code?: string;
    }
  | {
      readonly ok: false;
      readonly state: 'unsupported' | 'cancelled' | 'failed' | 'stale';
      /** A fixed code of the host, mapped to a client reason. Never shown as text. */
      readonly code?: string;
    };

/**
 * The host's authorized explicit calculation. The host checks the grant (`workbook.calculate`)
 * and runs it through its supervisor. `progress` reports the run's state.
 */
export type BridgeCalculate = (
  request: BridgeCalculationRequest,
  signal: AbortSignal,
  progress: (state: 'queued' | 'calculating') => void
) => Promise<BridgeCalculationResult>;

export interface BridgeScheduler {
  setTimeout(run: () => void, ms: number): unknown;
  clearTimeout(handle: unknown): void;
}

export interface BridgeLimits {
  /** Receipts kept for `opened`: the writer keeps 1,024 (design section 5). */
  readonly receiptWindow: number;
  /** Client messages queued at once. More drops the channel. The same limit bounds host observation tasks separately. More observations update the final task. */
  readonly maxQueue: number;
  /** Cell positions of one view: a viewport, never a sheet. */
  readonly maxViewCells: number;
  /** Facade reads of one view. */
  readonly maxViewReads: number;
  /** Cells of one facade read (`VIEW_MAX_CELLS`). */
  readonly readCells: number;
  /** Bytes of one client page: 256 KiB pages (design section 6). */
  readonly pageBytes: number;
  /** Cells of one client page: the client's `MAX_PAGE_CELLS`. */
  readonly pageCells: number;
  /** Retries of a transient read failure, and the first delay. */
  readonly readRetries: number;
  readonly retryMs: number;
  /** Restarts of one view after a new run, before the view is refused. */
  readonly viewRestarts: number;
  /** Bytes of one command: the decoder's `maxInputBytes`. */
  readonly commandBytes: number;
}

export const DEFAULT_BRIDGE_LIMITS: BridgeLimits = Object.freeze({
  receiptWindow: 1_024,
  maxQueue: 32,
  maxViewCells: 65_536,
  maxViewReads: 64,
  readCells: 4_096,
  pageBytes: 256 * 1024,
  pageCells: 4_096,
  readRetries: 3,
  retryMs: 100,
  viewRestarts: 3,
  commandBytes: 256 * 1024,
});

/** Validated limits: each may only be lowered from its default, to a positive integer. */
export function bridgeLimits(overrides: Partial<BridgeLimits> = {}): BridgeLimits {
  const out: Record<string, number> = { ...DEFAULT_BRIDGE_LIMITS };
  for (const key of Object.keys(DEFAULT_BRIDGE_LIMITS) as (keyof BridgeLimits)[]) {
    if (!Object.hasOwn(overrides, key)) continue;
    const v = overrides[key];
    if (!Number.isSafeInteger(v) || (v as number) < 1 || (v as number) > DEFAULT_BRIDGE_LIMITS[key])
      throw new RangeError('bridge limits');
    out[key] = v as number;
  }
  for (const key of Object.keys(overrides))
    if (!Object.hasOwn(DEFAULT_BRIDGE_LIMITS, key)) throw new RangeError('bridge limits');
  return Object.freeze(out as unknown as BridgeLimits);
}

/**
 * The opt-in watch endpoint of the bridge (`watches/`; server design sections 2 and 4). Without
 * these options the bridge has no watch endpoint and its protocol is unchanged. The watch
 * messages go on the host's separate endpoint for authorized audit clients, never on the editor
 * client's channel: the editor client refuses a message kind that it does not know.
 */
export interface BridgeWatchOptions {
  /**
   * The host's own authorization of the audit caller, made fresh at each request, facade read and
   * delivery, in addition to the live `workbook.read` grant (`grant`). A throw counts as `deny`.
   */
  readonly audit: (check: AuditCheck) => AuditDecision;
  /** Sends one message on the audit endpoint. A throw drops the audit channel. */
  readonly send: (message: WatchHostMessage) => void;
  /** Drops the audit channel at the host: after a send fault. */
  readonly disconnect?: () => void;
  readonly limits?: Partial<WatchLimits>;
}

/** The host's side of the watch endpoint. The bridge feeds it the session's changes itself. */
export interface BridgeWatchEndpoint {
  /** One message from the audit client, as the host decoded it. Untrusted. */
  receive(raw: unknown): void;
  /** The audit channel is up: `watch-ready` goes first, and the client subscribes again. */
  channelUp(): void;
  /** The audit channel is lost: every watch stops. */
  channelDown(): void;
  counters(): WatchCounters;
}

export interface ConnectionBridgeOptions {
  /** The one session that the host opened through the supervised facade and approved. */
  readonly session: {
    readonly handle: BridgeHandle;
    /** The revision that the facade delivered last. */
    readonly revision: number;
    /** The writer's last request id, 0 for a new open. */
    readonly lastRequestId?: number;
  };
  readonly access: BridgeAccess;
  /** The grant of the session owner, at each call. Never sent, never kept. `null`: no grant. */
  readonly grant: () => string | null;
  /** The ordinal of a sheet of the bound workbook, or `null`. The host keeps the names. */
  readonly sheetOrdinal: (name: string) => number | null;
  readonly calculate?: BridgeCalculate;
  /** Sends one message on the bound channel. */
  readonly send: (message: BridgeHostMessage) => void;
  /** Drops the bound channel: after a flood or a send fault. */
  readonly disconnect?: () => void;
  readonly scheduler: BridgeScheduler;
  readonly limits?: Partial<BridgeLimits>;
  readonly text?: CellText;
  /** Opt-in: the watch endpoint for authorized audit clients. Absent: no watch endpoint. */
  readonly watches?: BridgeWatchOptions;
}

/** Counts of fixed names. No value, name, text or identifier. */
export const BRIDGE_COUNTERS = [
  'received',
  'badMessages',
  'lateMessages',
  'floods',
  'commands',
  'writes',
  'receipts',
  'duplicates',
  'refusals',
  'uncertain',
  'answerFaults',
  'views',
  'viewRefusals',
  'viewRestarts',
  'reads',
  'readRetries',
  'parked',
  'pages',
  'cells',
  'pageBytes',
  'acks',
  'badAcks',
  'calculations',
  'runs',
  'denied',
  'sendFaults',
  'faults',
] as const;
export type BridgeCounter = (typeof BRIDGE_COUNTERS)[number];
export type BridgeCounters = Readonly<Record<BridgeCounter, number>>;

export interface ConnectionBridge {
  /** One message from the client, as the host decoded it. Untrusted. */
  receive(raw: unknown): void;
  channelUp(): void;
  /** The channel is lost: replies to earlier messages are dropped, the view stops. */
  channelDown(): void;
  /**
   * A change that the host saw on another path: a later revision, or a published result. The
   * optional `invalidation` of a later revision names the ranges that it can change, for watches
   * only: the editor client is told of the whole workbook, as before.
   */
  observe(change: {
    readonly revision: number;
    readonly generation?: number;
    readonly writerToken?: number;
    readonly invalidation?: BridgeInvalidation;
  }): void;
  /** The host withdrew access. */
  revoke(code: 'unauthorized' | 'revoked' | 'expired'): void;
  dispose(): void;
  /** Resolves when no message or step is queued or running, watch work included. */
  settled(): Promise<void>;
  counters(): BridgeCounters;
  /** The watch endpoint, only when the host enabled it (`ConnectionBridgeOptions.watches`). */
  readonly watches?: BridgeWatchEndpoint;
}
