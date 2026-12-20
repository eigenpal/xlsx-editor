/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The host shapes of a supervised save (server-workbook-calculation task 2.4; design section 5,
 * "Save and recovery"; sections 7 and 8 for delivery). A saved copy holds counts, fixed codes,
 * cell positions and the file bytes. It holds no session key, grant, token or decision.
 */

import type { AuthorityStage } from '../authority/types.ts';
import type { UnsupportedReason } from '../formula-engine/reasons';
import type { AccessFailure, SaveKind, SaveOffer } from './types.ts';

/** What the host chooses for one save. Each field is read once, before the first await. */
export interface SaveCopyInput {
  readonly kind: SaveKind;
  /** No person waits for the file. An unattended caller cannot ask for a stale save. */
  readonly unattended: boolean;
  /** The session revision that the host saves: the one that the facade delivered last. */
  readonly revision: number;
  /** A positive count of bytes, at most `MAX_SAVE_OUTPUT_BYTES` (1 GiB). */
  readonly maxOutputBytes: number;
  /** Stops the save, or the delivery of its copy. Keep it live until the last chunk. */
  readonly signal: AbortSignal;
}

/** An unsupported formula cell of the copy. Sheet positions, rows and columns start at zero. */
export interface SavedPosition {
  readonly sheet: number;
  readonly row: number;
  readonly col: number;
  readonly reason: UnsupportedReason;
}

/** The status of a saved file, checked against the request. */
export interface SavedCopyStatus {
  readonly revision: number;
  /** `none`: the committed package as it is; `current` or `kept`: a copy with a cache write. */
  readonly caches: 'none' | 'current' | 'kept';
  /** The file records incomplete calculation; null: its flags are those of the package. */
  readonly incomplete: boolean | null;
  readonly written: number;
  /** Formula cells that keep their prior cache. Null: some content was not readable. */
  readonly unresolved: number | null;
  /** The first unsupported cells, at most `MAX_LISTED_UNRESOLVED`. */
  readonly listed: readonly SavedPosition[];
  readonly uncached: number;
  /** The exact length of the file. */
  readonly bytes: number;
  /** The SHA-256 digest of the file, as 64 lowercase hexadecimal characters. */
  readonly sha256: string;
}

/** Why a delivery ended without a complete read. */
export interface DeliveryRefusal {
  readonly failure: AccessFailure;
  readonly stage: AuthorityStage;
}

/**
 * A saved copy in delivery. `chunks` gives one iteration. Accept the file only after the
 * iteration ends normally: a refusal throws a `CopyDeliveryError`. The copy is released at the
 * end of the iteration, at a refusal, at the deadline, at a close of the session, at an abort of
 * the save signal, and at `release()`.
 */
export interface SavedCopy {
  readonly status: SavedCopyStatus;
  readonly chunks: AsyncIterable<Uint8Array>;
  /** Ends the delivery and releases the copy. Idempotent, never rejects. */
  release(): Promise<void>;
  /** The refusal that ended the delivery, or null while it runs or after a complete read. */
  refusal(): DeliveryRefusal | null;
}

export type SaveAccessResult =
  | { readonly ok: true; readonly value: SavedCopy }
  | {
      readonly ok: false;
      readonly failure: AccessFailure;
      readonly stage: AuthorityStage;
      /** The actions that the refusal offers, such as for `calculation-required`. */
      readonly offers?: readonly SaveOffer[];
    };
