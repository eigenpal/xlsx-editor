/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Pure checks of a supervised save (task 2.4): the host input, the backend reply, the saved header
 * and the offers. Each field is read once; the value that passed a check is the value used. A
 * malformed reply is `backend-failed`. No state, no I/O.
 */

import { isUnsupportedReason } from '../formula-engine/reasons';
import { MAX_LISTED_UNRESOLVED } from '../workbook-results/save-plan';
import { backendFailure, isCount } from './checks.ts';
import type { SavedCopyStatus, SavedPosition } from './copy-types.ts';
import { MAX_SAVE_OUTPUT_BYTES } from './limits.ts';
import {
  SAVE_FAILURES,
  SAVE_KINDS,
  SAVE_OFFERS,
  type AccessFailure,
  type SaveKind,
  type SaveOffer,
} from './types.ts';

/** The owned copy of one save input. */
export interface ParsedSave {
  readonly kind: SaveKind;
  readonly unattended: boolean;
  readonly revision: number;
  readonly maxOutputBytes: number;
  readonly signal: AbortSignal;
}

/** Copies the host input before the first await, or gives why it is refused. */
export function parseSave(input: unknown): ParsedSave | AccessFailure {
  try {
    if (typeof input !== 'object' || input === null) return 'invalid-request';
    const { kind, unattended, revision, maxOutputBytes, signal } = input as Partial<
      Record<keyof ParsedSave, unknown>
    >;
    if (!SAVE_KINDS.some((k) => k === kind) || typeof unattended !== 'boolean') {
      return 'invalid-request';
    }
    if (!isCount(revision) || revision < 1) return 'invalid-request';
    if (!isCount(maxOutputBytes) || maxOutputBytes < 1) return 'invalid-request';
    if (maxOutputBytes > MAX_SAVE_OUTPUT_BYTES) return 'limit-exceeded';
    if (!(signal instanceof AbortSignal)) return 'invalid-request';
    return Object.freeze({
      kind: kind as SaveKind,
      unattended,
      revision,
      maxOutputBytes,
      signal: AbortSignal.any([signal]),
    });
  } catch {
    return 'invalid-request';
  }
}

/** The save codes pass through. Every other failure maps as for an open or a read. */
export function saveFailure(failure: unknown): AccessFailure {
  return SAVE_FAILURES.some((code) => code === failure)
    ? (failure as AccessFailure)
    : backendFailure(failure);
}

/**
 * The offers of a refusal: known actions, each once, at most two. An unattended caller is never
 * offered a stale save, which it cannot ask for.
 */
export function saveOffers(value: unknown, unattended: boolean): readonly SaveOffer[] {
  try {
    if (!Array.isArray(value)) return Object.freeze([]);
    const length = value.length;
    const out: SaveOffer[] = [];
    for (let i = 0; i < length && i < SAVE_OFFERS.length; i += 1) {
      const offer: unknown = value[i];
      if (!SAVE_OFFERS.some((o) => o === offer)) continue;
      if (out.includes(offer as SaveOffer)) continue;
      if (unattended && offer === 'stale-save') continue;
      out.push(offer as SaveOffer);
    }
    return Object.freeze(out);
  } catch {
    return Object.freeze([]);
  }
}

/** A backend save reply, read once. */
export type SaveReply =
  | {
      readonly ok: true;
      readonly epoch: number;
      readonly header: unknown;
      readonly chunks: AsyncIterable<Uint8Array>;
      readonly release: () => unknown;
      /** The receiver of `release`, so it is called as a method of the copy. */
      readonly copy: object;
    }
  | { readonly ok: false; readonly failure: AccessFailure; readonly offers: unknown };

export function saveReply(reply: unknown): SaveReply {
  const malformed = { ok: false, failure: 'backend-failed', offers: undefined } as const;
  try {
    if (typeof reply !== 'object' || reply === null) return malformed;
    const fields = reply as Record<string, unknown>;
    const ok = fields.ok;
    if (ok === false) {
      return { ok: false, failure: saveFailure(fields.failure), offers: fields.offers };
    }
    const epoch = fields.epoch;
    if (ok !== true || !isCount(epoch)) return malformed;
    if (!Object.hasOwn(fields, 'header') || !Object.hasOwn(fields, 'delivery')) return malformed;
    const header = fields.header;
    const delivery = fields.delivery;
    if (typeof delivery !== 'object' || delivery === null) return malformed;
    const { chunks, release } = delivery as Partial<Record<'chunks' | 'release', unknown>>;
    if (typeof release !== 'function' || typeof chunks !== 'object' || chunks === null) {
      return malformed;
    }
    return {
      ok: true,
      epoch,
      header,
      chunks: chunks as AsyncIterable<Uint8Array>,
      release: release as () => unknown,
      copy: delivery,
    };
  } catch {
    return malformed;
  }
}

const SHA256 = /^[0-9a-f]{64}$/;
const CACHES: readonly SavedCopyStatus['caches'][] = ['none', 'current', 'kept'];

function position(value: unknown): SavedPosition | null {
  if (typeof value !== 'object' || value === null) return null;
  const { sheet, row, col, reason } = value as Partial<Record<keyof SavedPosition, unknown>>;
  if (!isCount(sheet) || !isCount(row) || !isCount(col)) return null;
  if (typeof reason !== 'string' || !isUnsupportedReason(reason)) return null;
  return Object.freeze({ sheet, row, col, reason });
}

/**
 * The status of a saved header for a save of `revision` with a bound of `maxBytes`, or null. The
 * copy has at least one byte and at most `maxBytes`.
 */
export function savedStatus(
  header: unknown,
  revision: number,
  maxBytes: number
): SavedCopyStatus | null {
  try {
    if (typeof header !== 'object' || header === null) return null;
    const fields = header as Record<string, unknown>;
    const { ok, caches, incomplete, written, unresolved, listed, uncached, bytes, sha256 } = fields;
    if (ok !== true || fields.revision !== revision) return null;
    if (!CACHES.some((c) => c === caches)) return null;
    if (incomplete !== null && typeof incomplete !== 'boolean') return null;
    if (!isCount(written) || !isCount(uncached)) return null;
    if (unresolved !== null && !isCount(unresolved)) return null;
    if (!isCount(bytes) || bytes < 1 || bytes > maxBytes) return null;
    if (typeof sha256 !== 'string' || !SHA256.test(sha256)) return null;
    if (!Array.isArray(listed)) return null;
    const count = listed.length;
    if (count > MAX_LISTED_UNRESOLVED) return null;
    const positions: SavedPosition[] = [];
    for (let i = 0; i < count; i += 1) {
      const p = position(listed[i]);
      if (p === null) return null;
      positions.push(p);
    }
    return Object.freeze({
      revision,
      caches: caches as SavedCopyStatus['caches'],
      incomplete,
      written,
      unresolved,
      listed: Object.freeze(positions),
      uncached,
      bytes,
      sha256,
    });
  } catch {
    return null;
  }
}
