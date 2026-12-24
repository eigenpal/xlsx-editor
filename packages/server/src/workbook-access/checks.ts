/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Pure parts of the workbook access facade: the one-read
 * checks of backend replies, and small promise helpers. No state, no I/O.
 */

import { isResourceFailure } from './types.ts';
import type { AccessFailure } from './types.ts';

export const isCount = (value: unknown): value is number =>
  typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;

/** A backend reply, read once. Anything that is not a well-formed reply is a failure. */
export type Reply<T> =
  | { readonly ok: true; readonly epoch: number; readonly revision: number; readonly value: T }
  | { readonly ok: false; readonly failure: AccessFailure };

/**
 * The host receives fixed codes for resource limits, quarantine, capacity and cancellation.
 * Free text and unknown backend reasons become `backend-failed`.
 */
export function backendFailure(failure: unknown): AccessFailure {
  if (isResourceFailure(failure)) return failure;
  switch (failure) {
    case 'busy':
      return 'busy';
    case 'limits':
      return 'limit-exceeded';
    case 'capacity':
      return 'capacity';
    case 'cancelled':
      return 'cancelled';
    default:
      return 'backend-failed';
  }
}

export function readReply<T>(reply: unknown, field: 'summary' | 'page'): Reply<T> {
  try {
    if (typeof reply !== 'object' || reply === null)
      return { ok: false, failure: 'backend-failed' };
    const fields = reply as Record<string, unknown>;
    const ok = fields.ok;
    if (ok === false) return { ok: false, failure: backendFailure(fields.failure) };
    const epoch = fields.epoch;
    const revision = fields.revision;
    if (ok !== true || !isCount(epoch) || !isCount(revision)) {
      return { ok: false, failure: 'backend-failed' };
    }
    // A success must carry its summary or page as an own property with a value. It is read
    // once: the value that passed the check is the value delivered.
    if (!Object.hasOwn(fields, field)) return { ok: false, failure: 'backend-failed' };
    const value = fields[field];
    if (value === undefined) return { ok: false, failure: 'backend-failed' };
    return { ok: true, epoch, revision, value: value as T };
  } catch {
    return { ok: false, failure: 'backend-failed' };
  }
}

/** The writer generation of a session: 16 bytes as 32 lowercase hexadecimal characters. */
const WRITER_GENERATION = /^[0-9a-f]{32}$/;

/**
 * The `generation` of an editable open reply, read once, or `null` when it is absent or not a
 * writer generation. It becomes the handle generation exactly.
 */
export function writerGeneration(reply: unknown): string | null {
  try {
    if (typeof reply !== 'object' || reply === null) return null;
    const generation = (reply as Record<string, unknown>).generation;
    return typeof generation === 'string' && WRITER_GENERATION.test(generation) ? generation : null;
  } catch {
    return null;
  }
}

/** A backend write reply, read once. */
export type WriteReply<Answer, Summary> =
  | {
      readonly ok: true;
      readonly epoch: number;
      readonly revision: number | null;
      readonly answer: Answer;
      readonly summary: Summary;
    }
  | { readonly ok: false; readonly failure: AccessFailure; readonly revision?: number };

/** The two edit codes pass through. Every other failure maps as for an open or a read. */
function editFailure(failure: unknown): AccessFailure {
  return failure === 'uncertain' || failure === 'write-capacity'
    ? failure
    : backendFailure(failure);
}

export function writeReply<Answer, Summary>(reply: unknown): WriteReply<Answer, Summary> {
  const malformed = { ok: false, failure: 'backend-failed' } as const;
  try {
    if (typeof reply !== 'object' || reply === null) return malformed;
    const fields = reply as Record<string, unknown>;
    const ok = fields.ok;
    if (ok === false) {
      const failure = editFailure(fields.failure);
      const at = failure === 'write-capacity' ? fields.revision : undefined;
      return isCount(at) ? { ok: false, failure, revision: at } : { ok: false, failure };
    }
    const epoch = fields.epoch;
    const revision = fields.revision;
    if (ok !== true || !isCount(epoch) || (revision !== null && !isCount(revision))) {
      return malformed;
    }
    // Own properties with a value, each read once, as for a summary or a page.
    if (!Object.hasOwn(fields, 'answer') || !Object.hasOwn(fields, 'summary')) return malformed;
    const answer = fields.answer;
    const summary = fields.summary;
    if (answer === undefined || summary === undefined) return malformed;
    return { ok: true, epoch, revision, answer: answer as Answer, summary: summary as Summary };
  } catch {
    return malformed;
  }
}

/** A close attempt for a session that is already gone. */
export const CLOSED: Promise<boolean> = Promise.resolve(true);

/** Settles after the current turn of the event loop, when every queued microtask has run. */
export const nextTurn = (): Promise<void> =>
  new Promise((done) => {
    setTimeout(done, 0);
  });

/** A promise that the caller settles, for work that a close must wait for. */
export function tracker(): { readonly promise: Promise<void>; settle(): void } {
  let settle!: () => void;
  const promise = new Promise<void>((done) => {
    settle = done;
  });
  return { promise, settle };
}
