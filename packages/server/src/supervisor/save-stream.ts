/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The supervisor end of a save reply (server task 2.4; design section 5, "stream the output into
 * a temporary object, and publish only after success and a revision check"). The worker sends a
 * fixed save header, then the exact saved file for a success, and nothing after a refusal.
 *
 * `receiveSave` reads the reply once, as `maintenance.ts` reads a checkpoint:
 *
 * - It reads exactly `SAVE_HEADER_BYTES` first. The header can be split across pages, and its
 *   last page can also hold the first file bytes. It copies only those header bytes.
 * - It decodes the header with the canonical codec, which refuses any shape outside its rules. It
 *   then checks the header against the command: the revision, the output bound, the declared body,
 *   and every listed position against the sheet count of the session summary.
 * - It appends only file bytes to the empty save access, in writes of at most `ioChunkBytes`. It
 *   holds at most one page, and releases it before it takes the next one. It refuses at the first
 *   page past the claimed length.
 * - At the end it checks the length and the SHA-256 against the header, and then syncs.
 *
 * It checks `active()`, the access and the extent again after each wait. Any broken condition
 * gives null and discards the rest of the body. A refusal header with no file is a valid reply
 * and is returned as it is. The caller owns the save lease and its release on every path.
 */
import { createHash } from 'node:crypto';
import type { RegionAccess } from '../residency/storage-ledger';
import type { IncomingBody, Page } from '../transport/incoming';
import { SAVE_HEADER_BYTES, decodeSaveHeader } from '../workbook-wire/save';
import type { CopyFailure, SaveHeader } from '../workbook-wire/save-types';

const positive = (n: number): boolean => Number.isSafeInteger(n) && n > 0;

/**
 * The refusals that the worker gives before it compares the command revision with its own, or
 * because they differ. They state the committed revision of the worker, which can differ from the
 * command revision. Every other refusal and every success state the command revision.
 */
const WORKER_REVISION: ReadonlySet<CopyFailure> = new Set(['stale-revision', 'lease-lost', 'busy']);

/** The one page that the reader holds. The caller releases it on every path. */
interface Held {
  page: Page | null;
  ended: boolean;
}

/**
 * True when a header that the codec accepted fits this command and this session. The codec owns
 * the shape: codes, ranges, the digest form, the order and the relations of the counts. This
 * check owns what only the supervisor knows: the command revision, the output bound, the declared
 * body and the sheet count of the session summary.
 */
function fits(h: SaveHeader, revision: number, maxBytes: number, sheets: number, declared: number) {
  if (!h.ok) return h.revision === revision || WORKER_REVISION.has(h.failure);
  return (
    h.revision === revision &&
    h.bytes <= maxBytes &&
    SAVE_HEADER_BYTES + h.bytes <= declared &&
    h.listed.every((p) => p.sheet < sheets)
  );
}

async function receive(
  held: Held,
  body: IncomingBody,
  access: RegionAccess,
  headerRevision: number,
  maxBytes: number,
  sheets: number,
  ioChunkBytes: number,
  active: () => boolean
): Promise<SaveHeader | null> {
  if (
    !positive(headerRevision) ||
    !positive(maxBytes) ||
    !Number.isSafeInteger(SAVE_HEADER_BYTES + maxBytes) ||
    !positive(sheets) ||
    !positive(ioChunkBytes)
  ) {
    return null;
  }
  if (!active() || access.revoked || access.size !== 0 || maxBytes > access.capacity) return null;
  const declared = body.declaredMaxBytes;
  // The reply limit includes the fixed header.
  if (!Number.isSafeInteger(declared) || declared < SAVE_HEADER_BYTES) return null;
  if (declared > SAVE_HEADER_BYTES + maxBytes) return null;

  const head = new Uint8Array(SAVE_HEADER_BYTES);
  const hash = createHash('sha256');
  let filled = 0;
  let header: SaveHeader | null = null;
  let written = 0;
  for (;;) {
    const read = await body.next();
    if (read.kind === 'page') held.page = read.page;
    if (!active() || read.kind === 'aborted') return null;
    if (read.kind === 'end') {
      held.ended = true;
      break;
    }
    const bytes = read.page.bytes;
    let at = 0;
    if (header === null) {
      at = Math.min(SAVE_HEADER_BYTES - filled, bytes.length);
      head.set(bytes.subarray(0, at), filled);
      filled += at;
      if (filled === SAVE_HEADER_BYTES) {
        header = decodeSaveHeader(head);
        if (header === null || !fits(header, headerRevision, maxBytes, sheets, declared)) {
          return null;
        }
      }
    }
    if (at < bytes.length) {
      // A refusal carries no file. A success carries exactly its claimed length.
      if (header === null || !header.ok || bytes.length - at > header.bytes - written) return null;
      while (at < bytes.length) {
        const slice = bytes.subarray(at, Math.min(bytes.length, at + ioChunkBytes));
        if (!active() || access.revoked) return null;
        const appended = await access.append(slice);
        if (
          !active() ||
          !appended.ok ||
          appended.value.offset !== written ||
          appended.value.length !== slice.length ||
          access.size !== written + slice.length
        ) {
          return null;
        }
        hash.update(slice);
        written += slice.length;
        at += slice.length;
      }
    }
    read.page.release();
    held.page = null;
  }

  if (header === null) return null;
  if (!header.ok) {
    return written === 0 && access.size === 0 && !access.revoked && active() ? header : null;
  }
  if (written !== header.bytes || hash.digest('hex') !== header.sha256) return null;
  if (!active() || access.revoked) return null;
  const synced = await access.sync();
  if (!synced.ok || !active() || access.revoked || access.size !== written) return null;
  return header;
}

/**
 * Reads one save reply into the empty save access. `maxBytes` bounds the file and excludes the
 * fixed header. `sheets` is the sheet count of the session summary. `active` is the fence of the
 * caller: it must turn false when the request is cancelled, the resident incarnation changes or
 * the lease is lost. It is read before the first read and again after every wait. Gives the
 * checked header, a refusal header only when no file byte followed, or null for any broken
 * condition. It never releases the save lease.
 */
export async function receiveSave(
  body: IncomingBody,
  access: RegionAccess,
  headerRevision: number,
  maxBytes: number,
  sheets: number,
  ioChunkBytes: number,
  active: () => boolean
): Promise<SaveHeader | null> {
  const held: Held = { page: null, ended: false };
  let header: SaveHeader | null = null;
  try {
    header = await receive(
      held,
      body,
      access,
      headerRevision,
      maxBytes,
      sheets,
      ioChunkBytes,
      active
    );
  } catch {
    header = null;
  } finally {
    held.page?.release();
    held.page = null;
    if (!held.ended) body.discard();
  }
  return header;
}
