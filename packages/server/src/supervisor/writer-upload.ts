/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal retains the original upload and every accepted command. It adds framing,
// receipts and fencing bytes. The retry key uses only the verified original upload, so a
// new generation cannot reset the allowance for repeated attempts on the same input.
import { createHash, randomBytes } from 'node:crypto';
import type { JournalStorage } from '../journal/storage';
import type { LaunchContext } from '../residency/hooks';
import type { WriterStorage } from './writer-storage';
import {
  type DurableRecord,
  type InputRefusal,
  type StageBounds,
  ENDED,
  MAX_EMPTY_CHUNKS,
  closeSource,
  copyChunk,
} from './workbook-io';

export type WriterUpload =
  | { ok: true; record: DurableRecord; storage: JournalStorage; inputDigest: string }
  | { ok: false; reason: InputRefusal };

/**
 * Stream the guarded source into the journal in one pass. The deadline covers the
 * entire operation including durable sync, even if the source never supplies a chunk.
 */
export async function uploadWriter(
  writers: WriterStorage,
  context: LaunchContext,
  declaredBytes: number,
  iterator: AsyncIterator<unknown>,
  { deadline, maxBytes, chunkBytes }: StageBounds
): Promise<WriterUpload> {
  const hash = createHash('sha256');
  let reason: InputRefusal = 'input-storage';
  let complete = false;
  async function* bytes(): AsyncIterable<Uint8Array> {
    let empty = 0;
    let length = 0;
    while (deadline.refusal === null) {
      reason = 'input-incomplete';
      const next = await iterator.next();
      if (deadline.refusal !== null || !next || typeof next !== 'object') break;
      if (next.done === true) {
        if (length !== declaredBytes) break;
        complete = true;
        reason = 'input-storage';
        return;
      }
      const part = copyChunk(next.value, Math.min(declaredBytes, maxBytes) - length);
      if (part === 'too-large') {
        reason = 'input-too-large';
        break;
      }
      if (!part || deadline.refusal !== null) break;
      if (part.length === 0) {
        if (++empty > MAX_EMPTY_CHUNKS) break;
        continue;
      }
      empty = 0;
      reason = 'input-storage';
      for (let offset = 0; offset < part.length; offset += chunkBytes) {
        if (deadline.refusal !== null) throw new Error('upload stopped');
        const chunk = part.subarray(offset, Math.min(part.length, offset + chunkBytes));
        hash.update(chunk);
        length += chunk.length;
        yield chunk;
      }
    }
    throw new Error('upload incomplete');
  }
  try {
    const made = await deadline.run(() =>
      writers.create(context, randomBytes(16), { declaredBytes, bytes: bytes() })
    );
    if (made !== ENDED && made !== null && complete && deadline.refusal === null)
      return { ok: true, ...made, inputDigest: hash.digest('hex') };
  } catch {
    // The operation has a fixed failure code. Do not retain source or storage errors.
  } finally {
    if (!complete) closeSource(iterator);
  }
  return { ok: false, reason: deadline.refusal ?? reason };
}
