/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Replay for a worker restore: the base checkpoint body in bounded pieces, then every command
// after the base in sequence order. It keeps no index: it reads the frames again from the end of
// the base, so its memory does not grow with the journal. It checks every frame and the base
// digest again, because the bytes can change on storage after the open scan.
import { createHash } from 'node:crypto';
import { COMMAND_PREFIX_BYTES, DIGEST_BYTES, readU64At, sameBytes } from './frame.ts';
import type { JournalRegion } from './region.ts';
import { type CheckpointRef, copyBytes, readFrame } from './scan.ts';
import type { JournalLimits, ReplayItem } from './types.ts';

/** `end` is the durable size when the replay starts, or -1 for a closed journal. */
export async function* replayJournal(
  region: JournalRegion,
  limits: JournalLimits,
  base: CheckpointRef,
  end: number
): AsyncGenerator<ReplayItem> {
  if (end < 0) {
    yield { kind: 'failed', reason: 'closed' };
    return;
  }
  const hash = createHash('sha256');
  const bodyEnd = base.bodyOffset + base.bodyBytes;
  /** Compares the body digest with the `checkpoint-end` frame. */
  const verify = async (): Promise<ReplayItem | null> => {
    const endFrame = await readFrame(region, bodyEnd, base.endOffset, limits);
    if (endFrame.kind !== 'frame') {
      return { kind: 'failed', reason: endFrame.kind === 'read' ? 'read' : 'corrupt' };
    }
    const digest = new Uint8Array(hash.digest());
    return sameBytes(digest, endFrame.payload.subarray(0, DIGEST_BYTES))
      ? null
      : { kind: 'failed', reason: 'digest' };
  };
  if (base.bodyBytes === 0) {
    const failed = await verify();
    if (failed !== null) {
      yield failed;
      return;
    }
  }
  for (let at = base.bodyOffset; at < bodyEnd;) {
    const n = Math.min(limits.chunkBytes, bodyEnd - at);
    const read = await region.read(at, n);
    if (read === null || read.byteLength !== n) {
      yield { kind: 'failed', reason: 'read' };
      return;
    }
    // A copy: the last piece waits for the digest check, whose read can reuse the region's buffer.
    const bytes = copyBytes(read);
    hash.update(bytes);
    at += n;
    // The last piece is held back until the digest matches.
    const failed = at === bodyEnd ? await verify() : null;
    if (failed !== null) {
      yield failed;
      return;
    }
    yield { kind: 'base', revision: base.revision, bytes };
  }
  for (let at = base.endOffset; at < end;) {
    const f = await readFrame(region, at, end, limits);
    if (f.kind !== 'frame') {
      yield { kind: 'failed', reason: f.kind === 'read' ? 'read' : 'corrupt' };
      return;
    }
    at = f.end;
    if (f.header.kind === 'checkpoint-begin') {
      // A pending checkpoint: skip its body and its end frame.
      const declared = readU64At(f.payload, 0);
      if (declared < 0) {
        yield { kind: 'failed', reason: 'corrupt' };
        return;
      }
      const endFrame = await readFrame(region, at + declared, end, limits);
      if (endFrame.kind !== 'frame') {
        yield { kind: 'failed', reason: endFrame.kind === 'read' ? 'read' : 'corrupt' };
        return;
      }
      at = endFrame.end;
      continue;
    }
    if (f.header.kind !== 'command') continue;
    yield {
      kind: 'command',
      sequence: f.header.sequence,
      revision: f.header.revision,
      requestId: readU64At(f.payload, 0),
      payload: f.payload.slice(COMMAND_PREFIX_BYTES),
    };
  }
}
