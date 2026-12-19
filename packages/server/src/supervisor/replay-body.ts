/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Held client replies. A client reply reaches its sink only after the executor decided the
 * operation, so a cancelled, expired or lost operation never shows a result. The runner reads
 * the reply pages into memory as they arrive, bounded by the request's reply limit, and returns
 * each page credit at once. After the decision it gives the sink a replay of those bytes. The
 * replay holds no transport page, so a slow consumer holds no worker, exchange or credit.
 */
import type { ChannelName } from '../transport/types';
import type { BodyRead, IncomingBody, Page } from '../transport/incoming';

/** Reads every page of `body`. Returns null when it aborts or exceeds `maxBytes`. */
export async function holdReply(
  body: IncomingBody,
  maxBytes: number
): Promise<readonly Uint8Array[] | null> {
  if (body.declaredMaxBytes > maxBytes) {
    body.discard();
    return null;
  }
  const pages: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const read = await body.next();
    if (read.kind === 'end') return pages;
    if (read.kind === 'aborted') return null;
    const length = read.page.length;
    if (length > maxBytes - total) {
      read.page.release();
      body.discard();
      return null;
    }
    pages.push(read.page.bytes.slice());
    total += length;
    read.page.release();
  }
}

class HeldPage implements Page {
  #bytes: Uint8Array | null;
  readonly length: number;
  constructor(bytes: Uint8Array) {
    this.#bytes = bytes;
    this.length = bytes.length;
  }
  get bytes(): Uint8Array {
    if (this.#bytes === null) throw new Error('page released');
    return this.#bytes;
  }
  release(): boolean {
    if (this.#bytes === null) return false;
    this.#bytes = null;
    return true;
  }
}

/** A body over held pages, with the transport body interface. */
export function replayBody(
  channel: ChannelName,
  metadata: Uint8Array,
  pages: readonly Uint8Array[]
): IncomingBody {
  const queue = [...pages];
  const declaredMaxBytes = pages.reduce((n, p) => n + p.length, 0);
  let discarded = false;
  return {
    channel,
    metadata: metadata.slice(),
    declaredMaxBytes,
    next: async (): Promise<BodyRead> => {
      const bytes = discarded ? undefined : queue.shift();
      if (bytes === undefined) return { kind: 'end' };
      return { kind: 'page', page: new HeldPage(bytes) };
    },
    discard: () => {
      discarded = true;
      queue.length = 0;
    },
  };
}
