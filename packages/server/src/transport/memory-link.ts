/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * An in-memory pair of byte links for trusted synthetic tests. Delivery is manual, so a test
 * decides when bytes cross. It copies each write, as a process boundary does. It can split
 * delivery into small chunks, model a pipe of fixed capacity, hold one direction to model a
 * peer that stops reading, and sever both sides to model an abrupt exit.
 */
import type { ByteLink, ByteLinkHandlers } from './link';

export type MemorySide = 'a' | 'b';

export interface MemoryLinkPairOptions {
  /** The largest chunk that one `data` event delivers. Default: whole writes. */
  readonly chunkBytes?: number;
  /** Queued bytes at which `write` returns false. Default 64 KiB, as a pipe. */
  readonly pipeBytes?: number;
}

export interface MemoryLinkPair {
  readonly a: ByteLink;
  readonly b: ByteLink;
  /** Delivers queued bytes in both directions, except held ones. Returns the writes moved. */
  deliver(): number;
  /** Delivers and yields to the event loop until nothing moves. Returns the writes moved. */
  settle(maxRounds?: number): Promise<number>;
  /** Holds or releases delivery toward one side. */
  hold(toward: MemorySide, held: boolean): void;
  /** Queued bytes toward one side. */
  queuedBytes(toward: MemorySide): number;
  /** Ends both sides at once and drops queued bytes, as an abrupt exit does. */
  sever(): void;
}

interface Pending {
  readonly bytes: Uint8Array;
  readonly written: () => void;
}

interface End {
  readonly bytes: null;
}

class MemoryEnd implements ByteLink {
  handlers: ByteLinkHandlers | null = null;
  /** Writes toward the peer. */
  readonly queue: (Pending | End)[] = [];
  queued = 0;
  needDrain = false;
  closed = false;
  ended = false;
  held = false;

  constructor(private readonly pipeBytes: number) {}

  start(handlers: ByteLinkHandlers): void {
    if (this.handlers !== null) throw new Error('A byte link starts once.');
    this.handlers = handlers;
  }

  write(chunks: readonly Uint8Array[], written: () => void): boolean {
    if (this.closed) return false;
    let length = 0;
    for (const chunk of chunks) length += chunk.length;
    const bytes = new Uint8Array(length);
    let offset = 0;
    for (const chunk of chunks) {
      bytes.set(chunk, offset);
      offset += chunk.length;
    }
    this.queue.push({ bytes, written });
    this.queued += length;
    if (this.queued >= this.pipeBytes) this.needDrain = true;
    return !this.needDrain;
  }

  end(): void {
    if (this.closed) return;
    this.closed = true;
    this.queue.push({ bytes: null });
  }

  destroy(): void {
    if (this.closed && this.queue.length === 0) return;
    this.closed = true;
    this.queue.length = 0;
    this.queued = 0;
    this.queue.push({ bytes: null });
  }
}

export function createMemoryLinkPair(options: MemoryLinkPairOptions = {}): MemoryLinkPair {
  const chunkBytes = options.chunkBytes ?? Infinity;
  const pipeBytes = options.pipeBytes ?? 64 * 1024;
  const a = new MemoryEnd(pipeBytes);
  const b = new MemoryEnd(pipeBytes);

  const move = (from: MemoryEnd, to: MemoryEnd): number => {
    let moved = 0;
    while (from.queue.length > 0 && !to.held && to.handlers !== null && !to.ended) {
      const item = from.queue.shift() as Pending | End;
      if (item.bytes === null) {
        to.ended = true;
        to.handlers.end();
        break;
      }
      moved += 1;
      from.queued -= item.bytes.length;
      item.written();
      for (let offset = 0; offset < item.bytes.length && !to.ended; offset += chunkBytes) {
        to.handlers.data(
          item.bytes.subarray(offset, Math.min(item.bytes.length, offset + chunkBytes))
        );
      }
    }
    if (from.needDrain && from.queued < pipeBytes && !from.closed) {
      from.needDrain = false;
      from.handlers?.drain();
    }
    return moved;
  };

  const deliver = (): number => move(a, b) + move(b, a);

  return {
    a,
    b,
    deliver,
    async settle(maxRounds = 10_000) {
      let total = 0;
      let quiet = 0;
      for (let round = 0; round < maxRounds && quiet < 3; round += 1) {
        const moved = deliver();
        total += moved;
        quiet = moved === 0 ? quiet + 1 : 0;
        await new Promise<void>((resolve) => setImmediate(resolve));
      }
      return total;
    },
    hold(toward, held) {
      (toward === 'a' ? a : b).held = held;
    },
    queuedBytes(toward) {
      return (toward === 'a' ? b : a).queued;
    },
    sever() {
      for (const [self, peer] of [
        [a, b],
        [b, a],
      ] as const) {
        self.closed = true;
        self.queue.length = 0;
        self.queued = 0;
        if (!peer.ended && peer.handlers !== null) {
          peer.ended = true;
          peer.handlers.end();
        }
      }
    },
  };
}
