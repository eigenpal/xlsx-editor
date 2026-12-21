/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The byte link under a transport connection, and its adapter for Node.js streams (worker
 * stdio). A link moves opaque bytes. It does not frame, buffer without bound or retry.
 */
import type { Readable, Writable } from 'node:stream';

/** Events from a link. Each fires only while the link is live. */
export interface ByteLinkHandlers {
  data(chunk: Uint8Array): void;
  /** The link can take more bytes after a `write` that returned false. */
  drain(): void;
  /** The peer ended its side. */
  end(): void;
  error(): void;
}

/** A bidirectional byte link. */
export interface ByteLink {
  /** Starts delivery. Call it once. */
  start(handlers: ByteLinkHandlers): void;
  /**
   * Writes the chunks in order. `written` runs once when the bytes leave this process's buffers.
   * Returns false when the caller must wait for `drain` before its next data write.
   */
  write(chunks: readonly Uint8Array[], written: () => void): boolean;
  /** Flushes queued bytes, then ends this side. */
  end(): void;
  /** Stops at once and drops queued bytes. */
  destroy(): void;
}

/**
 * Adapts a readable and a writable byte stream, such as a child's stdout and stdin, or a
 * worker's stdin and stdout. Both streams must be in byte mode. A string or object chunk is a
 * link error. On Linux, `process.stdout` on a pipe writes synchronously, so a supervisor that
 * stops reading also stops the worker's event loop. A worker that must keep reading cancel
 * frames while its output is blocked needs an asynchronous pipe, such as an extra descriptor
 * opened as a socket.
 */
export function nodeStreamLink(readable: Readable, writable: Writable): ByteLink {
  let handlers: ByteLinkHandlers | null = null;
  let live = true;
  const fire = (event: 'drain' | 'end' | 'error'): void => {
    if (!live || handlers === null) return;
    if (event !== 'drain') live = false;
    handlers[event]();
  };
  const onData = (chunk: unknown): void => {
    if (!live || handlers === null) return;
    if (!(chunk instanceof Uint8Array)) {
      fire('error');
      return;
    }
    handlers.data(chunk);
  };
  const onEnd = (): void => fire('end');
  const onError = (): void => fire('error');
  const onDrain = (): void => fire('drain');
  const detach = (): void => {
    readable.off('data', onData);
    readable.off('end', onEnd);
    readable.off('error', onError);
    writable.off('drain', onDrain);
    writable.off('error', onError);
    writable.off('close', onEnd);
  };
  return {
    start(next) {
      if (handlers !== null) throw new Error('A byte link starts once.');
      handlers = next;
      if (readable.readableObjectMode || writable.writableObjectMode) {
        fire('error');
        return;
      }
      readable.on('data', onData);
      readable.on('end', onEnd);
      readable.on('error', onError);
      writable.on('drain', onDrain);
      writable.on('error', onError);
      writable.on('close', onEnd);
    },
    write(chunks, written) {
      if (!live || writable.destroyed || writable.writableEnded) return false;
      let ready = true;
      chunks.forEach((chunk, index) => {
        const last = index === chunks.length - 1;
        ready =
          writable.write(
            chunk,
            last
              ? (error?: Error | null) => {
                  if (error == null) written();
                }
              : undefined
          ) && ready;
      });
      return ready;
    },
    end() {
      live = false;
      detach();
      if (!writable.writableEnded) writable.end();
    },
    destroy() {
      live = false;
      detach();
      writable.destroy();
      readable.destroy();
    },
  };
}
