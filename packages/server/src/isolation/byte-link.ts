/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The byte link that the isolation layer gives to the payload transport, on both sides of a
 * worker (server-workbook-calculation, design section 6, "Transport"). The shape is the
 * transport's link contract: the transport connection takes it as its byte link. The isolation
 * layer moves opaque bytes in data records. It does not frame, interpret or retain them.
 * This module imports nothing, because the worker bundle includes it.
 */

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
   * Writes the chunks in order. `written` runs once when the bytes leave this process's
   * buffers. Returns false when the caller must wait for `drain` before its next data write.
   */
  write(chunks: readonly Uint8Array[], written: () => void): boolean;
  /** Flushes queued bytes, then ends this side. */
  end(): void;
  /** Stops at once. */
  destroy(): void;
}
