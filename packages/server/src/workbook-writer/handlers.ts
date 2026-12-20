/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The production writer handlers of one worker (server task 2.3). This file only binds the
 * modules: the writer (`writer.ts`), the command processor (`workbook-command/worker.ts`), the
 * open stream decoder (`workbook-wire/open.ts`) and the write and confirm codecs
 * (`workbook-wire/write.ts`). The session rules, their state and its disposal are in
 * `handler-core.ts`. Nothing here calculates.
 */
import { createHash } from 'node:crypto';
import { commandProcessor } from '../workbook-command/worker';
import { createOpenDecoder } from '../workbook-wire/open';
import {
  CONFIRM_BODY_BYTES,
  CONFIRM_REPLY_BYTES,
  WRITE_INPUT_MAX_BYTES,
  WRITE_RECORD_MAX_BYTES,
  WRITE_REPLY_MAX_BYTES,
  decodeConfirmBody,
  encodeConfirmReply,
  encodeWriteReply,
} from '../workbook-wire/write';
import {
  type WriterHandlerLimits,
  type WriterHandlerPorts,
  type WriterHandlers,
  createWriterHandlers,
} from './handler-core';
import { openWriter } from './writer';

export {
  GENERATION_BYTES,
  generationText,
  type WriterHandlerCounters,
  type WriterHandlerLimits,
  type WriterHandlers,
} from './handler-core';

/** The prepare outcome of the production processor. */
type Outcome = Awaited<ReturnType<NonNullable<ReturnType<typeof commandProcessor>>['prepare']>>;

const PORTS: WriterHandlerPorts<Outcome> = Object.freeze({
  openWriter: (bytes: Uint8Array, revision: number) => openWriter(bytes, revision),
  // Compute bounded command digests on this worker, as for the open stream.
  // This also keeps a wait for a separate digest thread out of the edit clock.
  processor: ((writer, generation, options) =>
    commandProcessor(writer, generation, {
      ...options,
      digest: async (bytes) => new Uint8Array(createHash('sha256').update(bytes).digest()),
    })) satisfies WriterHandlerPorts<Outcome>['processor'],
  openDecoder: createOpenDecoder,
  encodeWriteReply,
  decodeConfirmBody,
  encodeConfirmReply,
  writeInputMaxBytes: WRITE_INPUT_MAX_BYTES,
  writeReplyMaxBytes: WRITE_REPLY_MAX_BYTES,
  recordMaxBytes: WRITE_RECORD_MAX_BYTES,
  confirmBodyBytes: CONFIRM_BODY_BYTES,
  confirmReplyBytes: CONFIRM_REPLY_BYTES,
});

/** The writer handlers of one worker: `open`, `view`, `write` and `confirm`. */
export function writerHandlers(limits: WriterHandlerLimits): WriterHandlers {
  return createWriterHandlers(limits, PORTS);
}
