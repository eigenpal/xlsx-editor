/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The production writer handlers of one worker (server tasks 2.3 and 2.4). This file only binds
 * the modules: the writer (`writer.ts`), the command processor (`workbook-command/worker.ts`), the
 * open stream decoder (`workbook-wire/open.ts`), the write and confirm codecs
 * (`workbook-wire/write.ts`), and the save modules: the result ledger
 * (`workbook-results/ledger.ts`), the save copy (`workbook-save/save-copy.ts`) and the save codecs
 * (`workbook-wire/save.ts`). The session rules, their state and its disposal are in
 * `handler-core.ts`. Only an explicit request enters the calculation handler.
 */
import { createHash } from 'node:crypto';
import { commandProcessor } from '../workbook-command/worker';
import { createResultLedger } from '../workbook-results/ledger';
import { serveCalculation } from './calculation-handler';
import { MAX_SAVE_BYTES, saveWorkbookCopy } from '../workbook-save/save-copy';
import { createOpenDecoder } from '../workbook-wire/open';
import {
  SAVE_COMMAND_BYTES,
  SAVE_HEADER_BYTES,
  decodeSaveCommand,
  encodeSaveHeader,
} from '../workbook-wire/save';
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
  type WriterHandlerHooks,
  type WriterHandlerLimits,
  type WriterHandlerPorts,
  type WriterHandlers,
  type WriterSavePorts,
  createWriterHandlers,
} from './handler-core';
import { openWriter } from './writer';

export {
  GENERATION_BYTES,
  generationText,
  type WriterHandlerCounters,
  type WriterHandlerHooks,
  type WriterHandlerLimits,
  type WriterHandlers,
} from './handler-core';

/** The prepare outcome of the production processor. */
type Outcome = Awaited<ReturnType<NonNullable<ReturnType<typeof commandProcessor>>['prepare']>>;

const SAVE_PORTS: WriterSavePorts = Object.freeze({
  createLedger: createResultLedger,
  saveCopy: saveWorkbookCopy,
  decodeSaveCommand,
  encodeSaveHeader,
  // The digest of the file, on this worker, as for the open stream and the commands.
  sha256: (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex'),
  saveCommandBytes: SAVE_COMMAND_BYTES,
  saveHeaderBytes: SAVE_HEADER_BYTES,
  maxSaveBytes: MAX_SAVE_BYTES,
});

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
  save: SAVE_PORTS,
  calculate: serveCalculation,
});

/**
 * The writer handlers of one worker: `open`, `view`, `write`, `confirm` and `save`. `hooks` are
 * for trusted in-process tests only; the worker payload passes none.
 */
export function writerHandlers(
  limits: WriterHandlerLimits,
  hooks?: WriterHandlerHooks
): WriterHandlers {
  if (hooks?.ledgerMade === undefined) return createWriterHandlers(limits, PORTS);
  return createWriterHandlers(limits, {
    ...PORTS,
    save: { ...SAVE_PORTS, ledgerMade: hooks.ledgerMade },
  });
}
