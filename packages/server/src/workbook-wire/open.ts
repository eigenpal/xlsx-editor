/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The open replay stream (server-workbook-calculation, design section 5). The supervisor encodes
 * one durable journal replay with `encodeOpenStream`. The worker decodes it with
 * `createOpenDecoder` and gets the checked checkpoint body, then one command at a time. Nothing
 * here calculates, and nothing reads the workbook content.
 */
export {
  OPEN_BASE_END_BYTES,
  OPEN_BEGIN_BYTES,
  OPEN_COMMAND_FIXED_BYTES,
  OPEN_COMPOUND_PREFIX_BYTES,
  OPEN_END_BYTES,
  OPEN_FRAME_HEADER_BYTES,
  OPEN_GENERATION_BYTES,
  OPEN_MAX_RECEIPT_WINDOW,
  OPEN_TAGS,
} from './open-frame.ts';
export type {
  OpenBodyKind,
  OpenDecodeLimits,
  OpenDecodeResult,
  OpenEncodeOutcome,
  OpenReplayCommand,
  OpenReplaySink,
  OpenStreamHead,
  OpenStreamLimits,
  OpenStreamRefusal,
  OpenStreamTotals,
} from './open-types.ts';
export { validLimits as validOpenStreamLimits, validReceiptWindow } from './open-types.ts';
export { encodeOpenStream, openStreamBytes } from './open-encode.ts';
export { createOpenDecoder, decodeOpenStream, type OpenStreamDecoder } from './open-decode.ts';
