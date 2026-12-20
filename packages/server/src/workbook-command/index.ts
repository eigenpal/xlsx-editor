/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The ordered client command boundary of a connected workbook session. Internal to the server:
 * the package entry does not export it, and there is no published wire format yet.
 */
export type * from './types';
export { DEFAULT_COMMAND_LIMITS, commandLimits, type CommandLimits } from './limits';
export { operationClass, storeOps, type OperationClass } from './operations';
export {
  COMMAND_PROTOCOL,
  MAX_CELL_TEXT,
  MAX_SELECTION_RANGES,
  decodeCommand,
  isSessionGeneration,
} from './decode';
export { encodeCommand, encodeSnapshot } from './encode';
export { contentDigest, webCryptoDigest } from './digest';
export { decodeRecord, decodeSnapshot, encodeRecord } from './record';
export { ReceiptWindow, type CommandCounters, type CommandTicket, type Preflight } from './window';
