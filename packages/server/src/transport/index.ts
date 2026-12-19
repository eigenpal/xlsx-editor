/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The bounded worker transport (server-workbook-calculation task 1.3, design section 6). This
 * entry is internal to the package. The package entry does not export it yet.
 */
export { InFlightBudget, type BudgetCounters, type BudgetReservation } from './budget';
export { createManualClock, systemClock, type ManualClock, type TransportClock } from './clock';
export { createTransportConnection } from './connection';
export type {
  ConnectionRefusal,
  ConnectionState,
  TransportConnection,
  TransportConnectionOptions,
} from './connection-parts';
export type {
  IncomingRequest,
  OutgoingExchange,
  ReplyInput,
  RequestInput,
  RequestRefusal,
  RespondRefusal,
} from './exchange';
export { PROTOCOL_VERSION } from './frame';
export { collectBody, type BodyRead, type IncomingBody, type Page } from './incoming';
export {
  TRANSPORT_IN_FLIGHT_BYTES,
  TRANSPORT_PROFILE,
  connectionReservationBytes,
  resolveTransportLimits,
  type ChannelLimits,
  type LimitsRefusal,
  type TransportLimits,
  type TransportLimitsInput,
} from './limits';
export { nodeStreamLink, type ByteLink, type ByteLinkHandlers } from './link';
export {
  createMemoryLinkPair,
  type MemoryLinkPair,
  type MemoryLinkPairOptions,
  type MemorySide,
} from './memory-link';
export type { OutgoingBody } from './outgoing';
export type {
  ChannelName,
  CloseReason,
  CloseRecord,
  ConnectionCounters,
  ExchangeOutcome,
  ExchangeReason,
  ExchangeResult,
  MetadataValidator,
  Result,
  TransportRole,
} from './types';
