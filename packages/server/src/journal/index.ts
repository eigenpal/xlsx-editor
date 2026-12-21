/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The supervisor durable journal. Internal to the server package: no wire format or client uses it
// yet.
export { compactJournal } from './compact.ts';
export { createJournal, openJournal } from './journal.ts';
export { journalLimits } from './limits.ts';
export { type JournalRegion, type ResidencyRegionPort, residencyRegion } from './region.ts';
export {
  type BindOutcome,
  compactStorage,
  createJournalStorage,
  JournalStorage,
  openJournalStorage,
  type ReplayInfo,
  type StorageLimits,
  type StorageRefusal,
  type StorageResult,
  storageLimits,
  type WriterLedger,
} from './storage.ts';
export type {
  AdmitResult,
  AppendOutcome,
  CheckpointImage,
  CheckpointState,
  CommandRecord,
  CommitOutcome,
  CommitRefusal,
  ControlRefusal,
  DurableJournal,
  JournalCounters,
  JournalLimits,
  JournalOpenRefusal,
  JournalResult,
  JournalState,
  ReceiptLookup,
  ReplayCandidate,
  ReplayItem,
  ReplayPlan,
  ReplayVerifier,
} from './types.ts';
