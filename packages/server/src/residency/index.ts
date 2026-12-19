/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Worker residency and session storage. Internal to the server package: the package entry does not
// export it until the parent composes the supervisor.
export type {
  CheckpointContext,
  CheckpointOutcome,
  CheckpointRecord,
  ExitContext,
  ExitOutcome,
  HandoffContext,
  HandoffOutcome,
  LaunchContext,
  LaunchOutcome,
  ResidencyHooks,
} from './hooks.ts';
export {
  DESIGN_RESIDENCY_PROFILE,
  regionBytes,
  resolveResidencyProfile,
  type AvailableResources,
  type ProfileResult,
  type ResidencyProfile,
} from './limits.ts';
export {
  ResidencyManager,
  type Lease,
  type ResidencyCounters,
  type ResidencyEvent,
  type ResidencyOptions,
  type SaveLease,
  type SessionKey,
  type SessionView,
  type SweepReport,
} from './manager.ts';
export {
  FileRegionStore,
  checkRange,
  layoutFor,
  type FileStoreCheck,
  type Region,
  type RegionKind,
  type RegionLayout,
  type RegionStore,
} from './region-store.ts';
export { SaveSlot, type SaveGrant } from './save-slot.ts';
export {
  StorageLedger,
  type Extent,
  type LedgerCounters,
  type LedgerResult,
  type RegionAccess,
  type Reservation,
} from './storage-ledger.ts';
export * from './types.ts';
