/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The result ledger of a connected workbook session (server task 2.4): immutable result
 * generations pinned to a snapshot, a lease and a logical revision; the connected cell states; the
 * save policy; and the typed plan of a save copy. Internal to the server: the package entry
 * exports nothing of it.
 */
export type * from './types';
export { calcSettings, type CalcMode, type CalcSettings } from './calc-settings';
export {
  DEFAULT_RESULT_LIMITS,
  createResultLedger,
  type ResultLedger,
  type ResultLedgerInit,
} from './ledger';
export {
  AUTOMATIC_CALCULATION,
  decideSave,
  type AutomaticCalculation,
  type SaveDecision,
  type SaveFacts,
  type SaveOffer,
  type SaveRequest,
  type SaveRequestKind,
} from './save-policy';
export {
  MAX_LISTED_UNRESOLVED,
  cacheWritePlan,
  type CacheValue,
  type CacheWrite,
  type CacheWritePlan,
  type PlanResult,
  type SavePin,
  type UnresolvedCell,
} from './save-plan';
