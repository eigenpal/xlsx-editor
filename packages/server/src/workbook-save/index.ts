/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The save copy of a connected workbook session (server task 2.4): the result ledger joined with
 * the typed save-copy store of core. Internal to the server: the package entry exports nothing of
 * it.
 */
export {
  MAX_CACHED_TEXT,
  cachedResultsOf,
  type CachedResultsOf,
  type UncachedCell,
  type WrittenCell,
} from './cached-results-of';
export {
  MAX_WRITE_FALLBACKS,
  writeWithFallback,
  type FallbackWrite,
  type RefusedCell,
} from './cache-write-fallback';
export {
  MAX_SAVE_BYTES,
  saveWorkbookCopy,
  type SaveCopyLimits,
  type SaveCopyResult,
  type SaveSource,
} from './save-copy';
