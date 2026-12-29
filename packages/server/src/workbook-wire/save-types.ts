/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Save messages carry positions and status. Workbook content travels only as
 * the completed package after this header. Sheet positions, rows and columns
 * start at zero. A missing count means that some content was not readable.
 */
import type { UnsupportedReason } from '../formula-engine/reasons';

export type CopyKind = 'plain' | 'stale-save' | 'calculate-and-save' | 'after-calculation';
export type CopyOffer = 'calculate-and-save' | 'stale-save';
export interface SaveCommand {
  readonly revision: number;
  readonly generation: string;
  readonly writerToken: number;
  readonly maxOutputBytes: number;
  readonly kind: CopyKind;
  readonly unattended: boolean;
  /**
   * The supervisor saw a published result of this revision. Results live in one worker only, so a
   * worker that holds none refuses the save instead of an unchanged file.
   */
  readonly calculated: boolean;
}

export interface CopyPosition {
  readonly sheet: number;
  readonly row: number;
  readonly col: number;
  readonly reason: UnsupportedReason;
}

export type CopyFailure =
  | 'calculation-required'
  | 'unattended-stale'
  | 'calculation-failed'
  | 'calculation-unavailable'
  | 'stale-revision'
  | 'lease-lost'
  | 'busy'
  | 'too-large'
  | 'unsupported'
  | 'save-failed';

export interface SavedHeader {
  readonly ok: true;
  readonly revision: number;
  readonly caches: 'none' | 'current' | 'kept';
  readonly incomplete: boolean | null;
  readonly written: number;
  readonly unresolved: number | null;
  readonly listed: readonly CopyPosition[];
  readonly uncached: number;
  readonly bytes: number;
  readonly sha256: string;
}

export interface RefusedHeader {
  readonly ok: false;
  readonly revision: number;
  readonly failure: CopyFailure;
  readonly offers: readonly CopyOffer[];
}

export type SaveHeader = SavedHeader | RefusedHeader;
