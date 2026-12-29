/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// AGGREGATE uses the reductions in ECMA-376 Part 1, 18.17.7.
// A connected run supplies the row and nested total facts of its pinned snapshot.
// An isolated evaluation can supply an explicit profile instead.
import type { FunctionEntry } from '../../functions/table';
import { aggregateEntry } from './aggregate';
import { checkProfile, type AggregateProfile } from './profile';

export { AGGREGATE_FUNCTIONS } from './aggregate';
export type { AggregateProfile, AggregateRowState, AggregateTotal } from './profile';

/** The options of the AGGREGATE family. */
export interface AggregateOptions {
  /** The explicit row facts, total facts and choices of the caller (`profile.ts`). */
  readonly profile?: AggregateProfile;
}

/**
 * The entries of the family, by folded name. A profile whose callbacks are no functions, or whose
 * choice is unknown, throws a `TypeError`.
 */
export function entries(options: AggregateOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const profile = options.profile === undefined ? undefined : checkProfile(options.profile);
  return new Map<string, FunctionEntry>([['AGGREGATE', aggregateEntry(profile)]]);
}
