/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/

import { sheetOrdinal } from '../bridge-view';
import type { CellArea } from '../../workbook/protocol';
import type { BridgeInvalidation } from '../contract';
import type { WatchHubOptions } from './types';

/** Ranges of one invalidation that the hub compares one by one; more count as the workbook. */
const MAX_INVALIDATION_RANGES = 65_536;

interface Target {
  readonly sheet: number;
  readonly area: CellArea;
}

/** `all`, or a test of whether an invalidation reaches a watch. */
export function watchReach(
  invalidation: BridgeInvalidation,
  host: WatchHubOptions
): 'all' | ((w: Target) => boolean) {
  if (
    invalidation === null ||
    typeof invalidation !== 'object' ||
    invalidation.scope !== 'ranges' ||
    !Array.isArray(invalidation.ranges) ||
    invalidation.ranges.length > MAX_INVALIDATION_RANGES
  )
    return 'all';
  const areas: { sheet: number; area: CellArea }[] = [];
  for (const item of invalidation.ranges) {
    const sheet = item ? sheetOrdinal(host, item.sheet) : null;
    const r = item?.range;
    // A sheet or range that the hub cannot read could be any: the safe answer is all.
    if (
      sheet === null ||
      !r ||
      ![r.top, r.left, r.bottom, r.right].every((n) => Number.isInteger(n) && n >= 0) ||
      r.bottom < r.top ||
      r.right < r.left ||
      r.bottom >= 1048576 ||
      r.right >= 16384
    )
      return 'all';
    areas.push({ sheet, area: { r0: r.top, c0: r.left, r1: r.bottom, c1: r.right } });
  }
  return (w) =>
    areas.some(
      ({ sheet, area: a }) =>
        sheet === w.sheet &&
        a.r0 <= w.area.r1 &&
        w.area.r0 <= a.r1 &&
        a.c0 <= w.area.c1 &&
        w.area.c0 <= a.c1
    );
}
