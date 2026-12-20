/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The task that owns the next work on each entry (`functions.md`, "Assign work by signature";
// server-workbook-calculation tasks 4.2 to 4.6). A planning default by family, with the treatment
// first: it is never a status and never a work bound. `OWNER_OVERRIDES` moves one identifier to
// another task, for example a criteria call of a statistical family to 4.2, when a reviewer
// reconciles it. Array and binding work (4.5) crosses families, so it is recorded per signature
// mode, not here.
import type { InventoryRow, OwnerTask } from './types';

/** The default task of each family of the register. A new family must be added here. */
export const FAMILY_OWNERS: ReadonlyMap<string, OwnerTask> = new Map([
  ['Database', '4.2'],
  ['Information', '4.2'],
  ['Logical', '4.2'],
  ['Lookup and reference', '4.2'],
  ['Data and encoding', '4.3'],
  ['Date and time', '4.3'],
  ['Engineering', '4.3'],
  ['Math and trigonometry', '4.3'],
  ['Text', '4.3'],
  ['Financial', '4.4'],
  ['Statistical', '4.4'],
  ['Automation and conversion', '4.6'],
  ['Compatibility', '4.6'],
  ['Cube', '4.6'],
  ['Field operations', '4.6'],
]);

/** Reviewed moves of one identifier, as the register spells it, to another task. */
export const OWNER_OVERRIDES: ReadonlyMap<string, OwnerTask> = new Map<string, OwnerTask>([
  ...'AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS MAX MAXA MAXIFS MIN MINA MINIFS PRODUCT SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT AGGREGATE'
    .split(' ')
    .map((name) => [name, '4.2'] as const),
  ...'MDETERM MINVERSE MMULT MUNIT'.split(' ').map((name) => [name, '4.4'] as const),
  ...'BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK INDIRECT ISOMITTED LAMBDA LET MAKEARRAY MAP OFFSET RANDARRAY REDUCE SCAN SEQUENCE SORT SORTBY TAKE TOCOL TOROW TRANSPOSE UNIQUE VSTACK WRAPCOLS WRAPROWS'
    .split(' ')
    .map((name) => [name, '4.5'] as const),
]);

/** The owner of `row`: an override, then the treatment, then the family. Throws on a new family. */
export function ownerOf(row: InventoryRow): OwnerTask {
  const override = OWNER_OVERRIDES.get(row.name);
  if (override) return override;
  // Snapshot, context, report, field and prohibited operations belong to task 4.6.
  if (row.treatment !== 'First set' && row.treatment !== 'Local') return '4.6';
  const owner = FAMILY_OWNERS.get(row.family);
  if (!owner) throw new Error(`function register: no owner for the family ${row.family}`);
  return owner;
}
