/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The inventory of the function register (server-workbook-calculation task 4.1): the 535 rows of
// `function-register.md`, read from the generated lines and checked against the column vocabulary
// once, at load. A line outside the vocabulary throws, so a bad generated module cannot load.
import { INVENTORY_LINES, INVENTORY_SHA256, REGISTER_VERSION } from './inventory.generated';
import { COSTS, RECHECKS, REFERENCE_RULES, TREATMENTS, type InventoryRow } from './types';

export { INVENTORY_SHA256, REGISTER_VERSION };

function member<T extends string>(list: readonly T[], value: string | undefined, line: string): T {
  if (value === undefined || !(list as readonly string[]).includes(value))
    throw new Error(`function register: bad inventory line ${line}`);
  return value as T;
}

/** One generated line as a row. Throws on a line outside the vocabulary. */
export function inventoryRow(line: string): InventoryRow {
  const f = line.split('|');
  const [name, family, definition] = f;
  if (
    f.length !== 7 ||
    !name ||
    !family ||
    !definition ||
    !(definition === 'extension' || /^18\.17\.7\.[1-9][0-9]*$/.test(definition))
  )
    throw new Error(`function register: bad inventory line ${line}`);
  return Object.freeze({
    name,
    family,
    definition,
    treatment: member(TREATMENTS, f[3], line),
    recheck: member(RECHECKS, f[4], line),
    references: member(REFERENCE_RULES, f[5], line),
    cost: member(COSTS, f[6], line),
  });
}

/** Every identifier of the register, in register order. */
export const INVENTORY: readonly InventoryRow[] = Object.freeze(INVENTORY_LINES.map(inventoryRow));
