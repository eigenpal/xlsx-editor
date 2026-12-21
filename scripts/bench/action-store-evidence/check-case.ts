// The shape of one runtime check of the store evidence (`store-checks.ts`), in its own module so
// that the check lists (`store-checks.ts`, `table-checks.ts`) share it without an import cycle.

import type { FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';

/**
 * The call probe of a check: it wraps a checked production function, counts each call by
 * `name`, and adds the call with its arguments to the transcript of the input digest.
 */
export type Call = <A extends unknown[], R>(
  name: string,
  fn: (...args: A) => R
) => (...args: A) => R;

/** One check. `storeChecks` runs the fixed list `STORE_CASES`. */
export interface StoreCase {
  readonly check: string;
  readonly ids: readonly string[];
  /** The workbooks, each read fresh before the run. */
  readonly books: readonly FixtureWorkbook[];
  readonly expected: { readonly result: unknown; readonly work: Readonly<Record<string, number>> };
  readonly run: (pkgs: readonly XlsxPackage[], call: Call) => unknown;
}
