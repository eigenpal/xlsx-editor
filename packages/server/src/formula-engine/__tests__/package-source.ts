/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The test `CellSource` of design D1 and D7 (workbook-formulas task 3.2): the source of a
// snapshot (`workbook-source/sheet-reader.ts`) over the package of a trusted synthetic workbook.
// It gives the stored values as the file holds them, so the engine tests can read an imported
// cache. The calculation source of a connected session is `provenCellSource`.
import { snapshotCellSource } from '../../workbook-source/sheet-reader';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import type { CellSource } from '../source';

/** A `CellSource` over the package of a trusted synthetic workbook. */
export function packageSource(bytes: Uint8Array): CellSource {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw new Error(`packageSource: ${opened.refusal}`);
  return snapshotCellSource(opened.snapshot)!;
}
