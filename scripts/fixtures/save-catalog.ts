// A workbook needs a save check and schema validation even if it has no rendered pages.
// Keep the reference PDF catalog limited to the workbooks that the fidelity harness renders.

import { join } from 'node:path';
import { CALC_FIXTURE, CALC_FIXTURE_PATH, calcWorkbook } from './calc-catalog.ts';
import { FIXTURES, fixtureFile, type Fixture } from './catalog.ts';

export const SAVE_FIXTURES: readonly Fixture[] = [
  ...FIXTURES,
  {
    name: CALC_FIXTURE,
    purpose: 'Keep formulas and their inputs intact through an unrelated numeric edit.',
    workbook: calcWorkbook,
    edits: [{ sheet: 'Ops', ref: 'D9', value: 6924 }],
  },
];

/** Source paths are relative to the repository root. Copies use the plain fixture name. */
export function fixtureSource(name: string): string {
  return name === CALC_FIXTURE ? CALC_FIXTURE_PATH : join('fixtures', fixtureFile(name));
}
