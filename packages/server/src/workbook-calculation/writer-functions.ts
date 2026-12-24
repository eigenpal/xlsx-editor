/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Only the connected writer installs these handlers. The graph follows actual reads,
// including resized targets for AVERAGEIF and SUMIF (ECMA-376 Part 1, 18.17.7.20 and
// 18.17.7.307). Keep optional extensions out of this set until each has writer evidence.
import { criteriaFunctions } from '../formula-engine/criteria/conditional';
import { entries as additional } from '../formula-engine/families/additional-math';
import { entries as engineering } from '../formula-engine/families/engineering';
import { entries as arithmetic } from '../formula-engine/families/arithmetic';
import { entries as database } from '../formula-engine/families/database';
import { listEntries } from '../formula-engine/families/reductions/lists';
import { positionEntries } from '../formula-engine/families/reductions/positions';
import { entries as horizontal } from '../formula-engine/families/horizontal';
import { entries as information } from '../formula-engine/families/information';
import { entries as references } from '../formula-engine/families/references';
import type { FunctionEntry } from '../formula-engine/functions/table';
import * as expensive from './expensive-calls';
import { withAllowances } from './work-allowance';

// Volatile functions need a sample tied to the calculation revision.
const deterministic = new Map(arithmetic());
deterministic.delete('RAND');
deterministic.delete('RANDBETWEEN');
const criteria = criteriaFunctions({ readsBeyondReference: true });
// Decimal text inside a complex number needs an explicit convention.
// ECMA-376 Part 1, 18.17.5.3 defines numeric tokens, not regional settings.
export interface WriterRegion {
  readonly decimal?: '.' | ',';
}

export function writerFunctions(region: WriterRegion): ReadonlyMap<string, FunctionEntry> {
  const entries: ReadonlyMap<string, FunctionEntry> = new Map([
    ...additional(),
    ...engineering({ extensions: true, decimalCoefficients: region.decimal === '.' }),
    ...deterministic,
    ...database(),
    ...listEntries(),
    ...positionEntries(),
    ...horizontal(),
    ...information(),
    ...references(),
    ['AVERAGEIF', criteria.get('AVERAGEIF')!],
    ['AVERAGEIFS', criteria.get('AVERAGEIFS')!],
    ['COUNTIF', criteria.get('COUNTIF')!],
    ['COUNTIFS', criteria.get('COUNTIFS')!],
    ['SUMIF', criteria.get('SUMIF')!],
    ['SUMIFS', criteria.get('SUMIFS')!],
  ]);
  return withAllowances(entries, Object.values(expensive).flat());
}

export const WRITER_FUNCTIONS = writerFunctions({});
