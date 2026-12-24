/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Every evidence record of the function register (server-workbook-calculation task 4.1). Add one
// module for each family or task, such as `evidence/criteria.ts`, and spread it here. Each record
// names one committed test, its exact title and the digest of its file; the check script refuses a
// record whose file or title no longer matches.
import type { EvidenceRecord, Inapplicable } from '../types';
import { CONNECTED_EVIDENCE, RESTRICTION_EVIDENCE } from './connected';
import { FIRST_SET_EVIDENCE } from './first-set';
import { WRITER_ARITHMETIC } from './writer-arithmetic';
import { WRITER_RECORDS } from './writer-records';
import { WRITER_ENGINEERING } from './writer-engineering';
import { WRITER_REGIONAL } from './writer-regional';
import { WRITER_MATRIX } from './writer-matrix';
import { WRITER_STATISTICS } from './writer-statistics';
import { WRITER_CASHFLOWS } from './writer-cashflows';
import { WRITER_SECURITIES } from './writer-securities';
import { WRITER_PROBABILITY } from './writer-probability';
import { WRITER_SAMPLES } from './writer-samples';
import { WRITER_SELECTIONS } from './writer-selections';
import { WRITER_ARRAYS } from './writer-arrays';
import { WRITER_TOTALS } from './writer-totals';
import { WRITER_RANDOM } from './writer-random';
import { WRITER_BINDINGS } from './writer-bindings';
import { WRITER_ENCODING } from './writer-encoding';
import { WRITER_PATTERNS } from './writer-patterns';
import { WRITER_CURRENCY } from './writer-currency';
import { WRITER_GROUPS } from './writer-groups';
import { WRITER_FORECAST } from './writer-forecast';
import { WRITER_FIELDS } from './writer-fields';
import { WRITER_INSPECTION } from './writer-inspection';
import { WRITER_ENVIRONMENT } from './writer-environment';
import { WRITER_FUNCTIONS } from './writer-functions';

export const EVIDENCE: readonly EvidenceRecord[] = Object.freeze([
  ...FIRST_SET_EVIDENCE,
  ...CONNECTED_EVIDENCE,
  ...WRITER_FUNCTIONS,
  ...WRITER_ARITHMETIC,
  ...WRITER_RECORDS,
  ...WRITER_ENGINEERING,
  ...WRITER_REGIONAL,
  ...WRITER_MATRIX,
  ...WRITER_STATISTICS,
  ...WRITER_CASHFLOWS,
  ...WRITER_SECURITIES,
  ...WRITER_PROBABILITY,
  ...WRITER_SAMPLES,
  ...WRITER_SELECTIONS,
  ...WRITER_ARRAYS,
  ...WRITER_TOTALS,
  ...WRITER_RANDOM,
  ...WRITER_BINDINGS,
  ...WRITER_ENCODING,
  ...WRITER_PATTERNS,
  ...WRITER_CURRENCY,
  ...WRITER_GROUPS,
  ...WRITER_FORECAST,
  ...WRITER_FIELDS,
  ...WRITER_INSPECTION,
  ...WRITER_ENVIRONMENT,
  ...RESTRICTION_EVIDENCE,
]);

/**
 * Reviewed reasons why a case kind does not apply to one signature and mode. Each needs a reason a
 * reviewer can check, such as "no optional argument" or "the result is never an array".
 */
export const INAPPLICABLE: readonly Inapplicable[] = Object.freeze([]);
