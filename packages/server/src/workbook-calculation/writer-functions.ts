/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Only the connected writer installs these handlers. The graph follows actual reads,
// including resized targets for AVERAGEIF and SUMIF (ECMA-376 Part 1, 18.17.7.20 and
// 18.17.7.307). Each optional extension here has a test through the writer.
import { environmentEntries } from '../formula-engine/families/environment';
import { inspectionEntries } from '../formula-engine/families/inspection';
import { fieldEntries } from '../formula-engine/families/fields';
import { forecastEntries } from '../formula-engine/families/forecast';
import { currencyEntries } from '../formula-engine/families/currency';
import { patternEntries } from '../formula-engine/families/patterns';
import { encodingEntries } from '../formula-engine/families/encoding';
import { entries as conditions } from '../formula-engine/families/extra-logic';
import { entries as lookups } from '../formula-engine/families/extended-lookups';
import { criteriaFunctions } from '../formula-engine/criteria/conditional';
import { entries as additional } from '../formula-engine/families/additional-math';
import { entries as engineering } from '../formula-engine/families/engineering';
import { entries as arithmetic } from '../formula-engine/families/arithmetic';
import { entries as calendarFunctions } from '../formula-engine/families/calendar';
import { entries as dateExtensions, profileOf } from '../formula-engine/families/extra-dates';
import { entries as text, type TextLocale } from '../formula-engine/families/text';
import { entries as strings, type ArrayTextProfile } from '../formula-engine/families/extra-text';
import { entries as bonds } from '../formula-engine/families/bonds';
import { entries as assets } from '../formula-engine/families/asset-depreciation';
import { entries as cashflows } from '../formula-engine/families/cashflows';
import { entries as statistics } from '../formula-engine/families/regression';
import { entries as discrete } from '../formula-engine/families/discrete';
import { entries as normal } from '../formula-engine/families/normal';
import { entries as distributions } from '../formula-engine/families/distributions';
import { entries as orderStatistics } from '../formula-engine/families/order-statistics';
import {
  entries as counts,
  profileOf as countProfile,
} from '../formula-engine/families/extra-discrete';
import { entries as fisher, profileOf as fisherProfile } from '../formula-engine/families/extra-f';
import { entries as beta } from '../formula-engine/families/extra-beta';
import { entries as gaussian } from '../formula-engine/families/extra-normal';
import { entries as ranks } from '../formula-engine/families/extra-ranks';
import { entries as tests } from '../formula-engine/families/extra-tests';
import { entries as sampleStatistics } from '../formula-engine/families/extra-moments';
import { entries as ordered } from '../formula-engine/families/array-order';
import { entries as rearranged } from '../formula-engine/families/rearrange';
import { entries as matrices } from '../formula-engine/families/matrix';
import { entries as transposition } from '../formula-engine/families/transpose';
import { entries as money } from '../formula-engine/families/thai-currency';
import { entries as database } from '../formula-engine/families/database';
import { listEntries } from '../formula-engine/families/reductions/lists';
import { subtotalEntry } from '../formula-engine/families/reductions/subtotal';
import { aggregateEntry } from '../formula-engine/families/aggregate/aggregate';
import { positionEntries } from '../formula-engine/families/reductions/positions';
import { entries as horizontal } from '../formula-engine/families/horizontal';
import { entries as information } from '../formula-engine/families/information';
import { entries as references } from '../formula-engine/families/references';
import type { FunctionEntry } from '../formula-engine/functions/table';
import * as expensive from './expensive-calls';
import { withAllowances } from './work-allowance';

import { RANDARRAY } from '../formula-engine/families/rearrange/randarray';

const criteria = criteriaFunctions({ readsBeyondReference: true });
// Decimal text inside a complex number needs an explicit convention.
// ECMA-376 Part 1, 18.17.5.3 defines numeric tokens, not regional settings.
export interface WriterRegion {
  readonly decimal?: '.' | ',';
  readonly locale?: TextLocale;
  readonly arrayText?: ArrayTextProfile;
}

// Match x:workbookPr (CT_WorkbookPr, ECMA-376 Part 1, 18.2.28) and
// the base dates for Transitional workbooks in Part 4, 15.3.4.
// Both date parsing and TEXT use the same validated workbook setting.
function writerFunctions(
  region: WriterRegion,
  date1904: boolean
): ReadonlyMap<string, FunctionEntry> {
  const dateSystem = date1904 ? '1904' : '1900';
  const calendar = { dateSystem, conformance: 'transitional' } as const;
  const extra = dateExtensions({
    calendar,
    profile: profileOf(['DAYS', 'ISOWEEKNUM', 'PDURATION', 'RRI']),
  });
  const locale = region.locale ? { locale: region.locale } : {};
  if (region.locale && region.decimal && region.decimal !== region.locale.decimal)
    throw new TypeError('Inconsistent decimal separator');
  const entries: ReadonlyMap<string, FunctionEntry> = new Map([
    ...calendarFunctions({ calendar }),
    ...extra,
    ...cashflows({ calendar }),
    ...bonds({ calendar }),
    ...assets({ calendar }),
    ...text({ dateSystem, ...locale }),
    ...strings({ ...locale, ...(region.arrayText ? { arrayText: region.arrayText } : {}) }),
    ...money(),
    ...encodingEntries,
    ...patternEntries,
    ...currencyEntries,
    ...forecastEntries(calendar),
    ...inspectionEntries,
    ...environmentEntries,
    ...fieldEntries,
    ...statistics(),
    ...sampleStatistics(),
    ...discrete(),
    ...normal(),
    ...distributions(),
    ...orderStatistics(),
    ...counts({
      profile: countProfile([
        'BINOM.DIST',
        'BINOM.DIST.RANGE',
        'BINOM.INV',
        'HYPGEOM.DIST',
        'NEGBINOM.DIST',
        'POISSON.DIST',
        'PERMUTATIONA',
      ]),
    }),
    ...fisher({ profile: fisherProfile(['F.DIST', 'F.DIST.RT', 'F.INV', 'F.INV.RT', 'F.TEST']) }),
    ...beta(),
    ...gaussian(),
    ...ranks(),
    ...tests(),
    ...matrices(),
    ...ordered(),
    ...rearranged(),
    ...transposition(),
    ...additional(),
    ...engineering({
      extensions: true,
      decimalCoefficients: (region.locale?.decimal ?? region.decimal) === '.',
    }),
    ...arithmetic(),
    ['RANDARRAY', RANDARRAY],
    ...database(),
    ...listEntries(),
    ['SUBTOTAL', subtotalEntry()],
    ['AGGREGATE', aggregateEntry()],
    ...positionEntries(),
    ...horizontal(),
    ...information(),
    ...references(),
    ...conditions(),
    ...lookups(),
    ['MAXIFS', criteria.get('MAXIFS')!],
    ['MINIFS', criteria.get('MINIFS')!],
    ['AVERAGEIF', criteria.get('AVERAGEIF')!],
    ['AVERAGEIFS', criteria.get('AVERAGEIFS')!],
    ['COUNTIF', criteria.get('COUNTIF')!],
    ['COUNTIFS', criteria.get('COUNTIFS')!],
    ['SUMIF', criteria.get('SUMIF')!],
    ['SUMIFS', criteria.get('SUMIFS')!],
  ]);
  return withAllowances(entries, Object.values(expensive).flat());
}

// Capture bounded copies of the region once per writer. The default maps
// contain no host settings. Never consult the server's regional defaults.
function profiles(region: WriterRegion) {
  return { '1900': writerFunctions(region, false), '1904': writerFunctions(region, true) };
}
const defaults = profiles({});
export const WRITER_FUNCTIONS = defaults['1900'];

export function writerProfiles(region?: WriterRegion) {
  return region ? profiles(region) : defaults;
}
