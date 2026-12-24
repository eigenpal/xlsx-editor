/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calendar family of the formula engine (server task 4.3): the date and time functions of
// ECMA-376 Part 1, 18.17.7, over the date systems of 18.17.4.1.
//
// `entries(options)` gives the entries by folded name, in the shape of the function table
// (`functions/table.ts`). A caller gives them to an evaluation as its `functions`, alone or
// merged with other entries. The caller states the date system and the conformance class of the
// workbook in `options.calendar`: the family reads no host clock, no host time zone and no host
// locale. The now of a run comes from the context of the evaluation. A date text that is not a
// lexical form of 18.17.4 converts only through `options.readDateText`, the locale of the caller.
import type { FunctionEntry } from '../../functions';
import { dateEntries } from './dates';
import type { CalendarEnv, CalendarOptions } from './shared';
import { spanEntries } from './spans';
import { timeEntries } from './times';
import { weekEntries } from './weeks';
import { workdayEntries } from './workdays';

export type { Calendar, Conformance, DateSystem } from './serial';
export type { CalendarOptions } from './shared';
export type { DateTextReader, DateTextReading, DateTextValue } from './text-dates';

/** The entries of the calendar family, by folded name. */
export function entries(options: CalendarOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const env: CalendarEnv | undefined = options.calendar
    ? {
        calendar: options.calendar,
        ...(options.readDateText ? { readDateText: options.readDateText } : {}),
      }
    : undefined;
  return new Map([
    ...dateEntries(env),
    ...timeEntries(env),
    ...weekEntries(env),
    ...spanEntries(env),
    ...workdayEntries(env),
  ]);
}
