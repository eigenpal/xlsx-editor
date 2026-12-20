import { describe, expect, test } from 'bun:test';

import { emptyJobRecord } from '../../packages/server/src/isolation/counters.ts';
import * as codes from './codes.ts';
import { EVENT_KINDS, KIND_CODES } from './catalog.ts';
import {
  admissionRun,
  isolationRun,
  residencyRun,
  supervisorTelemetry,
  transportRun,
} from './test-owners.ts';

const sorted = (keys: readonly string[]): string[] => [...keys].sort();

describe('checked lists', () => {
  test('the helper refuses a missing or a foreign member at compile time', () => {
    // @ts-expect-error: `b` is missing.
    codes.exactly<'a' | 'b'>()(['a']);
    // @ts-expect-error: `c` is not a member.
    codes.exactly<'a' | 'b'>()(['a', 'b', 'c']);
    expect(codes.exactly<'a' | 'b'>()(['b', 'a'])).toEqual(['b', 'a']);
  });

  test('every list holds each code once', () => {
    for (const [name, value] of Object.entries(codes)) {
      if (!Array.isArray(value)) continue;
      expect({ name, size: new Set(value).size }).toEqual({ name, size: value.length });
    }
    for (const kind of EVENT_KINDS)
      expect(new Set(KIND_CODES[kind]).size).toBe(KIND_CODES[kind].length);
  });
});

describe('key lists against the real owners', () => {
  test('the executor snapshot and its job record', () => {
    const snapshot = isolationRun().snapshot();
    const tables = ['refusals', 'exits', 'kills', 'cleanups', 'reaps', 'jobs'];
    expect(sorted(codes.ISOLATION_SCALARS)).toEqual(
      sorted(Object.keys(snapshot).filter((k) => !tables.includes(k)))
    );
    expect(sorted(codes.ISOLATION_JOB_FIELDS)).toEqual(sorted(Object.keys(emptyJobRecord(1, 1))));
    expect(sorted(Object.keys(snapshot.exits))).toEqual(sorted(codes.EXIT_ATTRIBUTIONS));
  });

  test('the admission records', () => {
    const records = admissionRun().admission.records();
    expect(records.length).toBeGreaterThan(0);
    for (const r of records)
      expect(sorted(Object.keys(r))).toEqual(sorted(codes.ADMISSION_JOB_FIELDS));
  });

  test('the supervisor telemetry', () => {
    const snapshot = supervisorTelemetry().snapshot({
      residents: 0,
      activeOperations: 0,
      jobs: 0,
      unconfirmedReclaims: 0,
    });
    const tables = ['events', 'refusals', 'operationEnds', 'retires'];
    expect(sorted(codes.SUPERVISOR_SCALARS)).toEqual(
      sorted(Object.keys(snapshot).filter((k) => !tables.includes(k)))
    );
  });

  test('the residency counters and the storage ledger', async () => {
    const counters = (await residencyRun()).counters();
    const tables = ['sessions', 'refusals', 'storage'];
    expect(sorted(codes.RESIDENCY_SCALARS)).toEqual(
      sorted(Object.keys(counters).filter((k) => !tables.includes(k)))
    );
    expect(sorted(codes.LEDGER_KEYS)).toEqual(sorted(Object.keys(counters.storage)));
    expect(sorted(codes.SESSION_PHASES)).toEqual(sorted(Object.keys(counters.sessions)));
    // A partial record: every key it holds is a residency reason.
    const reasons: readonly string[] = codes.RESIDENCY_REASONS;
    for (const k of Object.keys(counters.refusals)) expect(reasons).toContain(k);
    expect(Object.keys(counters.refusals).length).toBeGreaterThan(0);
  });

  test('the transport budget', () => {
    expect(sorted(codes.BUDGET_KEYS)).toEqual(sorted(Object.keys(transportRun().counters())));
  });
});
