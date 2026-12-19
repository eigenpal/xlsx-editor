/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Transport limits and the shared in-flight budget (design section 6, "Transport").
import { describe, expect, test } from 'bun:test';
import { InFlightBudget } from '../budget';
import {
  TRANSPORT_IN_FLIGHT_BYTES,
  TRANSPORT_PROFILE,
  connectionReservationBytes,
  limitsFingerprint,
  resolveTransportLimits,
} from '../limits';

describe('transport profile', () => {
  test('matches the design section 6 transport row', () => {
    expect(TRANSPORT_PROFILE.maxPageBytes).toBe(256 * 1024);
    expect(TRANSPORT_PROFILE.sessionWindowPages).toBe(4);
    expect(TRANSPORT_PROFILE.maxMetadataBytes).toBe(64 * 1024);
    expect(TRANSPORT_PROFILE.cancelAckMs).toBe(250);
    expect(TRANSPORT_IN_FLIGHT_BYTES).toBe(16 * 1024 * 1024);
    expect(TRANSPORT_PROFILE.channels.edit.maxBodyBytes).toBe(512 * 1024);
    expect(TRANSPORT_PROFILE.channels.diagnostic.pageBytes).toBe(64 * 1024);
    const windows = Object.values(TRANSPORT_PROFILE.channels).reduce(
      (sum, channel) => sum + channel.windowPages,
      0
    );
    expect(windows).toBe(TRANSPORT_PROFILE.sessionWindowPages);
    expect(Object.isFrozen(TRANSPORT_PROFILE.channels.job)).toBe(true);
  });

  test('reserves a fixed worst case for each connection', () => {
    const bytes = connectionReservationBytes(TRANSPORT_PROFILE);
    expect(bytes).toBe(1_376_896);
    expect(Math.floor(TRANSPORT_IN_FLIGHT_BYTES / bytes)).toBe(12);
  });
});

describe('resolveTransportLimits', () => {
  test('only lowers the profile', () => {
    const lowered = resolveTransportLimits({
      maxPageBytes: 4096,
      channels: { edit: { maxBodyBytes: 1024 } },
    });
    expect(lowered.ok).toBe(true);
    if (!lowered.ok) return;
    expect(lowered.value.maxPageBytes).toBe(4096);
    // A channel page never exceeds the connection page.
    expect(lowered.value.channels.job.pageBytes).toBe(4096);
    expect(lowered.value.channels.edit.maxBodyBytes).toBe(1024);
    expect(lowered.value.channels.diagnostic.pageBytes).toBe(4096);
  });

  test('refuses raised, fractional, zero and unsafe values', () => {
    expect(resolveTransportLimits({ maxPageBytes: 512 * 1024 })).toEqual({
      ok: false,
      reason: 'above-profile',
    });
    expect(resolveTransportLimits({ cancelAckMs: 0 })).toEqual({
      ok: false,
      reason: 'not-positive-integer',
    });
    expect(resolveTransportLimits({ maxOpenExchanges: 1.5 })).toEqual({
      ok: false,
      reason: 'not-positive-integer',
    });
    expect(resolveTransportLimits({ channels: { job: { maxBodyBytes: 2 ** 53 } } })).toEqual({
      ok: false,
      reason: 'not-positive-integer',
    });
    expect(resolveTransportLimits({ channels: { diagnostic: { pageBytes: 128 * 1024 } } })).toEqual(
      {
        ok: false,
        reason: 'above-profile',
      }
    );
    expect(resolveTransportLimits({ sessionWindowPages: 3 })).toEqual({
      ok: false,
      reason: 'window-exceeds-session',
    });
  });

  test('fingerprints the enforced limits but not the local timeouts', () => {
    const base = resolveTransportLimits();
    const page = resolveTransportLimits({ channels: { job: { pageBytes: 1024 } } });
    const timeout = resolveTransportLimits({ blockedReceiverMs: 5 });
    if (!base.ok || !page.ok || !timeout.ok) throw new Error('resolve');
    expect(limitsFingerprint(page.value)).not.toBe(limitsFingerprint(base.value));
    expect(limitsFingerprint(timeout.value)).toBe(limitsFingerprint(base.value));
  });
});

describe('InFlightBudget', () => {
  test('refuses a share above the remaining budget without waiting', () => {
    const budget = new InFlightBudget(100);
    const first = budget.reserve(60);
    expect(first.ok).toBe(true);
    expect(budget.reserve(41)).toEqual({ ok: false, reason: 'budget-exhausted' });
    expect(budget.reserve(0)).toEqual({ ok: false, reason: 'invalid-size' });
    expect(budget.counters()).toMatchObject({ reservedBytes: 60, refusals: 1, reservations: 1 });
  });

  test('charges inside a share and releases once', () => {
    const budget = new InFlightBudget(100);
    const share = budget.reserve(10);
    if (!share.ok) throw new Error('reserve');
    expect(share.value.charge(8)).toBe(true);
    expect(share.value.charge(3)).toBe(false);
    expect(share.value.discharge(9)).toBe(false);
    expect(share.value.charge(-1)).toBe(false);
    expect(budget.counters()).toMatchObject({ chargedBytes: 8, peakChargedBytes: 8 });
    expect(share.value.release()).toBe(true);
    expect(share.value.release()).toBe(false);
    expect(share.value.charge(1)).toBe(false);
    expect(budget.counters()).toMatchObject({
      reservedBytes: 0,
      chargedBytes: 0,
      releases: 1,
      peakReservedBytes: 10,
    });
  });

  test('cannot exceed the profile budget', () => {
    expect(() => new InFlightBudget(TRANSPORT_IN_FLIGHT_BYTES + 1)).toThrow(RangeError);
  });
});
