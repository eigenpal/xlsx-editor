import { describe, expect, test } from 'bun:test';

import {
  METER_KINDS,
  METER_LIMITS,
  createWorkerMeter,
  decodeWorkerImage,
  imageBytes,
} from './worker-meter.ts';

const K = METER_KINDS;

/** A manual clock in milliseconds. */
function manual(start = 1) {
  let t = start;
  return {
    clock: () => t,
    set(v: number) {
      t = v;
    },
  };
}

describe('the worker meter', () => {
  test('keeps start, work and end in order, and round-trips a measured zero', () => {
    const c = manual(2);
    const meter = createWorkerMeter({ clock: c.clock });
    expect(meter.record(K.start, 7, 1)).toBe(true);
    c.set(2.5);
    expect(meter.record(K.work, 7, 1, 10_000)).toBe(true);
    // A zero-length operation: the end at the start time is a measured 0, not a missing time.
    c.set(2.5);
    expect(meter.record(K.complete, 7, 1)).toBe(true);
    expect(meter.stats()).toEqual({ kept: 3, dropped: 0, open: 0 });
    const decoded = decodeWorkerImage(meter.encode());
    if (!decoded.ok) throw new Error(decoded.reason);
    expect(decoded.dropped).toBe(0);
    expect(decoded.records).toEqual([
      { kind: K.start, operation: 7, attempt: 1, tMicros: 2000, value: 0 },
      { kind: K.work, operation: 7, attempt: 1, tMicros: 2500, value: 10_000 },
      { kind: K.complete, operation: 7, attempt: 1, tMicros: 2500, value: 0 },
    ]);
  });

  test('past the per-operation cap it drops, counts, and writes one dropped record at the end', () => {
    const meter = createWorkerMeter({ perOperation: 4, clock: manual().clock });
    meter.record(K.start, 3, 1);
    for (let i = 0; i < 5; i++) meter.record(K.work, 3, 1, 1);
    meter.record(K.cancel, 3, 1);
    const decoded = decodeWorkerImage(meter.encode());
    if (!decoded.ok) throw new Error(decoded.reason);
    // Start and two work records fit; three work records and the end are dropped.
    expect(decoded.records.map((r) => [r.kind, r.value])).toEqual([
      [K.start, 0],
      [K.work, 1],
      [K.work, 1],
      [K.dropped, 4],
    ]);
    expect(decoded.dropped).toBe(4);
  });

  test('refuses records it cannot attribute, and never throws', () => {
    let fail = false;
    const meter = createWorkerMeter({
      clock: () => {
        if (fail) throw new Error('clock');
        return 1;
      },
    });
    // No start, a second start, a foreign kind, a value on an end, bad identities.
    expect(meter.record(K.work, 9, 1, 1)).toBe(false);
    expect(meter.record(K.start, 9, 1)).toBe(true);
    expect(meter.record(K.start, 9, 1)).toBe(false);
    expect(meter.record(K.dropped, 9, 1, 1)).toBe(false);
    expect(meter.record(K.complete, 9, 1, 5)).toBe(false);
    expect(meter.record(K.work, 0, 1, 1)).toBe(false);
    expect(meter.record(K.work, 9, 1, -1)).toBe(false);
    expect(meter.record(99 as never, 9, 1)).toBe(false);
    // A clock that throws drops the record; the end still closes the operation.
    fail = true;
    expect(meter.record(K.complete, 9, 1)).toBe(false);
    expect(meter.stats()).toMatchObject({ open: 0, kept: 1 });
    expect(meter.stats().dropped).toBe(8);
  });

  test('a time that goes back is dropped, never kept', () => {
    const c = manual(5);
    const meter = createWorkerMeter({ clock: c.clock });
    meter.record(K.start, 1, 1);
    c.set(4);
    expect(meter.record(K.work, 1, 1, 1)).toBe(false);
    c.set(6);
    expect(meter.record(K.complete, 1, 1)).toBe(true);
  });

  test('the table cap holds, and options outside the limits refuse', () => {
    const meter = createWorkerMeter({ capacity: 4, clock: manual().clock });
    meter.record(K.start, 1, 1);
    meter.record(K.work, 1, 1, 1);
    meter.record(K.work, 1, 1, 1);
    meter.record(K.work, 1, 1, 1);
    meter.record(K.complete, 1, 1);
    expect(meter.encode().byteLength).toBeLessThanOrEqual(imageBytes(4));
    const decoded = decodeWorkerImage(meter.encode());
    if (!decoded.ok) throw new Error(decoded.reason);
    expect(decoded.records.length).toBeLessThanOrEqual(4);
    expect(decoded.records.at(-1)?.kind).toBe(K.dropped);
    expect(() => createWorkerMeter({ capacity: METER_LIMITS.capacity + 1 })).toThrow(TypeError);
    expect(() => createWorkerMeter({ perOperation: 1 })).toThrow(TypeError);
  });
});

describe('decoding an image', () => {
  const good = (): Uint8Array => {
    const meter = createWorkerMeter({ clock: manual().clock });
    meter.record(K.start, 1, 1);
    meter.record(K.complete, 1, 1);
    return meter.encode();
  };
  const patch = (bytes: Uint8Array, index: number, value: number): Uint8Array => {
    const copy = bytes.slice();
    new DataView(copy.buffer).setFloat64(index * 8, value, true);
    return copy;
  };

  test('refuses the whole image on any invalid value', () => {
    expect(decodeWorkerImage(good()).ok).toBe(true);
    expect(decodeWorkerImage([1, 2, 3])).toEqual({ ok: false, reason: 'size' });
    expect(decodeWorkerImage(good().subarray(0, 30))).toEqual({ ok: false, reason: 'size' });
    expect(decodeWorkerImage(patch(good(), 0, 1))).toEqual({ ok: false, reason: 'header' });
    expect(decodeWorkerImage(patch(good(), 2, 3))).toEqual({ ok: false, reason: 'size' });
    expect(decodeWorkerImage(patch(good(), 3, Number.NaN))).toEqual({
      ok: false,
      reason: 'header',
    });
    // Record 0 starts at value 4: kind, operation, attempt, time, value.
    expect(decodeWorkerImage(patch(good(), 4, 8))).toEqual({ ok: false, reason: 'field' });
    expect(decodeWorkerImage(patch(good(), 5, 1.5))).toEqual({ ok: false, reason: 'field' });
    expect(decodeWorkerImage(patch(good(), 8, 3))).toEqual({ ok: false, reason: 'field' });
    expect(decodeWorkerImage(patch(good(), 7, 5_000))).toEqual({ ok: false, reason: 'order' });
    expect(decodeWorkerImage(good(), 1)).toEqual({ ok: false, reason: 'size' });
  });
});
