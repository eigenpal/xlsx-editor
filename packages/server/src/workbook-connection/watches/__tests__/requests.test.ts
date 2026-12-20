/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The reader of untrusted watch messages from an audit client.
import { describe, expect, test } from 'bun:test';
import { readWatchMessage } from '../requests';
import { A1_C3, setup, watch } from './watch-harness';

describe('readWatchMessage', () => {
  test('copies the three kinds with exactly their keys', () => {
    expect(readWatchMessage(watch(1, A1_C3))).toEqual({
      kind: 'watch',
      watchId: 1,
      sheet: 'Items',
      range: A1_C3,
      credit: 4,
    });
    expect(readWatchMessage(watch(3, A1_C3, { replaces: 2 }))).toMatchObject({ replaces: 2 });
    expect(readWatchMessage({ kind: 'unwatch', watchId: 3 })).toEqual({
      kind: 'unwatch',
      watchId: 3,
    });
    expect(readWatchMessage({ kind: 'watch-ack', watchId: 1, version: 2, sequence: 0 })).toEqual({
      kind: 'watch-ack',
      watchId: 1,
      version: 2,
      sequence: 0,
    });
    expect(readWatchMessage({ kind: 'watch-resync', watchId: 2, version: 0 })).toEqual({
      kind: 'watch-resync',
      watchId: 2,
      version: 0,
    });
    expect(Object.isFrozen(readWatchMessage(watch(1, A1_C3)))).toBe(true);
  });

  test('refuses other shapes, values out of bound, and every key that is not its own data', () => {
    const bad: unknown[] = [
      null,
      7,
      'watch',
      [],
      { kind: 'view', watchId: 1 },
      { ...watch(1, A1_C3), extra: 1 },
      { ...watch(1, A1_C3), credit: 0 },
      { ...watch(1, A1_C3), credit: 5 },
      { ...watch(0, A1_C3) },
      { ...watch(1, A1_C3), watchId: 1.5 },
      { ...watch(1, A1_C3), watchId: 2 ** 32 },
      { ...watch(1, A1_C3), sheet: '' },
      { ...watch(1, A1_C3), sheet: 'x'.repeat(32_768) },
      { ...watch(1, A1_C3), replaces: 1 },
      { ...watch(1, A1_C3), replaces: 2 },
      { ...watch(1, A1_C3), range: { top: 2, left: 0, bottom: 1, right: 0 } },
      { ...watch(1, A1_C3), range: { top: 0, left: 0, bottom: 1_048_576, right: 0 } },
      { ...watch(1, A1_C3), range: { top: 0, left: 0, bottom: 0, right: 16_384 } },
      { ...watch(1, A1_C3), range: { top: 0, left: 0, bottom: 0 } },
      { ...watch(1, A1_C3), range: { top: -1, left: 0, bottom: 0, right: 0 } },
      { kind: 'unwatch', watchId: 0 },
      { kind: 'watch-ack', watchId: 1, version: -1, sequence: 0 },
      { kind: 'watch-ack', watchId: 1, version: 1 },
      { kind: 'watch-resync', watchId: 0, version: 1 },
      { kind: 'watch-resync', watchId: 1, version: -1 },
      { kind: 'watch-resync', watchId: 1 },
      { kind: 'watch-resync', watchId: 1, version: 1, sequence: 0 },
      { kind: 'watch-ready', channel: 1 },
      Object.assign(Object.create({ watchId: 1 }), { kind: 'unwatch' }),
      new (class {
        kind = 'unwatch';
        watchId = 1;
      })(),
    ];
    for (const raw of bad) expect([raw, readWatchMessage(raw)]).toEqual([raw, null]);
    let called = false;
    const getter = {
      kind: 'unwatch',
      get watchId() {
        called = true;
        return 1;
      },
    };
    expect(readWatchMessage(getter)).toBeNull();
    expect(called).toBe(false);
    const symbol = { kind: 'unwatch', watchId: 1, [Symbol('x')]: 1 };
    expect(readWatchMessage(symbol)).toBeNull();
    // A prototype key cannot enter the copy.
    const proto = JSON.parse('{"kind":"unwatch","watchId":1,"__proto__":{"x":1}}');
    expect(readWatchMessage(proto)).toBeNull();
  });

  test('the hub counts a refused message and does nothing else', async () => {
    const s = setup();
    s.hub.receive({ kind: 'watch', watchId: 1 });
    s.hub.receive({ ...watch(1, A1_C3), credit: 99 });
    await s.hub.settled();
    expect(s.sent).toHaveLength(0);
    expect(s.facade.queries).toHaveLength(0);
    expect(s.hub.counters()).toMatchObject({ received: 2, badMessages: 2 });
  });
});
