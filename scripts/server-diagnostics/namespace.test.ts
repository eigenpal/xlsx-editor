import { describe, expect, test } from 'bun:test';

import { createRunNamespace } from './namespace.ts';
import { SECRET } from './test-support.ts';

describe('the run namespace', () => {
  test('maps each kind separately, from 1, in the order of first use', () => {
    const ns = createRunNamespace();
    expect(ns.ordinal('job', SECRET.jobs[1])).toEqual({ ok: true, ordinal: 1 });
    expect(ns.ordinal('job', SECRET.jobs[0])).toEqual({ ok: true, ordinal: 2 });
    expect(ns.ordinal('job', SECRET.jobs[1])).toEqual({ ok: true, ordinal: 1 });
    // The same number of another kind is an unrelated identity.
    expect(ns.ordinal('tenant', SECRET.jobs[1])).toEqual({ ok: true, ordinal: 1 });
    expect(ns.peek('job', SECRET.jobs[0])).toBe(2);
    expect(ns.peek('worker', SECRET.jobs[0])).toBeNull();
  });

  test('refuses anything that is not a positive safe integer of a known kind', () => {
    const ns = createRunNamespace();
    for (const id of [0, -1, 1.5, Number.NaN, 2 ** 53, '3', 3n, null, {}])
      expect(ns.ordinal('job', id)).toEqual({ ok: false, reason: 'invalid-id' });
    expect(ns.ordinal('grant' as never, 1)).toEqual({ ok: false, reason: 'invalid-id' });
    expect(ns.stats().refusedInvalid).toBe(10);
  });

  test('is bounded for each kind and exports counts only', () => {
    const ns = createRunNamespace({ capacity: 2 });
    ns.ordinal('request', 11);
    ns.ordinal('request', 12);
    expect(ns.ordinal('request', 13)).toEqual({ ok: false, reason: 'namespace-full' });
    expect(ns.ordinal('request', 12)).toEqual({ ok: true, ordinal: 2 });
    expect(ns.ordinal('session', 13)).toEqual({ ok: true, ordinal: 1 });
    const text = JSON.stringify(ns.stats());
    expect(text).not.toContain('11');
    expect(ns.stats()).toMatchObject({ refusedFull: 1, mapped: { request: 2, session: 1 } });
    expect(() => createRunNamespace({ capacity: 0 })).toThrow();
  });

  test('a closed namespace forgets every identity', () => {
    const ns = createRunNamespace();
    ns.ordinal('job', 5);
    ns.close();
    expect(ns.ordinal('job', 5)).toEqual({ ok: false, reason: 'closed' });
    expect(ns.peek('job', 5)).toBeNull();
    expect(ns.stats().mapped.job).toBe(0);
  });
});
