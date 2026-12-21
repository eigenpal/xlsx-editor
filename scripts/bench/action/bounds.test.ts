// The hard bounds of the collector (`collector.ts`) and of the shape check (`validate.ts`):
// `maxBytes` covers every list of the report, also the summary lists and the records that change
// after they are kept; a limit option that would disable its comparison is refused; and a check
// returns at most `MAX_ERRORS` errors, with a note when it cut the list. A dropped record always
// makes the report incomplete (diagnostics.md, "Evidence boundaries").

import { describe, expect, test } from 'bun:test';
import { createActionCollector, DROPPED, type CollectorOptions } from './collector.ts';
import { checkReport } from './reconcile.ts';
import type { ActionReport, CaseRecord, DecisionRecord, MemoryRecord } from './schema.ts';
import { knownReport, RUN } from './test-support.ts';
import { MAX_ERRORS, TRUNCATED_ERROR, validateReport } from './validate.ts';

const fresh = (opts: Omit<CollectorOptions, 'run' | 'clock'> = {}) => {
  let t = 0;
  return createActionCollector({ run: RUN, clock: () => (t += 0.0000012345678901234567), ...opts });
};

const CASE: CaseRecord = {
  case: 'editor.commit',
  route: 'editor.commit',
  callers: ['test.editor'],
  checks: ['test.commit'],
  adapter: 'core',
  state: 'editable',
  variant: 'grid',
  expected: 'changed',
  actual: 'changed',
  complete: true,
};

const MEMORY: MemoryRecord = {
  profile: 'bun',
  phase: 'layout',
  point: 'start',
  chargedBytes: 10,
  chargeMethod: null,
  observedHeapBytes: null,
  observedBufferBytes: null,
  peakProcessBytes: null,
  uncertaintyBytes: null,
  calibration: 'not-run',
};

const DECISION: DecisionRecord = {
  case: 'editor.commit',
  seed: 7,
  phase: 'layout',
  owner: 'layout',
  callers: ['test.editor'],
  counter: 'cells',
  unit: 'cell',
  actual: 3,
  target: 4,
  limit: 5,
  bound: 'max',
  baseline: 'unavailable',
  delta: null,
  outcome: 'pass',
  reason: null,
  reproduce: ['--case', 'editor.commit'],
};

const LISTS = [
  'cases',
  'actions',
  'work',
  'cache',
  'caches',
  'lifecycle',
  'memory',
  'decisions',
] as const;

/** The serialized bytes of the lists of `r`: the report minus the same report with empty lists. */
const listBytes = (r: ActionReport): number => {
  const empty: Record<string, unknown> = { ...r };
  for (const key of LISTS) empty[key] = [];
  return JSON.stringify(r).length - JSON.stringify(empty).length;
};

/** Records every kind of record, many times, and then grows every changeable field. */
const fill = (opts: Omit<CollectorOptions, 'run' | 'clock'>): ActionReport => {
  const c = fresh(opts);
  const kept: number[] = [];
  for (let i = 0; i < 40; i += 1) {
    c.addCase(CASE);
    c.addMemory(MEMORY);
    c.addDecision(DECISION);
    const a = c.startAction('grid.commit');
    if (a !== DROPPED) kept.push(a);
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.work(s, 'cells', 'cell', 9_007_199_254_740_991, { read: 'store.sheet-index' });
    const read = `layout.read-${i}`;
    c.cacheBuild('layout', read, 'started');
    c.cacheRequest(s, {
      owner: 'layout',
      read,
      input: c.inputId({}),
      outcome: 'miss',
      reason: 'cold',
      visits: 1,
    });
    c.cacheBuild('layout', read, 'completed');
    c.cacheEntries({
      owner: 'layout',
      read,
      admitted: 1,
      chargedBytes: 4_000_000_000_000,
      chargeMethod: 'structural-v1',
    });
    c.cacheLimits('layout', read, { entries: 9_007_199_254_740_991, bytes: 9_007_199_254_740_991 });
    c.closeSpan(s);
  }
  // Changeable fields grow after their records were admitted.
  for (const a of kept) {
    c.mark(a, 'firstResponse');
    c.mark(a, 'nextInput');
    c.endAction(a, 'transferred');
  }
  return c.report();
};

describe('the byte bound of the collector', () => {
  test('summary records past maxBytes are dropped, counted and make the report incomplete', () => {
    const c = fresh({ maxBytes: 128 });
    for (let i = 0; i < 1000; i += 1) c.addCase(CASE);
    const r = c.report();
    expect(listBytes(r)).toBeLessThanOrEqual(128);
    expect(r.cases.length).toBeLessThan(1000);
    expect(r.loss.events).toBe(1000 - r.cases.length);
    expect(r.loss.bytes).toBeGreaterThan(0);
    expect(r.complete).toBe(false);
    expect(r.gaps).toContain('lost-event');
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('every list stays within maxBytes, also after kept records change', () => {
    for (const maxBytes of [0, 1, 64, 128, 300, 600, 2_000, 5_000, 20_000]) {
      const r = fill({ maxBytes });
      expect(listBytes(r)).toBeLessThanOrEqual(maxBytes);
      expect(r.complete).toBe(false);
      expect(r.gaps).toContain('lost-event');
      expect(r.loss.events).toBeGreaterThan(0);
      expect(checkReport(r)).toEqual({ ok: true, errors: [] });
    }
  });

  test('with room for every record, nothing is lost and the report is complete', () => {
    const r = fill({});
    expect(r.loss).toEqual({ events: 0, bytes: 0 });
    expect(r.complete).toBe(true);
    expect(r.cases.length).toBe(40);
    expect(r.actions.length).toBe(40);
    expect(r.caches.length).toBe(40);
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
  });

  test('an action past the byte budget is dropped, and its later calls only count a loss', () => {
    const c = fresh({ maxBytes: 16 });
    const a = c.startAction('grid.commit');
    expect(a).toBe(DROPPED);
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    expect(s).toBe(DROPPED);
    c.work(s, 'cells', 'cell', 1);
    c.mark(a, 'firstResponse');
    c.endAction(a, 'completed');
    const r = c.report();
    expect(r.actions).toEqual([]);
    expect(r.loss.events).toBeGreaterThanOrEqual(5);
    expect(r.complete).toBe(false);
    expect(checkReport(r).ok).toBe(true);
  });

  test('a cache read past the byte budget gets no summary and no event, and counts a loss', () => {
    const c = fresh({ maxBytes: 400 });
    const a = c.startAction('grid.scroll');
    const s = c.openSpan(a, { owner: 'layout', caller: 'layout.window', phase: 'layout' });
    for (let i = 0; i < 20; i += 1)
      c.cacheRequest(s, {
        owner: 'layout',
        read: `layout.read-${i}`,
        input: 0,
        outcome: 'hit',
      });
    c.closeSpan(s);
    c.endAction(a, 'completed');
    const r = c.report();
    expect(listBytes(r)).toBeLessThanOrEqual(400);
    const reads = new Set(r.caches.map((x) => x.read));
    for (const e of r.cache) expect(reads.has(e.read)).toBe(true);
    expect(r.complete).toBe(false);
    expect(checkReport(r).ok).toBe(true);
  });

  test('a limit that would disable its comparison is a programming error', () => {
    for (const bad of [Number.NaN, Number.POSITIVE_INFINITY, -1, 1.5])
      for (const key of ['maxEvents', 'maxBytes', 'maxActions', 'maxSpans', 'maxReads'] as const)
        expect(() => createActionCollector({ run: RUN, [key]: bad })).toThrow(TypeError);
  });
});

describe('the error cap of the shape check', () => {
  test('many unknown fields return at most MAX_ERRORS errors, the last a truncation note', () => {
    const value = Object.fromEntries(Array.from({ length: 500 }, (_, i) => [`x${i}`, i]));
    const result = validateReport(value);
    expect(result.ok).toBe(false);
    expect(result.errors.length).toBe(MAX_ERRORS);
    expect(result.errors.at(-1)).toBe(TRUNCATED_ERROR);
  });

  test('many bad items, missing fields and tally keys all stay under the cap', () => {
    const r = structuredClone(knownReport()) as unknown as Record<string, unknown>;
    r.work = Array.from({ length: 1000 }, () => ({ junk: 1 }));
    r.caches = [
      { missReasons: Object.fromEntries(Array.from({ length: 300 }, (_, i) => [`k${i}`, -1])) },
    ];
    for (const value of [
      r,
      { run: {}, ...Object.fromEntries(Array.from({ length: 80 }, (_, i) => [`y${i}`, 0])) },
    ]) {
      const result = validateReport(value);
      expect(result.ok).toBe(false);
      expect(result.errors.length).toBe(MAX_ERRORS);
      expect(result.errors.at(-1)).toBe(TRUNCATED_ERROR);
    }
  });

  test('a list under the cap is whole and carries no truncation note', () => {
    const r = structuredClone(knownReport()) as unknown as Record<string, unknown>;
    for (let i = 0; i < MAX_ERRORS - 1; i += 1) r[`extra${i}`] = 0;
    const result = validateReport(r);
    expect(result.errors.length).toBe(MAX_ERRORS - 1);
    expect(result.errors).not.toContain(TRUNCATED_ERROR);
    r[`extra${MAX_ERRORS - 1}`] = 0;
    const cut = validateReport(r);
    expect(cut.errors.length).toBe(MAX_ERRORS);
    expect(cut.errors.at(-1)).toBe(TRUNCATED_ERROR);
  });

  test('real reports, complete and with losses, pass the check with no error', () => {
    expect(validateReport(knownReport())).toEqual({ ok: true, errors: [] });
    expect(validateReport(fill({}))).toEqual({ ok: true, errors: [] });
    expect(validateReport(fill({ maxBytes: 2_000 }))).toEqual({ ok: true, errors: [] });
  });
});
