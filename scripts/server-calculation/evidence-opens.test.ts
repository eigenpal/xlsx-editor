// The open evidence of the workbook study (server-workbook-calculation task 2.2). Test-only.
// Every record is synthetic and tiny (`test-fixtures.ts`). Each wrong or missing open value must
// give exactly its gap, and a malformed activation is refused before any check.
import { describe, expect, test } from 'bun:test';
import { SAMPLE_INTERVAL_MS } from '../../packages/server/src/isolation/watchdog';
import type { Activation } from './activations';
import { CASE_IDS, FIXTURE_OPEN_WORK, type WorkbookCaseId } from './cases';
import { type Gap, checkCase, evaluateWorkbookEvidence } from './evidence';
import {
  GOOD_LIMITS,
  PINS,
  goodActivations,
  goodEvidence,
  goodRecord,
  goodSamples,
} from './test-fixtures';

const tag = (gaps: readonly Gap[]) => gaps.map((g) => (g.field ? `${g.code}:${g.field}` : g.code));
const MARK = 'MARK-secret-text';

/** The record of `id` with activation `i` changed. */
function openEdit(id: WorkbookCaseId, i: number, edit: (a: Activation) => Activation) {
  return { activations: goodActivations(id).map((a, j) => (j === i ? edit(a) : a)) };
}
const reading = (id: WorkbookCaseId, i: number, over: Partial<Activation['open']>) =>
  openEdit(id, i, (a) => ({ ...a, open: { ...a.open, ...over } }));
const work = (id: WorkbookCaseId, i: number, over: Partial<Activation['work']>) =>
  openEdit(id, i, (a) => ({ ...a, work: { ...a.work, ...over } }));

describe('the opens of a case', () => {
  test('accept the planned modes, the fixture work, warm views and every reading', () => {
    for (const id of CASE_IDS) expect(checkCase(goodRecord(id))).toEqual([]);
    expect(goodActivations('recover').map((a) => [a.mode, a.views])).toEqual([
      ['new', 1],
      ['recover', 1],
    ]);
    // The edges: begin equals end, end equals the next outside peak, faults equal the bound,
    // the open fills the 200 ms before its sample plus one microsecond of clock rounding, and its CPU equals
    // the cumulative CPU of that sample (120 ms). Zero page faults are genuine.
    const edge = reading('read-pages', 0, {
      memoryPeakAtBeginBytes: 48 << 20,
      memoryPeakAtEndBytes: 48 << 20,
      peakMemoryBytes: 48 << 20,
      pageFaults: GOOD_LIMITS.memoryMaxBytes / 4096,
      majorPageFaults: GOOD_LIMITS.memoryMaxBytes / 4096,
      elapsedMs: 200.001,
      cpuMicros: 120_000,
    });
    expect(checkCase(goodRecord('read-pages', edge))).toEqual([]);
    const none = reading('read-pages', 0, { pageFaults: 0, majorPageFaults: 0 });
    expect(checkCase(goodRecord('read-pages', none))).toEqual([]);
    // The recovery open has the 200 ms between the load and recover readings, and its CPU is
    // held by the new worker's own sample. An idle gap before it widens that interval.
    const recovery = reading('recover', 1, { elapsedMs: 200.001, cpuMicros: 120_000 });
    expect(checkCase(goodRecord('recover', recovery))).toEqual([]);
    const later = goodSamples('recover').map((x, i) =>
      i === 0 ? x : { ...x, tMicros: x.tMicros + 5_000_000 }
    );
    const idle = reading('recover', 1, { elapsedMs: 5_200.001, cpuMicros: 120_000 });
    expect(checkCase(goodRecord('recover', { ...idle, samples: later }))).toEqual([]);
    expect(tag(checkCase(goodRecord('recover', idle)))).toEqual(['open-inconsistent:1:elapsedMs']);
  });

  test('apply the open budgets even inside a longer case with ample outside readings', () => {
    const id = 'stored-values';
    const samples = goodSamples(id).map((s, i) => ({
      ...s,
      tMicros: 81_000_000 + i * 1_000_000,
      cpuUsageMicros: 17_000_000,
    }));
    const check = (elapsedMs: number, cpuMicros: number) =>
      tag(
        checkCase(
          goodRecord(id, {
            ...reading(id, 0, { elapsedMs, cpuMicros }),
            samples,
          })
        )
      );
    expect(check(19_999.99, 9_999_999)).toEqual([]);
    expect(check(20_000, 9_999_999)).toEqual(['open-inconsistent:0:elapsedMs']);
    expect(check(19_999.99, 10_000_000)).toEqual(['open-inconsistent:0:cpuMicros']);
    expect(check(20_000.01, 9_999_999)).toEqual(['open-inconsistent:0:elapsedMs']);
    expect(check(80_000, 9_999_999)).toEqual(['open-inconsistent:0:elapsedMs']);
    expect(check(17_000, 10_000_001)).toEqual(['open-inconsistent:0:cpuMicros']);
    expect(check(17_000, 15_000_000)).toEqual(['open-inconsistent:0:cpuMicros']);
  });

  test('give exactly one gap for each wrong or missing value', () => {
    const id: WorkbookCaseId = 'recover';
    const rows: [string, object][] = [
      ['activation-unpaired', { activationFaults: 1 }],
      ['activation-modes', { activations: goodActivations(id).slice(0, 1) }],
      ['activation-modes', openEdit(id, 1, (a) => ({ ...a, mode: 'restore' }))],
      ['activation-modes', openEdit(id, 0, (a) => ({ ...a, mode: 'recover' }))],
      ['open-work-mismatch:1:cells', work(id, 1, { cells: 12 })],
      ['open-work-mismatch:0:entries', work(id, 0, { entries: 9 })],
      ['open-work-mismatch:0:compressedBytes', work(id, 0, { compressedBytes: 3440 })],
      [
        'open-work-mismatch:1:temporaryBytes',
        work(id, 1, { temporaryBytes: FIXTURE_OPEN_WORK.temporaryBytes + 1 }),
      ],
      ['open-work-mismatch:0:peakXmlDecodeBytes', work(id, 0, { peakXmlDecodeBytes: 0 })],
      ['open-unread:0:pageFaults', reading(id, 0, { pageFaults: null })],
      ['open-unread:1:memoryPeakAtEndBytes', reading(id, 1, { memoryPeakAtEndBytes: null })],
      ['open-unread:0:cpuMicros', reading(id, 0, { cpuMicros: null })],
      ['open-inconsistent:0:memoryPeakAtEndBytes', reading(id, 0, { memoryPeakAtBeginBytes: 0 })],
      [
        'open-inconsistent:0:memoryPeakAtEndBytes',
        reading(id, 0, { memoryPeakAtBeginBytes: 47 << 20 }),
      ],
      ['open-inconsistent:1:peakMemoryBytes', reading(id, 1, { peakMemoryBytes: 47 << 20 })],
      [
        'open-inconsistent:1:sample',
        reading(id, 1, { memoryPeakAtEndBytes: 49 << 20, peakMemoryBytes: 1 }),
      ],
      ['open-inconsistent:0:pageFaults', reading(id, 0, { majorPageFaults: 2_501 })],
      [
        'open-inconsistent:0:pageFaults',
        reading(id, 0, { pageFaults: GOOD_LIMITS.memoryMaxBytes / 4096 + 1 }),
      ],
      ['open-inconsistent:0:elapsedMs', reading(id, 0, { elapsedMs: 120_001 })],
      [
        'open-inconsistent:0:cpuMicros',
        reading(id, 0, { elapsedMs: 1, cpuMicros: 1000 * GOOD_LIMITS.pidsMax + 100_001 }),
      ],
      // The review rows: an open longer than its sample interval, or with more CPU than the
      // cumulative CPU of its worker's sample, or with no positive sampled memory.
      ['open-inconsistent:0:elapsedMs', reading(id, 0, { elapsedMs: 120_000 })],
      ['open-inconsistent:0:elapsedMs', reading(id, 0, { elapsedMs: 202 })],
      ['open-inconsistent:1:elapsedMs', reading(id, 1, { elapsedMs: 202 })],
      ['open-inconsistent:0:cpuMicros', reading(id, 0, { cpuMicros: 120_001 })],
      ['open-inconsistent:1:cpuMicros', reading(id, 1, { cpuMicros: 1_000_000 })],
      ['open-inconsistent:0:peakMemoryBytes', reading(id, 0, { peakMemoryBytes: 0 })],
      ['open-inconsistent:1:peakMemoryBytes', reading(id, 1, { peakMemoryBytes: 0 })],
      // Below the sample CPU, but more than 64 tasks could use in 1 ms plus one period.
      [
        'open-inconsistent:0:cpuMicros',
        {
          samples: goodSamples(id).map((x) => ({ ...x, cpuUsageMicros: 200_000 })),
          ...reading(id, 0, { elapsedMs: 1, cpuMicros: 1000 * GOOD_LIMITS.pidsMax + 100_001 }),
        },
      ],
      ['views-mismatch:0', openEdit(id, 0, (a) => ({ ...a, views: 0 }))],
      ['views-mismatch:1', openEdit(id, 1, (a) => ({ ...a, views: 2 }))],
    ];
    for (const [want, edit] of rows) {
      const got = tag(checkCase(goodRecord(id, edit)));
      expect({ want, got }).toEqual({ want, got: [want] });
    }
    // A peak above memory.max is also above the next outside sample of the worker.
    const over = reading(id, 0, { memoryPeakAtEndBytes: GOOD_LIMITS.memoryMaxBytes + 1 });
    expect(tag(checkCase(goodRecord(id, over)))).toEqual([
      'open-inconsistent:0:memoryMaxBytes',
      'open-inconsistent:0:sample',
    ]);
    // A missing activation sample index is refused, never skipped.
    expect(tag(checkCase(goodRecord(id, { samples: [] })))).toContain('open-inconsistent:0:sample');
    // Every missing reading is named, and none is checked further.
    const none = openEdit(id, 0, (a) => ({
      ...a,
      open: Object.fromEntries(Object.keys(a.open).map((k) => [k, null])) as Activation['open'],
    }));
    expect(tag(checkCase(goodRecord(id, none)))).toEqual(
      Object.keys(goodActivations(id)[0]!.open).map((k) => `open-unread:0:${k}`)
    );
  });

  test('accept an absent sampled peak only for an open shorter than one watchdog interval', () => {
    const id: WorkbookCaseId = 'recover';
    // Fractional durations up to the interval can fall between two ticks.
    for (const elapsedMs of [14.2, 15, SAMPLE_INTERVAL_MS - 0.99, SAMPLE_INTERVAL_MS - 0.001])
      for (const i of [0, 1]) {
        const fast = reading(id, i, { elapsedMs, peakMemoryBytes: null, memorySampleCount: 0 });
        expect({ elapsedMs, i, gaps: checkCase(goodRecord(id, fast)) }).toEqual({
          elapsedMs,
          i,
          gaps: [],
        });
      }
    const rows: [string[], Partial<Activation['open']>][] = [
      // A missed reading stays missing even if the operation was very short.
      [
        ['open-unread:0:peakMemoryBytes'],
        { elapsedMs: 15, memorySampleCount: 1, peakMemoryBytes: null },
      ],
      [
        ['open-unread:0:peakMemoryBytes', 'open-unread:0:memorySampleCount'],
        { elapsedMs: 15, memorySampleCount: null, peakMemoryBytes: null },
      ],
      [['open-inconsistent:0:memorySampleCount'], { memorySampleCount: 0 }],
      [['open-inconsistent:0:memorySampleCount'], { elapsedMs: 15, memorySampleCount: 2 }],
      [['open-inconsistent:0:memorySampleCount'], { elapsedMs: 15, memorySampleCount: 1_000_000 }],
      // Require samples on operations of a watchdog interval or more.
      [
        ['open-unread:0:peakMemoryBytes'],
        { elapsedMs: SAMPLE_INTERVAL_MS, peakMemoryBytes: null, memorySampleCount: 0 },
      ],
      [
        ['open-unread:0:peakMemoryBytes'],
        { elapsedMs: 201, peakMemoryBytes: null, memorySampleCount: 0 },
      ],
      // No elapsed time, no proof: both stay unread.
      [
        ['open-unread:0:elapsedMs', 'open-unread:0:peakMemoryBytes'],
        { elapsedMs: null, peakMemoryBytes: null, memorySampleCount: 0 },
      ],
      // Both exact boundary peaks stay required.
      [
        ['open-unread:0:peakMemoryBytes', 'open-unread:0:memoryPeakAtBeginBytes'],
        {
          elapsedMs: 15,
          peakMemoryBytes: null,
          memorySampleCount: 0,
          memoryPeakAtBeginBytes: null,
        },
      ],
      [
        ['open-unread:0:peakMemoryBytes', 'open-unread:0:memoryPeakAtEndBytes'],
        { elapsedMs: 15, peakMemoryBytes: null, memorySampleCount: 0, memoryPeakAtEndBytes: null },
      ],
      // Only the sampled peak may be absent: every other reading stays required.
      [
        ['open-unread:0:pageFaults'],
        { elapsedMs: 15, peakMemoryBytes: null, memorySampleCount: 0, pageFaults: null },
      ],
      [
        ['open-unread:0:cpuMicros'],
        { elapsedMs: 15, peakMemoryBytes: null, memorySampleCount: 0, cpuMicros: null },
      ],
      // A reading that is present is checked: a zero is never a stand-in for an absent sample.
      [['open-inconsistent:0:peakMemoryBytes'], { elapsedMs: 15, peakMemoryBytes: 0 }],
      // The other checks still apply to a fast open with no sampled peak.
      [
        ['open-inconsistent:0:memoryPeakAtEndBytes'],
        {
          elapsedMs: 15,
          peakMemoryBytes: null,
          memorySampleCount: 0,
          memoryPeakAtBeginBytes: 47 << 20,
        },
      ],
      [
        ['open-inconsistent:0:cpuMicros'],
        { elapsedMs: 15, peakMemoryBytes: null, memorySampleCount: 0, cpuMicros: 120_001 },
      ],
      [
        ['open-inconsistent:0:pageFaults'],
        { elapsedMs: 15, peakMemoryBytes: null, memorySampleCount: 0, majorPageFaults: 2_501 },
      ],
    ];
    for (const [want, over] of rows) {
      const got = tag(checkCase(goodRecord(id, reading(id, 0, over))));
      expect({ over, got }).toEqual({ over, got: want });
    }
  });
});

/** The evidence with record 0 (stored-values) changed by `edit`, as parsed JSON. */
function withEdit(edit: (r: Record<string, any>) => void) {
  const good = JSON.parse(JSON.stringify(goodEvidence()));
  edit(good.cases[0]);
  return good;
}

describe('a malformed activation', () => {
  test('is refused at its fixed path', () => {
    const rows: [string, (r: Record<string, any>) => void][] = [
      ['record', (r) => delete r.activations],
      ['record', (r) => delete r.activationFaults],
      ['activations', (r) => (r.activations = MARK)],
      ['activations', (r) => (r.activations = Array.from({ length: 5 }, () => r.activations[0]))],
      ['activations.0', (r) => (r.activations[0][MARK] = 1)],
      ['activations.0', (r) => (r.activations[0].mode = 1)],
      ['activations.0', (r) => (r.activations[0].mode = 'x'.repeat(65))],
      ['activations.0', (r) => (r.activations[0].views = -1)],
      ['activations.0', (r) => (r.activations[0].work[MARK] = 1)],
      ['activations.0', (r) => delete r.activations[0].work.cells],
      ['activations.0', (r) => (r.activations[0].work.cells = '13')],
      ['activations.0', (r) => (r.activations[0].open.pageFaults = 1.5)],
      ['activations.0', (r) => (r.activations[0].open.pageFaults = MARK)],
      ['activations.0', (r) => delete r.activations[0].open.majorPageFaults],
      ['activations.0', (r) => (r.activations[0].open[MARK] = 0)],
      ['activationFaults', (r) => (r.activationFaults = -1)],
      ['activationFaults', (r) => (r.activationFaults = '0')],
    ];
    for (const [field, edit] of rows) {
      const gaps = evaluateWorkbookEvidence(withEdit(edit), PINS).gaps;
      expect({ field, gaps: tag(gaps) }).toEqual({ field, gaps: [`record-invalid:${field}`] });
      expect(JSON.stringify(gaps)).not.toContain('MARK');
    }
  });

  test('names a mode outside the list only by its gap', () => {
    const gaps = evaluateWorkbookEvidence(
      withEdit((r) => (r.activations[0].mode = MARK.toLowerCase())),
      PINS
    ).gaps;
    expect(tag(gaps)).toEqual(['activation-modes']);
    expect(JSON.stringify(gaps).toLowerCase()).not.toContain('mark');
  });
});
