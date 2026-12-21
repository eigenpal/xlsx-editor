// The worker opens of the workbook study (server-workbook-calculation task 2.2). Test-only. The
// events are tiny synthetic objects, and the only workbook read is the committed 3 KiB fixture,
// counted once to check the fixture expectations. Nothing starts a supervisor or a worker.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { readXlsxCounted } from '@xlsx-editor.dev/core/store';
import { unzipSync } from 'fflate';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { OPEN_FRAME_BYTES } from '../../packages/server/src/workbook/protocol';
import { OPEN_READING_KEYS, summarizeActivations } from './activations';
import { FIXTURE_OPEN_WORK, MAX_ACTIVATIONS, OPEN_FRAME_HEADER_BYTES } from './cases';

const root = join(import.meta.dir, '../..');
const ev = (e: Record<string, unknown>) => e as unknown as SupervisorEvent;
const MARK = 'MARK-secret-text';
const READINGS = {
  elapsedMs: 40,
  cpuMicros: 60_000,
  peakMemoryBytes: 44 << 20,
  memorySampleCount: 1,
  memoryPeakAtBeginBytes: 30 << 20,
  memoryPeakAtEndBytes: 46 << 20,
  pageFaults: 2_500,
  majorPageFaults: 3,
};
/** The supervisor clock of the synthetic events: each event is 1 ms after the one before. */
let clock = 0;
const at = () => ++clock;
/** The job of an operation in these tests: 0 for an open, else its operation number. */
const jobOf = (op: unknown, command: string) => (command === 'open' ? 0 : op);
const began = (worker: unknown, op: unknown, command = 'open', extra: object = {}) =>
  ev({
    kind: 'operation-began',
    atMs: at(),
    worker,
    op,
    job: jobOf(op, command),
    command,
    attempt: 1,
    waitMs: 0,
    ...extra,
  });
const ended = (worker: unknown, op: unknown, command = 'open', extra: object = {}) =>
  ev({
    kind: 'operation-ended',
    atMs: at(),
    worker,
    op,
    job: jobOf(op, command),
    command,
    end: 'completed',
    replyBytes: 32,
    ...READINGS,
    ...extra,
  });
const opened = (worker: unknown, mode: unknown = 'new', work: unknown = { ...FIXTURE_OPEN_WORK }) =>
  ev({ kind: 'workbook-opened', atMs: at(), worker, mode, work });
const ready = (worker: unknown) => ev({ kind: 'worker-ready', atMs: at(), worker });
const jobEnded = (job: unknown, cause = 'completed') =>
  ev({ kind: 'job-ended', atMs: at(), job, cause, contributors: 1, shutdown: false });
const retired = (worker: unknown, cause = 'close') =>
  ev({
    kind: 'worker-retired',
    atMs: at(),
    worker,
    cause,
    attribution: 'closed',
    cleanup: 'verified',
    limit: 'none',
    pidsEvents: 0,
    peakMemoryBytes: null,
    cpuMicros: null,
  });
/** One open of `worker` as operation `op`, in the order that the supervisor reports it. */
const openOf = (worker: number, op: number, mode = 'new', extra: object = {}) => [
  began(worker, op),
  ended(worker, op, 'open', extra),
  opened(worker, mode),
  ready(worker),
];
/** One completed client operation of `worker` as operation `op`, and the end of its job. */
const viewOf = (worker: unknown, op: number, command = 'view', extra: object = {}) => {
  const first = began(worker, op, command);
  const last = ended(worker, op, command, extra);
  const end = (last as unknown as { end: unknown }).end;
  return [first, last, jobEnded(op, end === 'completed' ? 'completed' : 'failed')];
};
/** A whole worker life: its open, `views` views and its retirement. */
const life = (worker: number, op: number, views = 0, mode = 'new', cause = 'close') => [
  ...openOf(worker, op, mode),
  ...Array.from({ length: views }, (_, i) => viewOf(worker, op + 1 + i)).flat(),
  retired(worker, cause),
];

describe('the fixture expectations', () => {
  test('equal one counted read of the committed input, and the frame header of the protocol', () => {
    const bytes = readFileSync(join(root, 'fixtures/items/items-manual.xlsx'));
    const read = readXlsxCounted(bytes);
    expect(read.result.ok).toBe(true);
    const { temporaryBytes, ...counts } = FIXTURE_OPEN_WORK;
    // Only the work keys of an open: a count that the open work block omits is not compared.
    const keys = Object.keys(counts) as (keyof typeof counts)[];
    expect(Object.fromEntries(keys.map((k) => [k, read.counts[k]]))).toEqual(counts);
    expect(OPEN_FRAME_HEADER_BYTES).toBe(OPEN_FRAME_BYTES);
    const c = read.counts;
    expect(temporaryBytes).toBe(
      OPEN_FRAME_BYTES + c.compressedBytes + c.expandedBytes + c.peakXmlDecodeBytes
    );
  });

  test('equal an independent count of the raw ZIP items of the committed input', () => {
    // Each ZIP item is one part (ECMA-376 Part 2, 7.3.2). A plain count over the inflated items,
    // with no package or tree code: start tags, and `x:c` start tags in the worksheet parts.
    const items = unzipSync(readFileSync(join(root, 'fixtures/items/items-manual.xlsx')));
    const names = Object.keys(items);
    let expandedBytes = 0;
    let peakXmlDecodeBytes = 0;
    let parsedElements = 0;
    let cells = 0;
    for (const name of names) {
      const data = items[name]!;
      const text = new TextDecoder().decode(data);
      expandedBytes += data.length;
      peakXmlDecodeBytes = Math.max(peakXmlDecodeBytes, 2 * text.length);
      parsedElements += (text.match(/<[A-Za-z_][^>]*>/g) ?? []).length;
      if (name.startsWith('xl/worksheets/')) cells += (text.match(/<c[\s>]/g) ?? []).length;
    }
    expect({
      entries: names.length,
      xmlParts: names.filter((n) => /\.(xml|rels)$/.test(n)).length,
      expandedBytes,
      peakXmlDecodeBytes,
      parsedElements,
      cells,
    }).toEqual({
      entries: FIXTURE_OPEN_WORK.entries,
      xmlParts: FIXTURE_OPEN_WORK.xmlParts,
      expandedBytes: FIXTURE_OPEN_WORK.expandedBytes,
      peakXmlDecodeBytes: FIXTURE_OPEN_WORK.peakXmlDecodeBytes,
      parsedElements: FIXTURE_OPEN_WORK.parsedElements,
      cells: FIXTURE_OPEN_WORK.cells,
    });
  });
});

describe('the pairing of open events', () => {
  test('pairs each open with its worker, operation and phases, as the supervisor reports them', () => {
    const s = summarizeActivations([
      ...openOf(3, 1),
      ...viewOf(3, 2),
      // A refused view, and an operation other than a view, are no warm reuse.
      ...viewOf(3, 3, 'view', { end: 'refused' }),
      ...viewOf(3, 4, 'edit'),
      // The planned loss: the next worker recovers the session, and the close retires it.
      retired(3, 'connection-closed'),
      ev({
        kind: 'refused',
        atMs: at(),
        reason: 'not-resident',
        admission: 'none',
        residency: 'none',
      }),
      ...openOf(4, 5, 'recover', { pageFaults: null, majorPageFaults: undefined }),
      ...viewOf(4, 6),
      ...viewOf(4, 7),
      retired(4),
    ]);
    expect(s.faults).toBe(0);
    // A failed open keeps no activation and is no fault.
    expect(
      summarizeActivations([began(5, 1), ended(5, 1, 'open', { end: 'failed' }), retired(5)])
    ).toEqual({ activations: [], faults: 0 });
    // A client job may run a new attempt after each one that did not complete.
    const retry = summarizeActivations([
      ...openOf(3, 1),
      began(3, 2, 'view'),
      ended(3, 2, 'view', { end: 'failed' }),
      began(3, 3, 'view', { job: 2, attempt: 2 }),
      ended(3, 3, 'view', { job: 2, end: 'failed' }),
      began(3, 4, 'view', { job: 2, attempt: 3 }),
      ended(3, 4, 'view', { job: 2 }),
      jobEnded(2),
      retired(3),
    ]);
    expect({ faults: retry.faults, views: retry.activations[0]!.views }).toEqual({
      faults: 0,
      views: 1,
    });
    // Either loss cause comes before a recovery, and an eviction before a restore.
    for (const [cause, mode] of [
      ['lost', 'recover'],
      ['connection-closed', 'recover'],
      ['evict', 'restore'],
    ] as const) {
      const next = summarizeActivations([...life(3, 1, 1, 'new', cause), ...life(4, 3, 1, mode)]);
      expect({ cause, faults: next.faults, kept: next.activations.length }).toEqual({
        cause,
        faults: 0,
        kept: 2,
      });
    }
    expect(s.activations.map((a) => [a.mode, a.views])).toEqual([
      ['new', 1],
      ['recover', 2],
    ]);
    expect({ ...s.activations[0]!.open }).toEqual(READINGS);
    expect({ ...s.activations[1]!.open }).toEqual({
      ...READINGS,
      pageFaults: null,
      majorPageFaults: null,
    });
    expect({ ...s.activations[0]!.work }).toEqual({ ...FIXTURE_OPEN_WORK });
    // No worker, operation or job ordinal, and no time, leaves the summary.
    expect(Object.keys(s.activations[0]!).sort()).toEqual(['mode', 'open', 'views', 'work']);
    expect(Object.keys(s.activations[0]!.open)).toEqual([...OPEN_READING_KEYS]);
    expect(summarizeActivations([])).toEqual({ activations: [], faults: 0 });
  });

  test('keeps a fractional elapsed time exactly as measured', () => {
    // The supervisor clock gives fractional milliseconds: a measured open is never refused for
    // it, and never rounded: 49.01 ms stays below the 50 ms watchdog interval.
    for (const elapsedMs of [
      14.205687,
      49.01,
      49.999999,
      14,
      0.000001,
      0,
      Number.MIN_VALUE,
      Number.MAX_SAFE_INTEGER - 1,
    ]) {
      const s = summarizeActivations([...openOf(3, 1, 'new', { elapsedMs }), retired(3)]);
      expect({ elapsedMs, faults: s.faults, kept: s.activations[0]!.open.elapsedMs }).toEqual({
        elapsedMs,
        faults: 0,
        kept: elapsedMs,
      });
    }
    // Only a duration may be fractional; an impossible duration stays missing and is a fault.
    for (const elapsedMs of [
      -0.5,
      -Number.MIN_VALUE,
      Number.NaN,
      Number.POSITIVE_INFINITY,
      '14',
      Number.MAX_SAFE_INTEGER,
      2 ** 60,
    ]) {
      const s = summarizeActivations([...openOf(3, 1, 'new', { elapsedMs }), retired(3)]);
      expect({ faults: s.faults, kept: s.activations[0]!.open.elapsedMs }).toEqual({
        faults: 1,
        kept: null,
      });
    }
    for (const k of OPEN_READING_KEYS.filter((k) => k !== 'elapsedMs')) {
      const s = summarizeActivations([...openOf(3, 1, 'new', { [k]: 1.5 }), retired(3)]);
      expect({ k, faults: s.faults, kept: s.activations[0]!.open[k] }).toEqual({
        k,
        faults: 1,
        kept: null,
      });
    }
  });

  test('counts each event that does not pair exactly, or breaks the contract, as a fault', () => {
    const W = { ...FIXTURE_OPEN_WORK };
    const rows: [string, SupervisorEvent[], number, number][] = [
      ['opened without an open', [opened(3), retired(3)], 2, 0],
      ['open without an opened event', [began(3, 1), ended(3, 1), retired(3)], 0, 0],
      // It retires with its open running, and the open never ends.
      ['open never ended', [began(3, 1), retired(3)], 2, 0],
      ['worker never retired', openOf(3, 1), 1, 1],
      ['retired twice', [...life(3, 1), retired(3)], 1, 1],
      ['retired without a life', [retired(3)], 1, 0],
      ['an event after retirement', [...life(3, 1), ...viewOf(3, 2)], 2, 1],
      ['view on an unopened worker', [...life(3, 1), ...viewOf(4, 2), retired(4)], 3, 1],
      ['view before the open', [...viewOf(3, 1), ...life(3, 2)], 2, 1],
      [
        'view between open and ready',
        [began(3, 1), ended(3, 1), opened(3), ...viewOf(3, 2), ready(3), retired(3)],
        2,
        1,
      ],
      [
        'view before opened',
        [began(3, 1), ended(3, 1), ...viewOf(3, 2), opened(3), ready(3), retired(3)],
        2,
        1,
      ],
      [
        // The two recovery views, each ended by the other worker.
        'swapped view workers',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(4, 2, 'view'),
          retired(3, 'connection-closed'),
          ...openOf(4, 3, 'recover'),
          began(4, 4, 'view'),
          ended(3, 4, 'view'),
          retired(4),
        ],
        8,
        2,
      ],
      ['a wrong began worker', [began(4, 1), ended(3, 1), opened(3), ready(3), retired(3)], 6, 0],
      ['a wrong op number', [began(3, 1), ended(3, 2), opened(3), ready(3), retired(3)], 5, 0],
      [
        'a wrong command',
        [began(3, 1), ended(3, 1, 'view'), opened(3), ready(3), retired(3)],
        5,
        0,
      ],
      // The runner reserves operation 0 for an operation that never began.
      ['op 0 on both ends', [began(3, 0), ended(3, 0), opened(3), ready(3), retired(3)], 5, 0],
      [
        'a wrong job on an end',
        [...openOf(3, 1), began(3, 2, 'view'), ended(3, 2, 'view', { job: 22 }), retired(3)],
        4,
        1,
      ],
      [
        'a job that is not a count',
        [
          ev({ ...(began(3, 1) as object), job: -1 }),
          ended(3, 1, 'open', { job: -1 }),
          opened(3),
          ready(3),
          retired(3),
        ],
        5,
        0,
      ],
      [
        'overlapping views on one worker',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          began(3, 3, 'view'),
          ended(3, 2, 'view'),
          ended(3, 3, 'view'),
          retired(3),
        ],
        3,
        1,
      ],
      [
        'retired while an operation runs',
        [...openOf(3, 1), began(3, 2, 'view'), retired(3), ended(3, 2, 'view')],
        3,
        1,
      ],
      [
        'swapped recovery retire causes',
        [...life(3, 1, 1, 'new', 'close'), ...life(4, 3, 1, 'recover', 'connection-closed')],
        3,
        2,
      ],
      [
        'a second worker before the first retired',
        [...openOf(3, 1), ...openOf(4, 2, 'recover'), retired(3, 'lost'), retired(4)],
        5,
        1,
      ],
      ['a recovery as the first open', life(3, 1, 0, 'recover'), 1, 1],
      ['a new open after a loss', [...life(3, 1, 0, 'new', 'lost'), ...life(4, 2)], 1, 2],
      [
        'a recovery after an eviction',
        [...life(3, 1, 0, 'new', 'evict'), ...life(4, 2, 0, 'recover')],
        1,
        2,
      ],
      [
        'a restore after a loss',
        [...life(3, 1, 0, 'new', 'lost'), ...life(4, 2, 0, 'restore')],
        1,
        2,
      ],
      ['a last worker that is lost', life(3, 1, 0, 'new', 'lost'), 1, 1],
      [
        'a cause that is not listed',
        [...life(3, 1, 0, 'new', MARK), ...life(4, 2, 0, 'recover')],
        2,
        2,
      ],
      // The job of each operation: 0 for an open, positive for a client operation, each job
      // begun in order, run one attempt at a time and ended once, in order, after its attempt.
      [
        'a view with job 0',
        [
          ...openOf(3, 1),
          began(3, 2, 'view', { job: 0 }),
          ended(3, 2, 'view', { job: 0 }),
          jobEnded(0),
          retired(3),
        ],
        2,
        1,
      ],
      [
        'an open with a client job',
        [
          began(3, 1, 'open', { job: 1 }),
          ended(3, 1, 'open', { job: 1 }),
          opened(3),
          ready(3),
          retired(3),
        ],
        1,
        1,
      ],
      [
        'attempt 0',
        [began(3, 1, 'open', { attempt: 0 }), ended(3, 1), opened(3), ready(3), retired(3)],
        1,
        1,
      ],
      [
        'two operations of one completed job',
        [
          ...openOf(3, 1),
          ...viewOf(3, 2),
          began(3, 3, 'view', { job: 2 }),
          ended(3, 3, 'view', { job: 2 }),
          retired(3),
        ],
        1,
        1,
      ],
      [
        'job ends swapped',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(3, 2, 'view'),
          began(3, 3, 'view'),
          ended(3, 3, 'view'),
          jobEnded(3),
          jobEnded(2),
          retired(3),
        ],
        1,
        1,
      ],
      [
        'a job end for an unknown job',
        [...openOf(3, 1), ...viewOf(3, 2), jobEnded(44), retired(3)],
        1,
        1,
      ],
      [
        'a missing job end',
        [...openOf(3, 1), began(3, 2, 'view'), ended(3, 2, 'view'), retired(3)],
        1,
        1,
      ],
      ['a job ended twice', [...openOf(3, 1), ...viewOf(3, 2), jobEnded(2), retired(3)], 1, 1],
      [
        'a job end before its operation ended',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          jobEnded(2, 'failed'),
          ended(3, 2, 'view'),
          retired(3),
        ],
        1,
        1,
      ],
      [
        'a completed job whose attempt failed',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(3, 2, 'view', { end: 'failed' }),
          jobEnded(2, 'completed'),
          retired(3),
        ],
        1,
        1,
      ],
      [
        'job ids out of order',
        [
          ...openOf(3, 1),
          ...viewOf(3, 5),
          began(3, 6, 'view', { job: 4 }),
          ended(3, 6, 'view', { job: 4 }),
          jobEnded(4),
          retired(3),
        ],
        2,
        1,
      ],
      [
        'a retry with a wrong attempt',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(3, 2, 'view', { end: 'failed' }),
          began(3, 3, 'view', { job: 2, attempt: 3 }),
          ended(3, 3, 'view', { job: 2 }),
          jobEnded(2),
          retired(3),
        ],
        2,
        1,
      ],
      [
        'a first attempt that is not 1',
        [
          ...openOf(3, 1),
          ...viewOf(3, 2).map((e, i) => (i === 0 ? ev({ ...(e as object), attempt: 2 }) : e)),
          retired(3),
        ],
        2,
        1,
      ],
      [
        'a retry after its job ended',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(3, 2, 'view', { end: 'failed' }),
          jobEnded(2, 'failed'),
          began(3, 3, 'view', { job: 2, attempt: 2 }),
          ended(3, 3, 'view', { job: 2, end: 'failed' }),
          retired(3),
        ],
        1,
        1,
      ],
      [
        'a retry while its attempt runs',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          began(3, 3, 'view', { job: 2, attempt: 2 }),
          ended(3, 2, 'view', { end: 'failed' }),
          ended(3, 3, 'view', { job: 2, end: 'failed' }),
          jobEnded(2, 'failed'),
          retired(3),
        ],
        2,
        1,
      ],
      [
        'a job end repeated after a swap',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(3, 2, 'view'),
          began(3, 3, 'view'),
          ended(3, 3, 'view'),
          jobEnded(3),
          jobEnded(2),
          jobEnded(3),
          retired(3),
        ],
        2,
        1,
      ],
      [
        'a retry after a completed attempt',
        [
          ...openOf(3, 1),
          began(3, 2, 'view'),
          ended(3, 2, 'view'),
          began(3, 3, 'view', { job: 2, attempt: 2 }),
          ended(3, 3, 'view', { job: 2 }),
          jobEnded(2),
          retired(3),
        ],
        1,
        1,
      ],
      // The supervisor clock is monotonic.
      [
        'a time before the event before it',
        [...openOf(3, 1), ev({ ...(retired(3) as object), atMs: 0 })],
        1,
        1,
      ],
      ['a negative time', [...openOf(3, 1), ev({ ...(retired(3) as object), atMs: -5 })], 1, 1],
      [
        'a time that is not a number',
        [...openOf(3, 1), ev({ ...(retired(3) as object), atMs: '99' })],
        1,
        1,
      ],
      ['no time', [...openOf(3, 1), ev({ ...(retired(3) as object), atMs: undefined })], 1, 1],
      ['a reused op number', [...openOf(3, 1), ...viewOf(3, 1), retired(3)], 3, 1],
      ['a wrong ready worker', [began(3, 1), ended(3, 1), opened(3), ready(4), retired(3)], 1, 1],
      ['ready twice', [...openOf(3, 1), ready(3), retired(3)], 1, 1],
      ['ready before opened', [began(3, 1), ended(3, 1), ready(3), opened(3), retired(3)], 1, 1],
      ['two opens on one worker', [...openOf(3, 1), ...openOf(3, 2), retired(3)], 3, 1],
      [
        'two opened events on one worker',
        [...openOf(3, 1), opened(3, 'recover'), retired(3)],
        1,
        1,
      ],
      ['an unknown mode', [began(3, 1), ended(3, 1), opened(3, MARK), retired(3)], 1, 0],
      ['a mode that is not text', [began(3, 1), ended(3, 1), opened(3, 1), retired(3)], 1, 0],
      [
        'an extra work field',
        [began(3, 1), ended(3, 1), opened(3, 'new', { ...W, [MARK]: 1 }), retired(3)],
        1,
        0,
      ],
      [
        'a missing work field',
        [began(3, 1), ended(3, 1), opened(3, 'new', { ...W, cells: undefined }), retired(3)],
        1,
        0,
      ],
      [
        'a negative work count',
        [began(3, 1), ended(3, 1), opened(3, 'new', { ...W, entries: -1 }), retired(3)],
        1,
        0,
      ],
      [
        'a work count that is text',
        [began(3, 1), ended(3, 1), opened(3, 'new', { ...W, cells: '13' }), retired(3)],
        1,
        0,
      ],
      ['no work object', [began(3, 1), ended(3, 1), opened(3, 'new', null), retired(3)], 1, 0],
      ['an invalid worker', [began(0, 1), ended(0, 1), opened(0), began('3', 2)], 4, 0],
      ['an invalid op', [began(3, -1), ended(3, -1), began(3, 1.5)], 3, 0],
      ['a reading that is text', [...openOf(3, 1, 'new', { pageFaults: MARK }), retired(3)], 1, 1],
      ['a fractional count', [...openOf(3, 1, 'new', { cpuMicros: 1.5 }), retired(3)], 1, 1],
      ['an open with no reply', [...openOf(3, 1, 'new', { replyBytes: 0 }), retired(3)], 1, 1],
      [
        'a view with no reply',
        [...openOf(3, 1), ...viewOf(3, 2, 'view', { replyBytes: 0 }), retired(3)],
        1,
        1,
      ],
      [
        'a reply size that is text',
        [...openOf(3, 1, 'new', { replyBytes: '32' }), retired(3)],
        1,
        1,
      ],
    ];
    const got = rows.map(([name, events]) => {
      const s = summarizeActivations(events);
      expect(JSON.stringify(s)).not.toContain('MARK');
      return [name, s.faults, s.activations.length];
    });
    expect(got).toEqual(rows.map(([name, , faults, kept]) => [name, faults, kept]));
    // A view that another worker ended never counts as warm reuse.
    const swapped = summarizeActivations(rows.find(([n]) => n === 'swapped view workers')![1]);
    expect(swapped.activations.map((a) => a.views)).toEqual([0, 0]);
    // An unreadable reading is kept as missing, never as a zero.
    const text = summarizeActivations([...openOf(3, 1, 'new', { pageFaults: MARK }), retired(3)]);
    expect(text.activations[0]!.open.pageFaults).toBeNull();
  });

  test('keeps at most the bound of activations and counts the rest', () => {
    // Each worker is lost and the next recovers the session; the close retires the last one.
    const n = MAX_ACTIVATIONS + 2;
    const events = Array.from({ length: n }, (_, i) =>
      life(i + 1, 10 * i + 1, 0, i === 0 ? 'new' : 'recover', i === n - 1 ? 'close' : 'lost')
    ).flat();
    const s = summarizeActivations(events);
    expect(s.activations).toHaveLength(MAX_ACTIVATIONS);
    // Each worker past the bound: its opened event, then its ready event, is out of order.
    expect(s.faults).toBe(4);
  });
});
