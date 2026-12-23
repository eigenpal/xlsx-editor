// The fixed checks of the selection totals, with their expected observations, and the bounded
// child process that runs `probe.ts` for one adapter host. The child output is untrusted data:
// only its fixed check keys are read, and any other shape is an error with a constant code. The
// child runs with no shell, a time limit, and an output limit.
//
// The workbook is one worksheet `S` with the numbers of the table below, and row 2 and column B
// hidden (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73; `x:col/@hidden`, `CT_Col`,
// 18.3.1.13). Each number is a different digit place, so a total names the cells that it counts:
//
//   | row | A  | B (hidden) | C    |
//   | --- | -- | ---------- | ---- |
//   | 1   | 1  | 10         | 100  |
//   | 2   | 2  | 20         | 200  | hidden
//   | 3   | 4  | 40         | 400  |
//   | 4   | 8  | 80         | 800  |
//   | 5   | 16 | 160        | 1600 |
//
// The workbook of the adapter checks also has column D: an error value in D1 (`ST_CellType` `e`,
// 18.18.11) and the number 5 in D3. The expected totals and counts are worked out by hand.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { Adapter, SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { Host, SubjectKey } from './subjects.ts';

export const HOSTS: readonly Host[] = ['react', 'vue'];

/**
 * One defect of the harness. Each must give its own fixed outcome in place of the expected one:
 * - `shown`: the workbook hides nothing.
 * - `elsewhere`: the selection starts one row lower.
 * - `rebuild`: the same read runs first on a second copy of the workbook, inside the count.
 * - `native`: the press never reaches the totals, so the browser moves the focus.
 */
export const FAULTS = ['shown', 'elsewhere', 'rebuild', 'native'] as const;
export type Fault = (typeof FAULTS)[number];

export interface TotalsCheck {
  readonly check: string;
  readonly subject: SubjectKey;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  readonly body: string;
  readonly expected: object;
  /** The outcome of each fault that applies to the check. */
  readonly controls: Readonly<Partial<Record<Fault, object>>>;
}

export function totalsBook(options: { shown?: boolean; error?: boolean } = {}): Uint8Array {
  const { shown = false, error = false } = options;
  const line = (r: number, extra: readonly string[] = []) => {
    const unit = 2 ** (r - 1);
    const cells = [c(`A${r}`, unit), c(`B${r}`, unit * 10), c(`C${r}`, unit * 100), ...extra];
    return row(r, cells, r === 2 && !shown ? 'hidden="1"' : '');
  };
  return buildXlsx({
    sheets: [
      {
        name: 'S',
        ...(shown ? {} : { cols: '<cols><col min="2" max="2" width="9" hidden="1"/></cols>' }),
        rows:
          line(1, error ? [c('D1', '#N/A', { t: 'e' })] : []) +
          line(2) +
          line(3, error ? [c('D3', 5)] : []) +
          line(4) +
          line(5),
      },
    ],
  });
}

/**
 * The observation of a core read: its totals, and the work that it did. A read takes the hidden
 * lines from their own records, never from the frozen band, so it builds none for the keys.
 */
const read = (sum: number, count: number, indexBuilds: number, steps: number) => ({
  kind: 'totals',
  sum,
  count,
  indexBuilds,
  hiddenBuilds: 0,
  steps,
});

/**
 * The checks of the two reads. A step is one row, one column, or one cell with content of a row
 * or a column that shows.
 */
export const CORE_CHECKS: readonly TotalsCheck[] = (
  [
    // A1:C3 of a new workbook: rows 1 and 3, columns A and C. Three rows and six cells.
    {
      subject: 'hidden',
      body: 'first',
      expected: read(505, 4, 1, 9),
      controls: {
        shown: read(777, 9, 1, 12),
        elsewhere: read(1212, 4, 1, 9),
        rebuild: read(505, 4, 2, 18),
      },
    },
    // A1:C3 again after an edit hides row 3: a new revision, so the hidden lines are read again.
    // A row height edit records no changed cells, so its first reader also builds the index.
    {
      subject: 'hidden',
      body: 'after-hide',
      expected: read(101, 2, 1, 6),
      controls: {
        shown: read(333, 6, 1, 9),
        elsewhere: read(808, 2, 1, 6),
        rebuild: read(101, 2, 2, 15),
      },
    },
    // The whole grid of a new workbook: the five rows with content, and the twelve cells of the
    // four that show. A cell of the hidden column takes a step and does not count.
    {
      subject: 'index',
      body: 'whole-grid',
      expected: read(2929, 8, 1, 17),
      controls: {
        shown: read(3441, 15, 1, 20),
        elsewhere: read(2828, 6, 1, 13),
        rebuild: read(2929, 8, 2, 34),
      },
    },
    // A4:C5 after A1:C3 of the same revision: no build, two rows and six cells.
    {
      subject: 'index',
      body: 'same-revision',
      expected: read(2424, 4, 0, 8),
      controls: {
        shown: read(2664, 6, 0, 8),
        elsewhere: read(1616, 2, 0, 4),
        rebuild: read(2424, 4, 1, 16),
      },
    },
  ] as const
).map((k) => ({
  ...k,
  check: `selection-totals.${k.subject}.active.${k.body}`,
  adapter: 'core',
  state: 'active',
}));

const ERROR_TEXT = 'No totals. A selected cell shows an error.';

/**
 * The checks of the press on the totals, in each host and mode: on a number of the totals of
 * A1:C3, and on the reason that D1:D3 shows no totals. The press keeps the focus on the grid,
 * keeps the selection, and reads no cell again.
 */
export const PAGE_CHECKS: readonly TotalsCheck[] = HOSTS.flatMap((host) =>
  (['editable', 'read-only'] as const).flatMap((state) =>
    [
      {
        body: 'number',
        at: { text: 'Sum 505Average 126.25Count 4', selection: 'A1:C3' },
        lower: { text: 'Sum 1,212Average 303Count 4', selection: 'A2:C4' },
      },
      {
        body: 'reason',
        at: { text: ERROR_TEXT, selection: 'D1:D3' },
        lower: { text: 'Sum 5Average 5Count 1', selection: 'D2:D4' },
      },
    ].map(({ body, at, lower }) => {
      const kept = { taken: true, focus: 'grid', steps: 0 };
      return {
        check: `selection-totals.${host}.${state}.${body}`,
        subject: host,
        adapter: host,
        state,
        body,
        expected: { ...at, ...kept },
        controls: {
          elsewhere: { ...lower, ...kept },
          native: { ...at, taken: false, focus: 'page', steps: 0 },
        },
      };
    })
  )
);

const PROBE = join(import.meta.dir, 'probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 180_000;
const MAX_OUTPUT = 256 * 1024;

/** What one run observed: each check with no fault, and each check under each fault. */
export interface Run {
  readonly observed: Readonly<Record<string, unknown>>;
  readonly faults: Readonly<Partial<Record<Fault, Readonly<Record<string, unknown>>>>>;
  readonly errors: readonly string[];
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** Read only the fixed check keys of one probe line. */
export function readProbe(host: Host, text: string): Run {
  const fail = (code: string): Run => ({
    observed: {},
    faults: {},
    errors: [`selection-totals: ${host} ${code}`],
  });
  let parsed: unknown;
  try {
    parsed = JSON.parse(text.trim().split('\n').pop() ?? '');
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  const { observed, elsewhere, native } = parsed;
  if (parsed.host !== host || !isRecord(observed) || !isRecord(elsewhere) || !isRecord(native))
    return fail('probe output has another shape');
  const keys = new Set(PAGE_CHECKS.filter((k) => k.adapter === host).map((k) => k.check));
  if ([observed, elsewhere, native].some((o) => Object.keys(o).some((k) => !keys.has(k))))
    return fail('probe output has an unknown check');
  return { observed, faults: { elsewhere, native }, errors: [] };
}

/** Run the probe of `host` in a child process. */
export function runProbe(host: Host): Run {
  const child = spawnSync(process.execPath, [PROBE, host], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
    killSignal: 'SIGKILL',
  });
  if (child.error || child.status !== 0)
    return { observed: {}, faults: {}, errors: [`selection-totals: ${host} probe did not finish`] };
  return readProbe(host, child.stdout);
}
