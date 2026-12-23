// The checks of the end of a series of clicks (`DoublePress.close`,
// `packages/core/src/editor/double-press.ts`). After the grid moved the editor of a double-click
// away, the third click of the same series edits that cell again. A click that the browser counts as
// a first one starts another series, and ends the one before. Without that end, a third click
// somewhere else would take the user back to the old cell and open its editor.
//
// The cases run in each adapter, in one bounded child process with a DOM of its own
// (`series-probe.ts`). They need no browser and no port. Each case starts with a double-click on B3
// of the workbook of `cases.ts`, between whose presses the page moves the grid down by one row.
//
// Each `want` was written from the comments of the class, not from a run. Each case has a fault
// with an exact result of its own, which must show too, or the run gives no record:
// - `kept`: `close` does nothing. The later third click opens B3 again.
// - `counted-first`: the browser counts the further click as a first one too. It ends the series,
//   so the press keeps B2, which is under the pointer now.
// - `stay`: the root stays mounted, so the later clicks reach the grid.

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { subjectsOf, type Inventory, type OutcomeEvidence } from '../../action-inventory/index.ts';
import { childOutput } from '../format-dialog/index.ts';
import { ADAPTERS, OWNER, clickWorkbook, type ClickAdapter } from './cases.ts';

/** The inventory site. */
export const SERIES_SITE = 'lifecycle:core/DoublePress:close>DoublePress.close';
const STATES = ['active', 'disposed'] as const;

/**
 * - `again`: a press at the place of the double-click, which the browser counts as the third click.
 * - `first`, `second`, `third`: the clicks of a later series, on the two sides of the border of B4
 *   and C4, as the browser counts them. The first is on B4 and the others are on C4.
 * - `unmount`: the page unmounts the root.
 */
export type SeriesStep = 'again' | 'first' | 'second' | 'third' | 'unmount';
export type SeriesFault = 'kept' | 'counted-first' | 'stay';

export interface SeriesObservation {
  /** The calls of `close` after the double-click. */
  readonly closes: number;
  /** The text of the open cell editor, or null. */
  readonly opened: string | null;
  /** Whether the whole text of the open cell editor is selected. */
  readonly whole: boolean;
  readonly selection: string | null;
}

export interface SeriesCase {
  /** The check ID after the owner and the adapter. */
  readonly name: string;
  readonly state: (typeof STATES)[number];
  readonly steps: readonly SeriesStep[];
  readonly want: SeriesObservation;
  readonly fault: SeriesFault;
  readonly faultWant: SeriesObservation;
}

const reopened = (closes: number): SeriesObservation => ({
  closes,
  opened: '302',
  whole: true,
  selection: 'B3',
});
const selected = (closes: number, selection: string | null): SeriesObservation => ({
  closes,
  opened: null,
  whole: false,
  selection,
});

export const SERIES_CASES: readonly SeriesCase[] = [
  {
    name: 'active.later-series',
    state: 'active',
    steps: ['first', 'second', 'third'],
    want: selected(1, 'C4'),
    fault: 'kept',
    faultWant: reopened(1),
  },
  {
    name: 'active.same-series',
    state: 'active',
    steps: ['again'],
    want: reopened(0),
    fault: 'counted-first',
    faultWant: selected(1, 'B2'),
  },
  {
    // The second first click ends a series that ended before.
    name: 'disposed.ended-before',
    state: 'disposed',
    steps: ['first', 'first', 'second', 'third'],
    want: selected(2, 'C4'),
    fault: 'kept',
    faultWant: reopened(2),
  },
  {
    // The surface went, and its listeners with it.
    name: 'disposed.unmounted',
    state: 'disposed',
    steps: ['unmount', 'first', 'second', 'third'],
    want: selected(0, null),
    fault: 'stay',
    faultWant: selected(1, 'C4'),
  },
];

/** The output of `series-probe.ts`: for each case, in order, its result and that of its fault. */
export interface SeriesOutput {
  readonly schema: 1;
  readonly adapter: ClickAdapter;
  readonly rows: readonly (readonly [SeriesObservation, SeriesObservation])[];
}

const PROBE = join(import.meta.dir, 'series-probe.ts');
const ROOT = join(import.meta.dir, '../../../..');

/** Runs the cases of one adapter in a child process, with a time limit and an output limit. */
export function runSeries(adapter: ClickAdapter): ReturnType<typeof childOutput> {
  return childOutput(
    spawnSync(process.execPath, [PROBE, adapter], {
      cwd: ROOT,
      timeout: 120_000,
      maxBuffer: 16 * 1024,
      killSignal: 'SIGKILL',
      stdio: ['ignore', 'pipe', 'ignore'],
    })
  );
}

const digest = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex');
const outcome = (o: SeriesObservation) =>
  `v-${digest([o.closes, o.opened, o.whole, o.selection]).slice(0, 40)}`;

/**
 * The records of the site from each adapter, bound to `head`. The output of a child is untrusted:
 * it must equal the results of the cases, and an error gives no record of that adapter.
 */
export function seriesRecords(
  head: Inventory,
  run: typeof runSeries = runSeries
): { records: OutcomeEvidence[]; errors: string[] } {
  const label = `${OWNER}.series`;
  const s = subjectsOf(head).get(SERIES_SITE);
  if (
    s?.kind !== 'route' ||
    s.adapters.join() !== ADAPTERS.join() ||
    s.states.join() !== STATES.join()
  )
    return { records: [], errors: [`${label}: the inventory does not list the site as covered`] };
  const book = createHash('sha256').update(clickWorkbook()).digest('hex');
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const adapter of ADAPTERS) {
    const { output, error } = run(adapter);
    const want: SeriesOutput = {
      schema: 1,
      adapter,
      rows: SERIES_CASES.map((k) => [k.want, k.faultWant]),
    };
    if (error || !isDeepStrictEqual(output, want)) {
      errors.push(`${label}.${adapter}: ${error ?? 'outcome is not verified'}`);
      continue;
    }
    for (const k of SERIES_CASES)
      records.push({
        subject: { kind: s.kind, id: SERIES_SITE },
        fingerprint: s.fingerprint,
        check: `${label}.${adapter}.${k.name}`,
        adapter,
        state: k.state,
        inputDigest: digest([adapter, k.name, k.state, k.steps, book]),
        expected: outcome(k.want),
        actual: outcome(k.want),
      });
  }
  return { records, errors };
}
