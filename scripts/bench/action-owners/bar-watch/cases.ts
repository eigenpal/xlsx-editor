// The fixed checks of the size watch of the toolbar and the menu bar, with their expected
// observations, and the bounded child process that runs `probe.ts` for one adapter host. The
// child output is untrusted data: only its fixed check keys are read, and any other shape is an
// error with a constant code. The child runs with no shell, a time limit, and an output limit.
//
// The workbook is one worksheet `S` (ECMA-376 Part 1, 18.2.19, `CT_Sheet`) with one row
// (18.3.1.73, `CT_Row`) of stored values (18.3.1.4, `CT_Cell`), built by the repository's
// fixture builder: the same bytes on every run.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { BAR_WATCH_SUBJECTS, type Bar, type Host } from './subjects.ts';

export const HOSTS: readonly Host[] = ['react', 'vue'];
export const BARS: readonly Bar[] = ['toolbar', 'menu'];

/**
 * The harness faults of a probe run. `early` runs the animation frame callback of a bar at once,
 * `keepFrame` makes a cancel of an animation frame do nothing, and `keepWatch` makes a
 * disconnect of a size observer do nothing.
 */
export const FAULTS = ['early', 'keepFrame', 'keepWatch'] as const;
export type Fault = (typeof FAULTS)[number];

/**
 * The widths of a run, in CSS pixels. Every item (a toolbar group or a menu) fits in `WIDE`. The
 * More control takes 40, so three items of `ITEM_WIDTH` fit beside it in `NARROW`, and a first
 * item of `GROWN` leaves room for three others in `WIDE`.
 */
export const WIDE = 1280;
export const NARROW = 390;
export const ITEM_WIDTH = 100;
export const GROWN = 900;

/** The cell of the open edit, F26, and its text. */
export const CELL = { row: 25, col: 5 };
export const DRAFT = '3.5';

/** The generated workbook of every run. */
export function barBook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }] });
}

/** What a run depends on beside the source: a changed input changes the digest of each record. */
export const runInput = () => ({ WIDE, NARROW, ITEM_WIDTH, GROWN, CELL, DRAFT });

/**
 * The bar after its frames: the items that left it, or the items that stay beside the More
 * control. `once` tells that one live watch holds the bar and each item that it shows.
 */
const whole = { left: 0, more: false, once: true, undelivered: 0 };
const short = (items: number) => ({ items, more: true, once: true, undelivered: 0 });
/** A bar that no watch follows: every item shows. */
const free = { left: 0, more: false, watched: 0, undelivered: 0 };

export interface BarWatchCheck {
  readonly check: string;
  readonly host: Host;
  readonly subject: string;
  readonly state: SubjectState;
  readonly expected: unknown;
  /** The harness faults that must change the outcome. */
  readonly faults: readonly Fault[];
}

/**
 * The six checks of each subject.
 *
 * Active: a new watch starts in the next frame and reports a size that changed before it. The
 * bar follows four changes of its width during an open edit, and a change of one item alone. No
 * box stays undelivered, and the edit keeps its text.
 *
 * Disposed: with `overflow` off, and after the bar unmounts while the editor stays ready, no
 * watch is left and a new width changes nothing. An unmount before the first frame of a watch
 * leaves no frame that starts it.
 */
export function barWatchChecks(): BarWatchCheck[] {
  return BAR_WATCH_SUBJECTS.flatMap((s) => {
    const check = (
      state: 'active' | 'disposed',
      name: string,
      expected: unknown,
      faults: readonly Fault[]
    ) => ({
      check: `bar-watch.${s.host}.${s.bar}.${state}.${name}`,
      host: s.host,
      subject: s.id,
      state,
      expected,
      faults,
    });
    return [
      check(
        'active',
        'next-frame',
        { before: { left: 0, more: false, watched: 0 }, after: short(3) },
        ['early']
      ),
      check(
        'active',
        'resize',
        { bar: [whole, short(3), whole, short(3)], draft: DRAFT, status: 'ready' },
        // React renders after the frame, so a watch that starts at once meets no delivery there.
        s.host === 'vue' ? ['early', 'keepWatch'] : ['keepWatch']
      ),
      check('active', 'item', { grown: short(4), back: whole }, ['keepWatch']),
      check('disposed', 'overflow-off', { off: free, narrow: free, on: short(3) }, ['keepWatch']),
      check(
        'disposed',
        'unmounted',
        { live: true, watched: 0, started: 0, undelivered: 0, draft: DRAFT, status: 'ready' },
        ['keepWatch']
      ),
      check(
        'disposed',
        'before-frame',
        { mounted: true, watched: 0, started: 0, undelivered: 0, draft: DRAFT, status: 'ready' },
        ['early', 'keepFrame']
      ),
    ];
  });
}

const PROBE = join(import.meta.dir, 'probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 180_000;
const MAX_OUTPUT = 256 * 1024;

type Observed = Record<string, unknown>;
export interface ProbeRun {
  readonly observed: Observed;
  readonly controls: Readonly<Record<Fault, Observed>>;
  readonly errors: string[];
}

const isRecord = (v: unknown): v is Observed =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** Read only the fixed check keys of one probe line. */
export function readProbe(host: Host, text: string): ProbeRun {
  const none = { early: {}, keepFrame: {}, keepWatch: {} };
  const fail = (code: string): ProbeRun => ({
    observed: {},
    controls: none,
    errors: [`bar-watch: ${host} ${code}`],
  });
  let parsed: unknown;
  try {
    parsed = JSON.parse(text.trim().split('\n').pop() ?? '');
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  const { observed, controls } = parsed;
  if (parsed.host !== host || !isRecord(observed) || !isRecord(controls))
    return fail('probe output has another shape');
  const keys = new Set(
    barWatchChecks()
      .filter((k) => k.host === host)
      .map((k) => k.check)
  );
  let extra = false;
  const pick = (from: unknown): Observed => {
    const out: Observed = {};
    for (const [key, value] of Object.entries(isRecord(from) ? from : {}))
      if (keys.has(key)) out[key] = value;
      else extra = true;
    return out;
  };
  const run = {
    observed: pick(observed),
    controls: {
      early: pick(controls.early),
      keepFrame: pick(controls.keepFrame),
      keepWatch: pick(controls.keepWatch),
    },
  };
  return { ...run, errors: extra ? [`bar-watch: ${host} probe output has an unknown check`] : [] };
}

/** Run the probe of `host` in a child process. */
export function runProbe(host: Host): ProbeRun {
  const child = spawnSync(process.execPath, [PROBE, host], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
    killSignal: 'SIGKILL',
  });
  if (child.error || child.status !== 0) return readProbe(host, '{"schema":1,"error":"exit"}');
  return readProbe(host, child.stdout);
}
