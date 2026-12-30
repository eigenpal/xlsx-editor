// The fixed checks of the caret line of the formula bar's content field, with their expected
// observations, and the bounded child process that runs `probe.ts` for one adapter host. The
// child output is untrusted data: only its fixed check keys are read, and any other shape is an
// error with a constant code. The child runs with no shell, a time limit, and an output limit.
//
// The workbook is one worksheet with one row (ECMA-376 Part 1, 18.3.1.73, `CT_Row`) of two stored
// texts (18.3.1.4, `CT_Cell`, with the text in `x:t`, 18.4.12), built by the repository's fixture builder: the same
// bytes on every run. The standard gives no rule for the field of an editor. The expected places
// follow from the texts and the fixed sizes below, never from a run.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { FIELD_CARET_SUBJECTS, type Host, type Part } from './subjects.ts';

export const HOSTS: readonly Host[] = ['react', 'vue'];

/**
 * The harness faults of a probe run:
 * - `deaf`: the event of the check never reaches the bar.
 * - `hostFocus`: a shadow root names no focused element, as the document names only the host.
 * - `ltr`: a text that runs from right to left has the direction of the other texts.
 * - `keep`: the document keeps each `selectionchange` listener.
 * - `swap`: a check of an ignored input sends the input that acts.
 */
export const FAULTS = ['deaf', 'hostFocus', 'ltr', 'keep', 'swap'] as const;
export type Fault = (typeof FAULTS)[number];

/** The fixed sizes of the field, in CSS pixels: its line, its width, its side padding, a letter. */
export const LINE = 20;
export const WIDTH = 120;
export const PAD = 4;
export const LETTER = 10;
/** A scroll between two lines, and one that hides the first letters. */
export const BETWEEN = 7;
export const ASIDE = 35;

/** Line 1 holds offsets 0 to 2, and line 2 holds offsets 3 to 27. */
export const TWO_LINES = 'ab\n' + 'c'.repeat(24);
/** One line of 24 letters that runs from right to left. */
export const RIGHT_TO_LEFT = '\u05d0'.repeat(24);
export const TWO_LINES_CELL = { row: 0, col: 0 };
export const RIGHT_TO_LEFT_CELL = { row: 0, col: 1 };

/** The generated workbook of every run. */
export function caretBook(): Uint8Array {
  const cells = [c('A1', TWO_LINES), c('B1', RIGHT_TO_LEFT)];
  return buildXlsx({ sheets: [{ name: 'S', rows: row(1, cells) }] });
}

/** What a run depends on beside the source: a changed input changes the digest of each record. */
export const runInput = () => ({ LINE, WIDTH, PAD, LETTER, BETWEEN, ASIDE });

/** 24 letters of 10 and the padding of 8 pass the width of 120 by 128. */
const PAST = 128;

type Direction = 'none' | 'forward' | 'backward';
/** What the field shows: its keyboard, its selection, its scroll, and whether it takes typing. */
export interface Place {
  readonly keyboard: boolean;
  readonly caret: readonly [start: number, end: number, direction: Direction];
  readonly top: number;
  readonly left: number;
  readonly readOnly: boolean;
}

export interface FieldCaretCheck {
  readonly check: string;
  readonly host: Host;
  readonly subject: string;
  readonly part: Part;
  readonly state: SubjectState;
  readonly name: string;
  readonly expected: unknown;
  /** The harness faults that must change the outcome. */
  readonly faults: readonly Fault[];
}

const placeIn =
  (readOnly: boolean) =>
  (keyboard: boolean, caret: Place['caret'], top: number, left: number): Place => ({
    keyboard,
    caret,
    top,
    left,
    readOnly,
  });

type Row = readonly [name: string, expected: unknown, faults: readonly Fault[]];

/**
 * The press on the box beside the text, with the grid focused unless a line says otherwise.
 * - `line-count`: the field shows line 2. A press on the line count puts the caret at its end,
 *   and the field scrolls that end to its right edge.
 * - `shadow-extend`: in a shadow root, the field has the keyboard and its caret after `a`. With
 *   Shift, a press on the gap selects from there to the end of line 2.
 * - `right-to-left`: the end of a right-to-left line is at a negative offset.
 * - `ignored`: another button on the gap, and a press in the text, leave the field as it was.
 * - `next-key`: a press at line 1, then Alt+Enter. A line break goes to the caret of the press
 *   in an editable field only.
 */
function pressRows(readOnly: boolean): Row[] {
  const at = placeIn(readOnly);
  return [
    ['line-count', at(true, [27, 27, 'forward'], LINE, PAST), ['deaf']],
    ['shadow-extend', at(true, [1, 27, 'forward'], LINE, PAST), ['deaf', 'hostFocus']],
    ['right-to-left', at(true, [24, 24, 'forward'], 0, -PAST), ['deaf', 'ltr']],
    ['ignored', at(false, [1, 1, 'none'], LINE, ASIDE), ['swap']],
    [
      'next-key',
      readOnly
        ? { ...at(true, [2, 2, 'forward'], 0, 0), editing: false, lines: 2, length: 27 }
        : { ...at(true, [3, 3, 'none'], LINE, 0), editing: true, lines: 3, length: 28 },
      ['deaf'],
    ],
  ];
}

/**
 * The release of a press that selected text and left the field scrolled by 7 down and 35 aside.
 * - `whole-line`: the field shows the whole line 2 of the caret, from its first letter.
 * - `long-line`: the caret is at the end of line 2. The field keeps its scroll along the line.
 * - `shadow-backward`: in a shadow root, a backward selection shows the line of its start.
 * - `no-keyboard`: a release over a field without the keyboard changes nothing.
 */
function releaseRows(readOnly: boolean): Row[] {
  const at = placeIn(readOnly);
  return [
    ['whole-line', at(true, [3, 3, 'none'], LINE, 0), ['deaf']],
    ['long-line', at(true, [27, 27, 'none'], LINE, ASIDE), ['deaf']],
    ['shadow-backward', at(true, [1, 27, 'backward'], 0, 0), ['deaf', 'hostFocus']],
    ['no-keyboard', at(false, [3, 3, 'none'], BETWEEN, ASIDE), ['swap']],
  ];
}

/**
 * The document listener of the bar.
 * - `follows`: one listener shows the line of the caret, also after another workbook loads.
 * - `composing`: the bar unmounts while an input method composes. The listener goes first, while
 *   the field is still in the document. Then the composition ends, and the edit keeps its text.
 * - `silent`: after the unmount, a change of the selection calls nothing and moves nothing.
 * - `again`: in a shadow root, the bar unmounts, mounts and unmounts with its root.
 */
const CLEANUP_ROWS: Readonly<Record<'active' | 'disposed', readonly Row[]>> = {
  active: [
    [
      'follows',
      {
        first: { listening: 1, heard: 1, top: LINE },
        loaded: { listening: 1, heard: 1, top: LINE },
      },
      ['deaf'],
    ],
    [
      'composing',
      {
        before: { listening: 1, composing: true },
        ended: { listening: 0, connected: true },
        after: { composing: false, editing: true, length: 28, status: 'ready' },
      },
      ['keep'],
    ],
  ],
  disposed: [
    ['silent', { listening: 0, heard: 0, top: BETWEEN, status: 'ready' }, ['keep']],
    ['again', { shown: 1, hidden: 0, back: 1, closed: 0, heard: 0 }, ['keep']],
  ],
};

/** The key that the user types after a move of the caret. */
export const TYPED = '7';

/**
 * The `selectionchange` listener of the document, in each state of the bar: the live listeners, the
 * calls for one change of the selection, and the scroll of the field right after it. Then the user
 * types a key, and `lines` holds the length of each line of the open cell edit. A field that
 * follows its caret shows the line that this key edits.
 * - `arrow-key`: Arrow down moves the caret to line 2, and the browser leaves the scroll at line 1.
 * - `extend-up`: Shift and Arrow up select line 1 from line 2. The key replaces that line.
 * - `grid-key`: the grid has the keyboard. The field keeps its scroll, and the key replaces the
 *   text of the cell.
 * - `host-key`: a field of the host has the keyboard and takes the key. No edit opens.
 * - `new-field`: the bar goes and comes back. One listener follows the new field, not the old one.
 * - `same-edit`: as `new-field`, during an edit. The new field goes on with the edit.
 * - `open-edit`: the bar goes during an edit. The document calls nothing, and the key goes on with
 *   the edit in the cell editor.
 * - `no-edit`: the bar goes with no edit. The key replaces the text of the cell, in the grid.
 */
const LISTENER_ROWS: Readonly<
  Record<'active' | 'inactive' | 'reopened' | 'disposed', readonly Row[]>
> = {
  active: [
    ['arrow-key', { listening: 1, heard: 1, top: LINE, editing: true, lines: [2, 25] }, ['deaf']],
    ['extend-up', { listening: 1, heard: 1, top: 0, editing: true, lines: [25, 0] }, ['deaf']],
  ],
  inactive: [
    [
      'grid-key',
      { listening: 1, heard: 1, top: BETWEEN, editing: true, lines: [1, 0] },
      ['deaf', 'swap'],
    ],
    [
      'host-key',
      { listening: 1, heard: 1, top: BETWEEN, editing: false, lines: [0, 0], host: 1 },
      ['deaf', 'swap'],
    ],
  ],
  reopened: [
    [
      'new-field',
      { listening: 1, heard: 1, top: LINE, old: BETWEEN, editing: true, lines: [2, 25] },
      ['deaf', 'keep'],
    ],
    [
      'same-edit',
      { listening: 1, heard: 1, top: LINE, old: BETWEEN, editing: true, lines: [3, 25] },
      ['deaf', 'keep'],
    ],
  ],
  disposed: [
    [
      'open-edit',
      { listening: 0, heard: 0, top: BETWEEN, editing: true, lines: [2, 26] },
      ['keep'],
    ],
    ['no-edit', { listening: 0, heard: 0, top: BETWEEN, editing: true, lines: [1, 0] }, ['keep']],
  ],
};

/** The rows of `part` in `state`. */
function rowsOf(part: Part, state: SubjectState): readonly Row[] {
  if (part === 'press') return pressRows(state === 'read-only');
  if (part === 'release') return releaseRows(state === 'read-only');
  if (part === 'cleanup') return CLEANUP_ROWS[state as keyof typeof CLEANUP_ROWS];
  return LISTENER_ROWS[state as keyof typeof LISTENER_ROWS];
}

/** The checks of every subject in each of its states. */
export function fieldCaretChecks(): FieldCaretCheck[] {
  return FIELD_CARET_SUBJECTS.flatMap((s) =>
    s.states.flatMap((state) =>
      rowsOf(s.part, state).map(([name, expected, faults]) => ({
        check: `field-caret.${s.host}.${s.part}.${state}.${name}`,
        host: s.host,
        subject: s.id,
        part: s.part,
        state,
        name,
        expected,
        faults,
      }))
    )
  );
}

const PROBE = join(import.meta.dir, 'probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 180_000;
const MAX_OUTPUT = 256 * 1024;

export type Observed = Record<string, unknown>;
export interface ProbeRun {
  readonly observed: Observed;
  readonly controls: Readonly<Record<Fault, Observed>>;
  readonly errors: string[];
}

const isRecord = (v: unknown): v is Observed =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** One value for each fault. */
export const perFault = <T>(of: (fault: Fault) => T): Record<Fault, T> => ({
  deaf: of('deaf'),
  hostFocus: of('hostFocus'),
  ltr: of('ltr'),
  keep: of('keep'),
  swap: of('swap'),
});

/** Read only the fixed check keys of one probe line. */
export function readProbe(host: Host, text: string): ProbeRun {
  const fail = (code: string): ProbeRun => ({
    observed: {},
    controls: perFault(() => ({})),
    errors: [`field-caret: ${host} ${code}`],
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
  const checks = fieldCaretChecks().filter((k) => k.host === host);
  let extra = Object.keys(controls).some((k) => !(FAULTS as readonly string[]).includes(k));
  const pick = (from: unknown, known: readonly FieldCaretCheck[]): Observed => {
    const keys = new Set(known.map((k) => k.check));
    const out: Observed = {};
    for (const [key, value] of Object.entries(isRecord(from) ? from : {}))
      if (keys.has(key)) out[key] = value;
      else extra = true;
    return out;
  };
  const run = {
    observed: pick(observed, checks),
    controls: perFault((f) =>
      pick(
        controls[f],
        checks.filter((k) => k.faults.includes(f))
      )
    ),
  };
  return {
    ...run,
    errors: extra ? [`field-caret: ${host} probe output has an unknown check`] : [],
  };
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
