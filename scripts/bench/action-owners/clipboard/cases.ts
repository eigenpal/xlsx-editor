// The fixed checks of the grid clipboard and press changes, with their expected observations, and
// the bounded child process that runs `probe.ts` for one adapter host. The child output is
// untrusted data: only its fixed check keys are read, and any other shape is an error with a
// constant code. The child runs with no shell, a time limit, and an output limit.
//
// The workbook has two worksheets, `S` and `T` (ECMA-376 Part 1, 18.2.19, `sheet`, `CT_Sheet`),
// each with one row (18.3.1.73, `row`, `CT_Row`) of stored numbers (18.3.1.4, `c`, `CT_Cell`;
// 18.3.1.96, `v`, `ST_Xstring`): S!A1 = 12345, S!B1 = 11 and T!A1 = 3. Both show their headings,
// so a press can find the middle of a cell. The repository's fixture builder makes the same
// bytes on every run. The clipboard of every check is a fake data transfer of the event, or a
// delayed read that the check answers: no check reads or writes a real clipboard.
//
// Each subject has, in each required state, a check that proves the path (`positive`) and a
// check whose outcome differs (`control`): a refusal, a near miss, or code of the host page that
// changes the view during the action. A control's expected outcome is the result that keeps the
// workbook right; a silent wrong write would observe another value.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { Host, SubjectKey } from './subjects.ts';

export const HOSTS: readonly Host[] = ['react', 'vue'];

/** The generated workbook of every check. */
export function clipboardBook(): Uint8Array {
  return buildXlsx({
    sheets: [
      { name: 'S', headings: true, rows: row(1, [c('A1', 12345), c('B1', 11)]) },
      { name: 'T', headings: true, rows: row(1, [c('A1', 3)]) },
    ],
  });
}

export type Observation = Readonly<Record<string, string | number | boolean | null>>;

/** One check of one subject in one runtime and state, and what it must observe. */
export interface ClipboardCheck {
  /** Stable check ID: `clipboard.<runtime>.<subject>.<state>.<name>`. */
  readonly check: string;
  readonly subject: SubjectKey;
  readonly runtime: Host | 'core';
  readonly state: SubjectState;
  /** The body that runs it, the same in each runtime: `<subject>.<name>`. */
  readonly body: string;
  readonly role: 'positive' | 'control';
  readonly expected: Observation;
}

interface Template {
  readonly subject: SubjectKey;
  readonly state: SubjectState;
  readonly name: string;
  readonly role: ClipboardCheck['role'];
  readonly expected: Observation;
}

const t = (
  subject: SubjectKey,
  state: SubjectState,
  name: string,
  role: ClipboardCheck['role'],
  expected: Observation
): Template => ({ subject, state, name, role, expected });

/**
 * The checks of the grid in each adapter host. `taken` is whether the event's default action was
 * canceled, `outline` whether the dashed outline of a waiting copy or cut shows, and `refusal`
 * the refusal code that the editor shows, or null.
 */
const PAGE_TEMPLATES: readonly Template[] = [
  // Copy. The grid writes the text and the private token, and shows the outline.
  t('copy', 'editable', 'grid-write', 'positive', {
    taken: true,
    text: '12345',
    token: true,
    outline: true,
  }),
  // The browser's copy of the selected text of the cell edit is the last write: a Paste that the
  // user pressed before it is refused, and the draft keeps its text.
  t('copy', 'editable', 'text-copy-refuses-earlier-paste', 'positive', {
    taken: false,
    refusal: 'stale-revision',
    draft: '11',
  }),
  // Near miss: a listener of the host page cancels that copy, so no write happened, and the
  // Paste replaces the selected text.
  t('copy', 'editable', 'canceled-text-copy-keeps-paste', 'control', {
    taken: true,
    refusal: null,
    draft: '9',
  }),
  // The browser's copy of the cell edit's text replaced the waiting cut of cells: its outline ends.
  t('copy', 'editable', 'text-copy-ends-cut', 'positive', { taken: false, outline: false }),
  t('copy', 'read-only', 'grid-write', 'positive', {
    taken: true,
    text: '12345',
    token: true,
    outline: true,
  }),
  // The grid without the focus does not take the copy: the page keeps it.
  t('copy', 'read-only', 'unfocused', 'control', { taken: false, text: null, outline: false }),

  // Cut. The grid writes and marks the cells; they move at the paste.
  t('cut', 'editable', 'grid-cut', 'positive', {
    taken: true,
    text: '12345',
    token: true,
    outline: true,
    a1: '12345',
  }),
  t('cut', 'editable', 'text-cut-ends-cut', 'positive', { taken: false, outline: false }),
  // Near miss: the host page cancels the cell editor's cut, so the cut of cells still waits.
  t('cut', 'editable', 'canceled-text-cut-keeps-cut', 'control', { taken: true, outline: true }),
  t('cut', 'read-only', 'refused', 'positive', {
    taken: true,
    text: null,
    refusal: 'view-mode',
    outline: false,
    a1: '12345',
  }),
  t('cut', 'read-only', 'unfocused', 'control', { taken: false, refusal: null, outline: false }),

  // Paste. Text lands at the active cell; the token of the waiting cut moves its cells.
  t('paste', 'editable', 'text', 'positive', { taken: true, refusal: null, c1: '42' }),
  t('paste', 'editable', 'moves-cut', 'positive', { taken: true, a1: '', c1: '12345' }),
  // The cut that a copy of the cell edit's text ended is never taken again by its old token:
  // the paste writes the text, and the source cell stays.
  t('paste', 'editable', 'ended-cut-stays', 'control', { taken: true, a1: '12345', c1: '12345' }),
  t('paste', 'read-only', 'refused', 'positive', { taken: true, refusal: 'view-mode', c1: '' }),
  // A field of the host page keeps its own paste.
  t('paste', 'read-only', 'host-field', 'control', { taken: false, refusal: null, c1: '' }),

  // A press on the focused grid moves the page selection into it, so the next clipboard event
  // targets the grid. Without the focus, the selection stays where it was.
  t('press', 'editable', 'claims-selection', 'positive', { inGrid: true }),
  t('press', 'editable', 'unfocused', 'control', { inGrid: false }),
  t('press', 'read-only', 'claims-selection', 'positive', { inGrid: true }),
  t('press', 'read-only', 'unfocused', 'control', { inGrid: false }),

  // A secondary press on B1 opens the adapter's context menu for B1.
  t('contextmenu', 'editable', 'opens', 'positive', {
    canceled: true,
    requests: 1,
    kind: 'cells',
    range: 'B1',
    menu: true,
  }),
  // Code of the host page that changes the selection inside the press: the editor took the press,
  // and no menu opens.
  t('contextmenu', 'editable', 'listener-moves-selection', 'control', {
    canceled: true,
    requests: 0,
    menu: false,
    cell: 'C1',
  }),
  t('contextmenu', 'read-only', 'opens', 'positive', {
    canceled: true,
    requests: 1,
    kind: 'cells',
    range: 'B1',
    menu: true,
  }),
  t('contextmenu', 'read-only', 'listener-shows-sheet', 'control', {
    canceled: true,
    requests: 0,
    menu: false,
    sheet: 1,
  }),
];

/** The checks of `attach` and `setMode`, which run on the editor alone in a DOM of their own. */
const CORE_TEMPLATES: readonly Template[] = [
  // A second attach moves the surface: the first host is empty, and the grid of the second host
  // takes a copy.
  t('attach', 'editable', 'moves-surface', 'positive', {
    firstEmpty: true,
    surface: true,
    taken: true,
    text: '12345',
  }),
  t('attach', 'editable', 'press-opens-menu', 'positive', {
    canceled: true,
    requests: 1,
    range: 'B1',
  }),
  // Code of the host page that attaches the editor elsewhere inside a press: the editor took the
  // press, but its stage no longer shows, and no menu opens.
  t('attach', 'editable', 'press-reattached', 'control', {
    canceled: true,
    requests: 0,
    surface: true,
  }),
  t('setMode', 'editable', 'to-view', 'positive', {
    changed: true,
    mode: 'view',
    readonly: 'true',
    refusal: 'view-mode',
  }),
  // The same mode again is no change: a delayed Paste of the press still lands.
  t('setMode', 'editable', 'same-mode-keeps-paste', 'positive', {
    changed: true,
    refusal: null,
    c1: '9',
  }),
  // A switch to view mode and back while a Paste waits: the Paste is refused, C1 stays empty.
  t('setMode', 'editable', 'round-trip-refuses-paste', 'control', {
    changed: true,
    refusal: 'stale-revision',
    c1: '',
  }),
];

const expand = (tm: Template, runtime: Host | 'core'): ClipboardCheck => ({
  check: `clipboard.${runtime}.${tm.subject}.${tm.state}.${tm.name}`,
  subject: tm.subject,
  runtime,
  state: tm.state,
  body: `${tm.subject}.${tm.name}`,
  role: tm.role,
  expected: tm.expected,
});

/** Every check, in a fixed order: the core checks, then each host's grid checks. */
export function clipboardChecks(): ClipboardCheck[] {
  return [
    ...CORE_TEMPLATES.map((tm) => expand(tm, 'core')),
    ...HOSTS.flatMap((h) => PAGE_TEMPLATES.map((tm) => expand(tm, h))),
  ];
}

export const pageChecks = (host: Host) => clipboardChecks().filter((k) => k.runtime === host);
export const coreChecks = () => clipboardChecks().filter((k) => k.runtime === 'core');

/**
 * The harness faults of a probe run. `drop`: the subject's own event never reaches the grid, as
 * if the listener were gone. `cancelText`: a capture listener of the host page cancels the cell
 * editor's copy and cut. Each positive check must observe another value under `drop`, and each
 * check of the cell editor's text under `cancelText`: a fault run that observes nothing detects
 * nothing.
 */
export type ProbeFault = 'drop' | 'cancelText';

/** The checks that each fault must change, by body. */
export const FAULT_BODIES: Readonly<Record<ProbeFault, readonly string[]>> = {
  drop: PAGE_TEMPLATES.filter((tm) => tm.role === 'positive').map(
    (tm) => `${tm.subject}.${tm.name}`
  ),
  cancelText: [
    'copy.text-copy-refuses-earlier-paste',
    'copy.text-copy-ends-cut',
    'cut.text-cut-ends-cut',
    'paste.ended-cut-stays',
  ],
};

const PROBE = join(import.meta.dir, 'probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 240_000;
const MAX_OUTPUT = 256 * 1024;

export interface ProbeRun {
  readonly observed: Record<string, unknown>;
  /** The observations of each fault run, by fault and check ID. */
  readonly faults: Record<ProbeFault, Record<string, unknown>>;
  readonly errors: string[];
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

const empty = (): ProbeRun['faults'] => ({ drop: {}, cancelText: {} });

/** Read only the fixed check keys of one probe line. */
export function readProbe(host: Host, text: string): ProbeRun {
  const fail = (code: string): ProbeRun => ({
    observed: {},
    faults: empty(),
    errors: [`clipboard: ${host} ${code}`],
  });
  const line = text.trim().split('\n').pop() ?? '';
  let parsed: unknown;
  try {
    parsed = JSON.parse(line);
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  const faults = parsed.faults;
  if (
    parsed.host !== host ||
    !isRecord(parsed.observed) ||
    !isRecord(faults) ||
    !isRecord(faults.drop) ||
    !isRecord(faults.cancelText)
  )
    return fail('probe output has another shape');
  const keys = new Set(pageChecks(host).map((k) => k.check));
  const pick = (from: Record<string, unknown>) => {
    const out: Record<string, unknown> = Object.create(null);
    for (const key of Object.keys(from)) if (keys.has(key)) out[key] = from[key];
    return out;
  };
  const extra = [parsed.observed, faults.drop, faults.cancelText].some((o) =>
    Object.keys(o).some((k) => !keys.has(k))
  );
  return {
    observed: pick(parsed.observed),
    faults: { drop: pick(faults.drop), cancelText: pick(faults.cancelText) },
    errors: extra ? [`clipboard: ${host} probe output has an unknown check`] : [],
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
  if (child.error || child.status !== 0)
    return { observed: {}, faults: empty(), errors: [`clipboard: ${host} probe did not finish`] };
  return readProbe(host, child.stdout);
}
