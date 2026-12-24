// The fixed checks of the cell text changes, with their expected observations, and the bounded
// child process that runs `probe.ts` for one adapter host. The child output is untrusted data:
// only its fixed check keys are read, and any other shape is an error with a constant code. The
// child runs with no shell, a time limit, and an output limit.
//
// The workbook has one worksheet `S` with three cells (ECMA-376 Part 1, 18.3.1.4, `c`,
// `CT_Cell`) of the cell type `s` (18.18.11, `ST_CellType`), whose `x:v` (18.3.1.96) is an
// index into the shared string table (18.4.9, `sst`; 18.4.8, `si`):
// - A1 stores the index 0 directly;
// - A2 holds its formula (18.3.1.40, `f`) and its cached index 1 only inside an element of an
//   ignorable namespace that `mc:ProcessContent` names (Part 3, 7.2, 7.3 and 9.2), so a reader
//   that unwraps it reads them as the cell's own;
// - A3 stores the index 7, which no item has.
// The other workbook, which replaces it in the `inactive` checks, stores the index 0 in A1 with a
// table of its own. The repository's fixture builder makes the same bytes on every run.
//
// Each subject has, in each required state, a check that proves the path (`positive`) and a
// check whose outcome differs (`control`). Each fault (`FAULT_BODIES`) runs its checks again
// with one defect of the harness, and each of those checks must observe another outcome:
// - `absent`: the shared string table lacks the item that the check reads;
// - `elsewhere`: the check reads another cell than its own;
// - `keep`: the check leaves out its unmount or its load, so the old root or store stays.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { Host, SubjectKey } from './subjects.ts';

export const ROW: Readonly<Record<string, number>> = {
  stored: 0,
  'processed-formula': 1,
  'out-of-range': 2,
  bound: 0,
  quoted: 1,
  unrecognized: 2,
};
export const TARGET = { row: 0, col: 0 } as const;
export const MOVE = { row: 1, col: 0 } as const;
export const DRAFT = '=SUM(';
export const RETRY = 'x';
export const DIRECT = { text: 'draft', refusal: 'Refused' };
export const SIZE = { width: 800, height: 400 };

/** The arguments that each check passes, separate from the result that it expects. */
export function argumentsFor(body: string) {
  const [area, state, name] = body.split('.');
  if (area === 'dispose')
    return {
      ...SIZE,
      ...(state === 'active' ? { direct: DIRECT } : {}),
      ...(name === 'closed' ? {} : { target: TARGET, draft: DRAFT }),
      ...(name === 'after' ? { retry: RETRY } : {}),
      remount: name === 'remount',
    };
  if (state === 'inactive')
    return { ...SIZE, target: TARGET, move: MOVE, reopen: name === 'replaced-reads-new' };
  return { ...(area === 'dialog' ? SIZE : {}), row: ROW[name!], col: TARGET.col };
}

export const HOSTS: readonly Host[] = ['react', 'vue'];

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
/** `body` in an element that `mc:ProcessContent` names, of a namespace that it makes ignorable. */
const processed = (body: string) =>
  `<add:w xmlns:add="urn:example:added" xmlns:mc="${MC}" mc:Ignorable="add" ` +
  `mc:ProcessContent="add:w">${body}</add:w>`;

/** The generated workbook of every check. `absent` leaves out the item that A2 names. */
export function textBook(absent = false): Uint8Array {
  return buildXlsx({
    strings: absent ? ['zero'] : ['zero', 'one'],
    sheets: [
      {
        name: 'S',
        headings: true,
        rows:
          '<row r="1"><c r="A1" t="s"><v>0</v></c></row>' +
          `<row r="2"><c r="A2" t="s">${processed('<f>A1</f><v>1</v>')}</c></row>` +
          '<row r="3"><c r="A3" t="s"><v>7</v></c></row>',
      },
    ],
  });
}

// Independently encoded formulas and distinct cached values. The displayed
// formula comes from x:f (CT_CellFormula, 18.3.1.40), including the quoted text.
export function formulaBook(): Uint8Array {
  return buildXlsx({
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 6, { f: '_xlfn.LET(_xlpm.net,B1,_xlpm.net+2)' })]) +
          row(2, [c('A2', 7, { f: 'IF(_xlfn.REGEXTEST("_xlfn.F","F"),7,0)' })]) +
          row(3, [c('A3', 9, { f: '_xlfn.FUTURE(B3)' })]),
      },
    ],
  });
}

/** The workbook that replaces `textBook` in the `inactive` checks. */
export function otherBook(absent = false): Uint8Array {
  return buildXlsx({
    strings: absent ? [] : ['other'],
    sheets: [{ name: 'S', headings: true, rows: '<row r="1"><c r="A1" t="s"><v>0</v></c></row>' }],
  });
}

export type Observation = Readonly<
  Record<string, string | number | boolean | null | Readonly<Record<string, unknown>>>
>;

/** One check of one subject in one runtime and state, and what it must observe. */
export interface TextCheck {
  /** Stable check ID: `cell-text.<runtime>.<subject>.<state>.<name>`. */
  readonly check: string;
  readonly subject: SubjectKey;
  readonly runtime: Host | 'core';
  readonly state: SubjectState;
  /** The body that runs it, the same in each host: `<area>.<state>.<name>`. */
  readonly body: string;
  readonly args: ReturnType<typeof argumentsFor>;
  readonly controls: Partial<Record<ProbeFault, Observation>>;
  readonly role: 'positive' | 'control';
  readonly expected: Observation;
}

export type ProbeFault = 'absent' | 'elsewhere' | 'keep' | 'inactive' | 'walk';
export const FAULTS: readonly ProbeFault[] = ['absent', 'elsewhere', 'keep', 'inactive', 'walk'];

/** The string `zero` of A1, as a cell reads it. */
const ZERO = { kind: 'string', text: 'zero' };
/** The value of a cell that stores no readable value. */
const EMPTY = { kind: 'empty' };

// The core checks: `cellValue` and `cellStringItem` over one cell of a newly opened workbook.
// `builds` counts the builds of the shared string item list: 1 shows that the check read the
// table of its own package (`sharedStringItems`).
const CORE: readonly Omit<TextCheck, 'args' | 'controls' | 'check' | 'runtime'>[] = [
  {
    subject: 'value',
    state: 'active',
    body: 'value.active.stored',
    role: 'positive',
    expected: { value: ZERO, formula: false, problem: null, builds: 1, visits: 3 },
  },
  {
    subject: 'value',
    state: 'active',
    body: 'value.active.processed-formula',
    role: 'positive',
    expected: {
      value: { kind: 'string', text: 'one' },
      formula: true,
      problem: null,
      builds: 1,
      visits: 3,
    },
  },
  {
    subject: 'value',
    state: 'active',
    body: 'value.active.out-of-range',
    role: 'control',
    expected: {
      value: EMPTY,
      formula: false,
      problem: 'shared-string-out-of-range',
      builds: 1,
      visits: 2,
    },
  },
  {
    subject: 'item',
    state: 'active',
    body: 'item.active.stored',
    role: 'positive',
    expected: { item: 'zero', builds: 1, visits: 3 },
  },
  {
    subject: 'item',
    state: 'active',
    body: 'item.active.processed-formula',
    role: 'positive',
    expected: { item: 'one', builds: 1, visits: 3 },
  },
  {
    subject: 'item',
    state: 'active',
    body: 'item.active.out-of-range',
    role: 'control',
    expected: { item: null, builds: 1, visits: 3 },
  },
  // The cold and warm reads must share one sheet index.
  {
    subject: 'content',
    state: 'active',
    body: 'content.active.bound',
    role: 'positive',
    expected: { text: '=LET(net,B1,net+2)', same: true, builds: 1, cells: 3 },
  },
  {
    subject: 'content',
    state: 'active',
    body: 'content.active.quoted',
    role: 'positive',
    expected: { text: '=IF(REGEXTEST("_xlfn.F","F"),7,0)', same: true, builds: 1, cells: 3 },
  },
  {
    subject: 'content',
    state: 'active',
    body: 'content.active.unrecognized',
    role: 'control',
    expected: { text: '=_xlfn.FUTURE(B3)', same: true, builds: 1, cells: 3 },
  },
];

/** The preview of a cell with no readable value: the sample number in the `General` code. */
const SAMPLE = { open: true, preview: '-1234.5678', sample: true };
/** The state of the cell editor: its inputs, the refusal texts, and the field's marks. */
const editor = (inputs: number, reasons: number, invalid: string | null, described: boolean) => ({
  inputs,
  reasons,
  invalid,
  described,
});
const NO_EDITOR = { inputs: 0, reasons: 0 };
/**
 * The refusal of the commit of `=SUM(`: a formula with an open parenthesis does not read
 * (`packages/core/src/store/store/ops.ts`, the default code of a formula problem).
 */
export const REFUSAL = 'unreadable-formula';
const REFUSED = editor(1, 1, 'true', true);

// The page checks of each host. The dialog opens through the number format list and its last
// item, with the code `General`, so its preview is the stored value of the active cell.
const PAGE: readonly Omit<TextCheck, 'args' | 'controls' | 'check' | 'runtime' | 'subject'>[] = [
  {
    state: 'active',
    body: 'dialog.active.stored',
    role: 'positive',
    expected: { open: true, preview: 'zero', sample: false },
  },
  {
    state: 'active',
    body: 'dialog.active.processed-formula',
    role: 'positive',
    expected: { open: true, preview: 'one', sample: false },
  },
  { state: 'active', body: 'dialog.active.out-of-range', role: 'control', expected: SAMPLE },
  {
    // Another workbook loads while the dialog is open: its start no longer holds, so it closes,
    // and no preview reads either store.
    state: 'inactive',
    body: 'dialog.inactive.replaced-closes',
    role: 'positive',
    expected: {
      open: false,
      preview: null,
      sample: false,
      status: 'ready',
      idle: 0,
      reopened: false,
    },
  },
  {
    // The dialog that opens after the load reads the new store only.
    state: 'inactive',
    body: 'dialog.inactive.replaced-reads-new',
    role: 'control',
    expected: {
      open: true,
      preview: 'other',
      sample: false,
      status: 'ready',
      idle: 0,
      reopened: true,
    },
  },
  {
    // The root unmounts while the edit shows its refusal: the input and its refusal text go.
    state: 'active',
    body: 'dispose.active.refused',
    role: 'positive',
    expected: { refusal: REFUSAL, before: REFUSED, removed: true, direct: true, after: NO_EDITOR },
  },
  {
    // The root unmounts with no open edit: the hidden input goes, and there was no text.
    state: 'active',
    body: 'dispose.active.closed',
    role: 'control',
    expected: {
      refusal: null,
      before: editor(1, 0, null, false),
      removed: true,
      direct: true,
      after: NO_EDITOR,
    },
  },
  {
    // After the unmount, a destroy and an edit of the old instance add nothing to the page.
    state: 'disposed',
    body: 'dispose.disposed.after',
    role: 'positive',
    expected: { begun: false, status: 'empty', after: NO_EDITOR },
  },
  {
    // A new root after the unmount has one input, and its refusal text is its only one.
    state: 'disposed',
    body: 'dispose.disposed.remount',
    role: 'control',
    expected: { refusal: REFUSAL, after: REFUSED },
  },
];

/** The bodies that each fault runs again: each must change the outcome of each of its checks. */
export const FAULT_BODIES: Readonly<Record<ProbeFault, readonly string[]>> = {
  absent: [
    'value.active.processed-formula',
    'item.active.processed-formula',
    'dialog.active.processed-formula',
    'dialog.inactive.replaced-reads-new',
  ],
  elsewhere: [
    'content.active.bound',
    'content.active.quoted',
    'value.active.stored',
    'value.active.processed-formula',
    'item.active.stored',
    'item.active.processed-formula',
    'dialog.active.stored',
    'dialog.active.processed-formula',
  ],
  walk: CORE.map((k) => k.body),
  inactive: ['dialog.inactive.replaced-closes', 'dialog.inactive.replaced-reads-new'],
  keep: [
    'dialog.inactive.replaced-closes',
    'dialog.inactive.replaced-reads-new',
    'dispose.active.refused',
    'dispose.active.closed',
    'dispose.disposed.remount',
  ],
};

// Require the specific result of each fault. An exception, missing field or unrelated
// change in the dialog cannot prove that the check noticed the intended difference.
function setup(k: Pick<TextCheck, 'body' | 'expected'>) {
  const { body, expected } = k;
  const controls: TextCheck['controls'] = {};
  if (body.startsWith('content.')) {
    controls.walk = { ...expected, builds: 2, cells: 6 };
    if (FAULT_BODIES.elsewhere.includes(body)) {
      const next = body.endsWith('.bound') ? 'quoted' : 'unrecognized';
      controls.elsewhere = CORE.find((other) => other.body === 'content.active.' + next)!.expected;
    }
    return { args: argumentsFor(body), controls };
  }
  if (FAULT_BODIES.walk.includes(body))
    controls.walk = { ...expected, visits: Number(expected.visits) + 2 };
  if (FAULT_BODIES.elsewhere.includes(body)) {
    const next = body.endsWith('.stored') ? 'processed-formula' : 'out-of-range';
    controls.elsewhere = [...CORE, ...PAGE].find(
      (other) => other.body === body.slice(0, body.lastIndexOf('.') + 1) + next
    )!.expected;
  }
  if (FAULT_BODIES.absent.includes(body)) {
    switch (body) {
      case 'value.active.processed-formula':
        controls.absent = {
          value: EMPTY,
          formula: true,
          problem: 'shared-string-out-of-range',
          builds: 1,
          visits: 1,
        };
        break;
      case 'item.active.processed-formula':
        controls.absent = { item: null, builds: 1, visits: 2 };
        break;
      default:
        controls.absent = { ...expected, ...SAMPLE };
    }
  }
  if (FAULT_BODIES.inactive.includes(body)) controls.inactive = { ...expected, idle: 1 };
  if (FAULT_BODIES.keep.includes(body)) {
    if (body.startsWith('dialog.'))
      controls.keep = { ...expected, open: true, preview: 'zero', reopened: false };
    else if (body.endsWith('.remount'))
      controls.keep = { ...expected, after: editor(2, 2, 'true', true) };
    else
      controls.keep = {
        ...expected,
        removed: false,
        after: { inputs: 1, reasons: body.endsWith('.refused') ? 1 : 0 },
      };
  }
  return { args: argumentsFor(body), controls };
}

const id = (runtime: Host | 'core', subject: SubjectKey, body: string) =>
  `cell-text.${runtime}.${subject}.${body.slice(body.indexOf('.') + 1)}`;

/** The core checks. */
export function coreChecks(): TextCheck[] {
  return CORE.map((k) => ({
    ...k,
    ...setup(k),
    runtime: 'core',
    check: id('core', k.subject, k.body),
  }));
}

/** The page checks of `host`. */
export function pageChecks(host: Host): TextCheck[] {
  return PAGE.map((k) => {
    const subject: SubjectKey = k.body.startsWith('dialog.') ? `dialog-${host}` : 'dispose';
    return { ...k, ...setup(k), subject, runtime: host, check: id(host, subject, k.body) };
  });
}

/** Every check: the core checks, then the page checks of each host. */
export function textChecks(): TextCheck[] {
  return [...coreChecks(), ...HOSTS.flatMap(pageChecks)];
}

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

const empty = (): ProbeRun['faults'] => ({
  absent: {},
  elsewhere: {},
  walk: {},
  inactive: {},
  keep: {},
});

/** Read only the fixed check keys of one probe line. */
export function readProbe(host: Host, text: string): ProbeRun {
  const fail = (code: string): ProbeRun => ({
    observed: {},
    faults: empty(),
    errors: [`cell-text: ${host} ${code}`],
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
    !FAULTS.every((f) => isRecord(faults[f]))
  )
    return fail('probe output has another shape');
  const keys = new Set(pageChecks(host).map((k) => k.check));
  const pick = (from: Record<string, unknown>) => {
    const out: Record<string, unknown> = Object.create(null);
    for (const key of Object.keys(from)) if (keys.has(key)) out[key] = from[key];
    return out;
  };
  const lists = [parsed.observed, ...FAULTS.map((f) => faults[f] as Record<string, unknown>)];
  const extra = lists.some((o) => Object.keys(o).some((k) => !keys.has(k)));
  const picked = empty();
  for (const f of FAULTS) picked[f] = pick(faults[f] as Record<string, unknown>);
  return {
    observed: pick(parsed.observed),
    faults: picked,
    errors: extra ? [`cell-text: ${host} probe output has an unknown check`] : [],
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
    return { observed: {}, faults: empty(), errors: [`cell-text: ${host} probe did not finish`] };
  return readProbe(host, child.stdout);
}
