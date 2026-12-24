// The checks of the button "Message details" and of the full texts that it opens, in each adapter
// (`packages/core/src/editor/strip-details.ts`, and `cycleRegion` in `chrome-focus.ts`). The strip
// below the grid keeps one height, so a text that does not fit is cut, or a later message shows its
// short text. The button then opens the full texts over the grid.
//
// The cases run in the packaged editor of each adapter, in one bounded child process with a DOM of
// its own (`details-probe.ts`). They need no browser and no port. This DOM lays nothing out, so the
// message is cut because it is the second one: the workbook has more conditional formatting rules
// than the grid shows, and an edit makes the result of its formula stale. Both messages stay, so the
// button stays too. `scripts/verify-demo-status-strip.ts` checks the real layout in a browser, and
// `details.ts` checks the two document listeners alone.
//
// Each `want` states a rule of the module, for each step of its case. The fault of each case has an
// exact result of its own, which must show too, or the run gives no record. A fault changes the
// harness only, never the source.

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import {
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
  type SubjectState,
} from '../../action-inventory/index.ts';
import { childOutput } from '../format-dialog/index.ts';
import { ADAPTERS, OWNER, STATES, clickWorkbook, type ClickAdapter } from './cases.ts';

const LIFE = ['active', 'disposed'] as const;
/** The inventory site of each group of cases, with the states that the inventory lists. */
export const BUTTON_SITES = {
  click: { id: 'pointer:core/bindStripDetails:click@box>inline', states: STATES },
  mousedown: { id: 'pointer:core/bindStripDetails:mousedown@box>inline', states: STATES },
  f6: { id: 'key:core/cycleRegion:F6?bar&expr>focusCutMessage(_)', states: STATES },
  grid: { id: 'key:core/cycleRegion:F6?loop&region.matches()>editor.focus()', states: STATES },
  entry: { id: 'key:core/cycleRegion:F6?loop>entry.focus()', states: STATES },
  pending: {
    id: 'dynamic:packages/core/src/editor/chrome-focus.ts#cycleRegion:unresolved-key-binding:1',
    states: ['active'],
  },
  close: { id: 'lifecycle:core/StripDetails:close>StripDetails.close', states: LIFE },
  dispose: { id: 'lifecycle:core/StripDetails:dispose>StripDetails.dispose', states: LIFE },
  // The key handler closes the texts for every key but a few, so it has no key of its own.
  keys: {
    id: 'dynamic:packages/core/src/editor/strip-details.ts#StripDetails.#open:unresolved-key-binding:1',
    states: ['active'],
  },
} as const satisfies Record<string, { id: string; states: readonly SubjectState[] }>;
export type ButtonSite = keyof typeof BUTTON_SITES;

/**
 * - `grid`: A1 is selected, the grid has the keyboard, and the second message is cut.
 * - `view`: the same in view mode.
 * - `draft`: the same with a refused formula in the open cell editor, which has the keyboard.
 * - `start`: only an equals sign in the cell editor, before a commit.
 * - `fits`: a refused formula in a workbook with no other message, so no message is cut.
 */
export type Setup = 'grid' | 'view' | 'draft' | 'start' | 'fits';
/**
 * - `button`, `strip`, `message`: a mouse press on the button, on the strip beside its messages, and
 *   on the text of a message.
 * - `bar`, `to-button`: the content field of the formula bar, or the button, takes the keyboard.
 * - `close`, `unmount`: the page closes the workbook, or removes the editor.
 * - `change`: the messages of the first strip become full texts.
 * - Each other step is a key at the focused element.
 */
export type Step =
  | 'button'
  | 'strip'
  | 'message'
  | 'bar'
  | 'to-button'
  | 'close'
  | 'unmount'
  | 'change'
  | 'F6'
  | 'Shift+F6'
  | 'Shift'
  | 'ArrowDown'
  | 'Escape';
/**
 * - `click-lost`, `press-lost`, `key-lost`: the event of the route never reaches the editor.
 * - `cut`, `mode-kept`: the setup is `draft`, so a message is cut, or no switch to view mode comes.
 * - `listeners-kept`, `watch-kept`: the document removes no listener, or no observer disconnects.
 * - `stay`: the page does not remove the editor.
 * - `deaf`, `deaf-escape`: the document drops the key listener of the texts, or that one and the
 *   listener for Escape.
 * - `focus-kept`: the button does not take the keyboard.
 */
export type ButtonFault =
  | 'click-lost'
  | 'press-lost'
  | 'key-lost'
  | 'cut'
  | 'mode-kept'
  | 'listeners-kept'
  | 'watch-kept'
  | 'stay'
  | 'deaf'
  | 'deaf-escape'
  | 'focus-kept';

/** What the page shows after a step. `shown`, `open` and `expanded` are of the first strip. */
export interface Seen {
  readonly shown: boolean;
  readonly open: boolean;
  /** What the button tells an assistive tool. */
  readonly expanded: boolean;
  readonly focus: 'grid' | 'editor' | 'bar' | 'button' | 'page' | 'other';
  readonly cell: string | null;
  /** The text of the open cell edit. */
  readonly draft: string | null;
  /** The listeners that the document got after the setup, and still has. */
  readonly listeners: number;
}
export interface ButtonCase {
  readonly site: ButtonSite;
  readonly name: string;
  readonly state: SubjectState;
  readonly setup: Setup;
  readonly steps: readonly Step[];
  readonly want: readonly Seen[];
  readonly fault: ButtonFault;
  readonly faultWant: readonly Seen[];
}

/** The refused formula. */
export const DRAFT = '=SUM(';
const GRID: Seen = {
  shown: true,
  open: false,
  expanded: false,
  focus: 'grid',
  cell: 'A1',
  draft: null,
  listeners: 0,
};
/** Two for keys, and one each for a scroll, a press outside, and a focus that leaves. */
const OPEN = { open: true, expanded: true, listeners: 5 } as const;
const EDIT: Seen = { ...GRID, focus: 'editor', draft: DRAFT };
const CLOSED: Seen = { ...GRID, cell: null };
const GONE: Seen = { ...CLOSED, focus: 'page' };
const at = (seen: Seen, focus: Seen['focus'], more: Partial<Seen> = {}): Seen => ({
  ...seen,
  ...more,
  focus,
});
const opened = (seen: Seen, more: Partial<Seen> = {}): Seen => ({ ...seen, ...OPEN, ...more });

/** A press on the button or on the empty strip leaves the keyboard. One on a text is for the text. */
const presses = {
  steps: ['button', 'strip', 'message'],
  want: [opened(GRID), opened(GRID), at(opened(GRID), 'page')],
  fault: 'press-lost',
  faultWant: [at(opened(GRID), 'button'), at(opened(GRID), 'page'), at(opened(GRID), 'page')],
} as const;

// Keep a draft in the bar. Without an edit, F6 visits the grid, then the cut message.
const START = at(EDIT, 'bar', { draft: '=' });
// The refusal listens for a scroll until the draft closes. A second F6 reuses the listener.
const HELD = { ...START, listeners: 1 };
const REASON = at(HELD, 'button');
const BAR = at(GRID, 'bar');
const regions = (state: (typeof STATES)[number]): ButtonCase[] => {
  const setup = state === 'editable' ? 'grid' : 'view';
  return [
    {
      site: 'grid',
      name: 'from-bar',
      state,
      setup,
      steps: ['bar', 'F6'],
      want: [BAR, GRID],
      fault: 'key-lost',
      faultWant: [BAR, BAR],
    },
    {
      site: 'entry',
      name: 'from-grid',
      state,
      setup,
      steps: ['bar', 'F6', 'F6'],
      want: [BAR, GRID, at(GRID, 'button')],
      fault: 'key-lost',
      faultWant: [BAR, BAR, BAR],
    },
  ];
};

export const BUTTON_CASES: readonly ButtonCase[] = [
  ...STATES.flatMap(regions),
  {
    site: 'pending',
    name: 'formula-start',
    state: 'active',
    setup: 'start',
    steps: ['bar', 'F6', 'bar', 'F6', 'bar', 'Escape'],
    want: [START, REASON, HELD, REASON, HELD, GRID],
    fault: 'key-lost',
    faultWant: [START, START, START, START, START, START],
  },
  {
    site: 'click',
    name: 'draft',
    state: 'editable',
    setup: 'draft',
    steps: ['button', 'button'],
    want: [opened(EDIT), EDIT],
    fault: 'click-lost',
    faultWant: [EDIT, EDIT],
  },
  {
    site: 'click',
    name: 'view',
    state: 'read-only',
    setup: 'view',
    steps: ['button', 'button'],
    want: [opened(GRID), GRID],
    fault: 'click-lost',
    faultWant: [GRID, GRID],
  },
  { site: 'mousedown', name: 'grid', state: 'editable', setup: 'grid', ...presses },
  {
    site: 'mousedown',
    name: 'draft',
    state: 'editable',
    setup: 'draft',
    steps: ['button'],
    want: [opened(EDIT)],
    fault: 'press-lost',
    faultWant: [at(opened(EDIT), 'button')],
  },
  { site: 'mousedown', name: 'view', state: 'read-only', setup: 'view', ...presses },
  {
    site: 'f6',
    name: 'cut-reason',
    state: 'editable',
    setup: 'draft',
    steps: ['bar', 'Shift+F6', 'F6'],
    want: [at(EDIT, 'bar'), at(EDIT, 'bar'), at(EDIT, 'button')],
    fault: 'key-lost',
    faultWant: [at(EDIT, 'bar'), at(EDIT, 'bar'), at(EDIT, 'bar')],
  },
  {
    // The whole reason shows, so the keyboard stays with the refused text.
    site: 'f6',
    name: 'whole-reason',
    state: 'editable',
    setup: 'fits',
    steps: ['bar', 'F6'],
    want: [at(EDIT, 'bar', { shown: false }), at(EDIT, 'bar', { shown: false })],
    fault: 'cut',
    faultWant: [at(EDIT, 'bar'), at(EDIT, 'button')],
  },
  {
    // View mode has no edit to refuse. The key goes to the grid, the next region.
    site: 'f6',
    name: 'view',
    state: 'read-only',
    setup: 'view',
    steps: ['bar', 'F6'],
    want: [at(GRID, 'bar'), GRID],
    fault: 'mode-kept',
    faultWant: [at(EDIT, 'bar'), at(EDIT, 'button')],
  },
  {
    site: 'close',
    name: 'pressed-again',
    state: 'active',
    setup: 'grid',
    steps: ['button', 'button'],
    want: [opened(GRID), GRID],
    fault: 'listeners-kept',
    faultWant: [opened(GRID), { ...GRID, listeners: 5 }],
  },
  {
    site: 'close',
    name: 'unmounted',
    state: 'disposed',
    setup: 'grid',
    steps: ['button', 'unmount'],
    want: [opened(GRID), GONE],
    fault: 'stay',
    faultWant: [opened(GRID), opened(GRID)],
  },
  {
    // The strip goes with its workbook. The editor stays, and its grid keeps the keyboard.
    site: 'dispose',
    name: 'workbook-closed',
    state: 'active',
    setup: 'grid',
    steps: ['button', 'close', 'change'],
    want: [opened(GRID), CLOSED, CLOSED],
    fault: 'watch-kept',
    faultWant: [opened(GRID), CLOSED, { ...CLOSED, shown: false }],
  },
  {
    site: 'dispose',
    name: 'unmounted',
    state: 'disposed',
    setup: 'grid',
    steps: ['button', 'unmount', 'change'],
    want: [opened(GRID), GONE, GONE],
    fault: 'watch-kept',
    faultWant: [opened(GRID), GONE, { ...GONE, shown: false }],
  },
  {
    // A modifier alone does nothing to the grid. The next key can move the active cell under them.
    site: 'keys',
    name: 'grid-key',
    state: 'active',
    setup: 'grid',
    steps: ['button', 'Shift', 'ArrowDown'],
    want: [opened(GRID), opened(GRID), { ...GRID, cell: 'A2' }],
    fault: 'deaf',
    faultWant: [
      opened(GRID, { listeners: 4 }),
      opened(GRID, { listeners: 4 }),
      opened(GRID, { listeners: 4, cell: 'A2' }),
    ],
  },
  {
    // A key inside the strip can scroll the texts. It is not for the grid.
    site: 'keys',
    name: 'inside-key',
    state: 'active',
    setup: 'grid',
    steps: ['button', 'to-button', 'ArrowDown'],
    want: [opened(GRID), at(opened(GRID), 'button'), at(opened(GRID), 'button')],
    fault: 'focus-kept',
    faultWant: [opened(GRID), opened(GRID), { ...GRID, cell: 'A2' }],
  },
  {
    // One Escape closes the texts only. The next one cancels the refused edit.
    site: 'keys',
    name: 'escape',
    state: 'active',
    setup: 'draft',
    steps: ['button', 'Escape', 'Escape'],
    want: [opened(EDIT), EDIT, GRID],
    fault: 'deaf-escape',
    faultWant: [
      opened(EDIT, { listeners: 3 }),
      opened(GRID, { listeners: 3 }),
      opened(GRID, { listeners: 3 }),
    ],
  },
];

/**
 * More rules (`x:conditionalFormatting`, ECMA-376 Part 1, 18.3.1.18, `CT_ConditionalFormatting`)
 * than the grid shows for one sheet.
 */
const RULES = Array.from(
  { length: 65 },
  (_, i) =>
    `<conditionalFormatting sqref="E${i + 1}"><cfRule type="cellIs" dxfId="0" priority="${i + 1}" ` +
    'operator="equal"><formula>0</formula></cfRule></conditionalFormatting>'
).join('');

/** The generated workbook: A1 and B1 hold numbers, and C1 the stored result of their sum. */
export const detailsWorkbook = (): Uint8Array =>
  buildXlsx({
    sheets: [
      {
        name: 'Data',
        headings: true,
        rows: row(1, [c('A1', 1), c('B1', 2), c('C1', 3, { f: 'A1+B1' })]),
        afterMerges: RULES,
      },
    ],
    styles: { dxfs: ['<dxf><font><b/></font></dxf>'] },
  });

/** The output of `details-probe.ts`: for each case, in order, its result and that of its fault. */
export interface ButtonOutput {
  readonly schema: 1;
  readonly adapter: ClickAdapter;
  readonly rows: readonly (readonly [readonly Seen[], readonly Seen[]])[];
}

const PROBE = join(import.meta.dir, 'details-probe.ts');
const ROOT = join(import.meta.dir, '../../../..');

/** Runs the cases of one adapter in a child process, with a time limit and an output limit. */
export function runButton(adapter: ClickAdapter): ReturnType<typeof childOutput> {
  return childOutput(
    spawnSync(process.execPath, [PROBE, adapter], {
      cwd: ROOT,
      timeout: 120_000,
      maxBuffer: 64 * 1024,
      killSignal: 'SIGKILL',
      stdio: ['ignore', 'pipe', 'ignore'],
    })
  );
}

const digest = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex');
const outcome = (seen: readonly Seen[]) =>
  `v-${digest(
    seen.map((s) => [s.shown, s.open, s.expanded, s.focus, s.cell, s.draft, s.listeners])
  ).slice(0, 40)}`;

/**
 * The records of the sites from each adapter, bound to `head`. The output of a child is untrusted:
 * it must equal the results of the cases, and an error gives no record of that adapter.
 */
export function buttonRecords(
  head: Inventory,
  run: typeof runButton = runButton
): { records: OutcomeEvidence[]; errors: string[] } {
  const label = `${OWNER}.message-details`;
  const subjects = subjectsOf(head);
  const listed = Object.values(BUTTON_SITES).every(({ id, states }) => {
    const s = subjects.get(id);
    return s?.adapters.join() === ADAPTERS.join() && s.states.join() === states.join();
  });
  if (!listed)
    return { records: [], errors: [`${label}: the inventory does not list a site as covered`] };
  const books = [detailsWorkbook(), clickWorkbook()].map((bytes) =>
    createHash('sha256').update(bytes).digest('hex')
  );
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const adapter of ADAPTERS) {
    const { output, error } = run(adapter);
    const want: ButtonOutput = {
      schema: 1,
      adapter,
      rows: BUTTON_CASES.map((k) => [k.want, k.faultWant]),
    };
    if (error || !isDeepStrictEqual(output, want)) {
      errors.push(`${label}.${adapter}: ${error ?? 'outcome is not verified'}`);
      continue;
    }
    for (const k of BUTTON_CASES) {
      const s = subjects.get(BUTTON_SITES[k.site].id)!;
      const check = `${label}.${adapter}.${k.site}.${k.state}.${k.name}`;
      records.push({
        subject: { kind: s.kind, id: s.id },
        fingerprint: s.fingerprint,
        check,
        adapter,
        state: k.state,
        inputDigest: digest([check, k.setup, k.steps, books]),
        expected: outcome(k.want),
        actual: outcome(k.want),
      });
    }
  }
  return { records, errors };
}
