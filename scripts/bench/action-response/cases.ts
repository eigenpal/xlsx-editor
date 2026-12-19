// The controlled response cases (change `workbook-action-performance`, task 5.5, and
// diagnostics.md, "Check visible work and the next input"). Each case names its setup, its
// measured inputs, when each input is due and the state that each input must paint. The runner
// drives every input from outside the page and never waits on the editor's own event loop to
// schedule one. The state of each input opens as a fresh view from a file variant, so the
// expected pixels never come from the edit path under test.
//
// The cell values come from `fixture.ts`. No case reads user or workbook data.

import { SUFFIX_TEXT, type ResponseVariant } from './fixture.ts';

/** One input, as the runner sends it through the browser's input pipeline. */
export type Step =
  | { readonly kind: 'key'; readonly key: NamedKey; readonly shift?: boolean }
  | { readonly kind: 'char'; readonly char: string }
  | { readonly kind: 'text'; readonly text: string }
  | { readonly kind: 'compose'; readonly text: string }
  | { readonly kind: 'zoom'; readonly direction: 1 | -1 };

/** The named keys that the cases send, with their key codes. */
export const NAMED_KEYS = {
  F2: { code: 'F2', vk: 113 },
  Home: { code: 'Home', vk: 36 },
  End: { code: 'End', vk: 35 },
  ArrowLeft: { code: 'ArrowLeft', vk: 37 },
  ArrowUp: { code: 'ArrowUp', vk: 38 },
  ArrowRight: { code: 'ArrowRight', vk: 39 },
  ArrowDown: { code: 'ArrowDown', vk: 40 },
  Enter: { code: 'Enter', vk: 13 },
} as const;
export type NamedKey = keyof typeof NAMED_KEYS;

/** The state that one input must paint. */
export type ViewSpec =
  | {
      readonly kind: 'draft';
      readonly cell: string;
      /** The committed text of the draft, with no composition. */
      readonly text: string;
      /** The caret in `text`, where a composition goes. */
      readonly caret: number;
      /** A selected range of `text`, which hides the caret. */
      readonly select?: readonly [number, number];
      /** The composition text at the caret. The caret paints after it. */
      readonly compose?: string;
      /** Other cells that earlier inputs committed. */
      readonly cells?: Readonly<Record<string, string | number>>;
      readonly zoom: number;
    }
  | {
      readonly kind: 'grid';
      readonly active: string;
      readonly cells: Readonly<Record<string, string | number>>;
      readonly zoom: number;
    };

/** When an input is due: at a fixed time from the start, or after the first correct frame of an earlier input. */
export type Schedule =
  { readonly at: number } | { readonly afterFrameOf: number; readonly delayMs: number };

export interface MeasuredInput {
  readonly step: Step;
  readonly schedule: Schedule;
  readonly expect: ViewSpec;
}

export interface ResponseCase {
  readonly id: string;
  readonly variant: ResponseVariant;
  /** The cell that the name box selects before the setup. */
  readonly goTo: string;
  /** Untimed inputs before the measured inputs. */
  readonly setup: readonly Step[];
  readonly inputs: readonly MeasuredInput[];
  /**
   * The held pair of the instrumented run, or null. The deferred callbacks of input `input` wait
   * until input `until` has started and shown its first correct frame; then the runner releases
   * them. Every held callback must still wait when input `until` starts, so the pair overlaps.
   * `phases.ts` (`heldPair`) checks that `input < until` and that `until` is a measured input.
   */
  readonly hold: { readonly input: number; readonly until: number } | null;
  /** The keys whose keydown triggers a display or delay fault. */
  readonly faultKeys: readonly string[];
}

const right = (n: number): Step[] =>
  Array.from({ length: n }, () => ({ kind: 'key', key: 'ArrowRight' }) as const);
const after = (i: number): Schedule => ({ afterFrameOf: i, delayMs: 0 });
const draft = (
  text: string,
  caret: number,
  more: Partial<Extract<ViewSpec, { kind: 'draft' }>> = {}
): ViewSpec => ({
  kind: 'draft',
  cell: 'B2',
  text,
  caret,
  zoom: 100,
  ...more,
});

/** The cases, in a fixed order. */
export const RESPONSE_CASES: readonly ResponseCase[] = [
  {
    // A typed key before a known suffix, then the next key after the first correct frame.
    id: 'input.suffix',
    variant: {},
    goTo: 'B2',
    setup: [{ kind: 'key', key: 'F2' }, { kind: 'key', key: 'Home' }, ...right(5)],
    inputs: [
      { step: { kind: 'char', char: 'X' }, schedule: { at: 0 }, expect: draft('alphaX-omega', 6) },
      { step: { kind: 'char', char: 'Y' }, schedule: after(0), expect: draft('alphaXY-omega', 7) },
    ],
    hold: null,
    faultKeys: ['X', 'Y'],
  },
  {
    // A selection that grows by two characters, then a key that replaces it.
    id: 'input.select',
    variant: {},
    goTo: 'B2',
    setup: [{ kind: 'key', key: 'F2' }, { kind: 'key', key: 'Home' }, ...right(5)],
    inputs: [
      {
        step: { kind: 'key', key: 'ArrowRight', shift: true },
        schedule: { at: 0 },
        expect: draft(SUFFIX_TEXT, 6, { select: [5, 6] }),
      },
      {
        step: { kind: 'key', key: 'ArrowRight', shift: true },
        schedule: after(0),
        expect: draft(SUFFIX_TEXT, 7, { select: [5, 7] }),
      },
      { step: { kind: 'char', char: 'Z' }, schedule: after(1), expect: draft('alphaZmega', 6) },
    ],
    hold: null,
    faultKeys: ['Z'],
  },
  {
    // A composition, a zoom step during it, its commit, and the commit of the cell.
    id: 'input.compose',
    variant: {},
    goTo: 'B2',
    setup: [{ kind: 'key', key: 'F2' }],
    inputs: [
      {
        step: { kind: 'compose', text: 'k' },
        schedule: { at: 0 },
        expect: draft(SUFFIX_TEXT, 11, { compose: 'k' }),
      },
      {
        step: { kind: 'compose', text: 'ka' },
        schedule: after(0),
        expect: draft(SUFFIX_TEXT, 11, { compose: 'ka' }),
      },
      {
        step: { kind: 'zoom', direction: 1 },
        schedule: after(1),
        expect: draft(SUFFIX_TEXT, 11, { compose: 'ka', zoom: 110 }),
      },
      {
        step: { kind: 'text', text: 'ka' },
        schedule: after(2),
        expect: draft('alpha-omegaka', 13, { zoom: 110 }),
      },
      {
        step: { kind: 'key', key: 'Enter' },
        schedule: after(3),
        expect: { kind: 'grid', active: 'B3', cells: { B2: 'alpha-omegaka' }, zoom: 110 },
      },
    ],
    hold: null,
    faultKeys: [],
  },
  {
    // A number typed into an empty formatted cell, committed: the cell paints its formatted value.
    id: 'input.commit',
    variant: {},
    goTo: 'C3',
    setup: [],
    inputs: [
      {
        step: { kind: 'char', char: '7' },
        schedule: { at: 0 },
        expect: draft('7', 1, { cell: 'C3' }),
      },
      {
        step: { kind: 'text', text: '123.5' },
        schedule: after(0),
        expect: draft('7123.5', 6, { cell: 'C3' }),
      },
      {
        step: { kind: 'key', key: 'Enter' },
        schedule: after(1),
        expect: { kind: 'grid', active: 'C4', cells: { C3: 7123.5 }, zoom: 100 },
      },
    ],
    hold: null,
    faultKeys: [],
  },
  {
    // A commit, then a selection change at the same revision while the commit's deferred work waits.
    id: 'edit.overlap',
    variant: {},
    goTo: 'D2',
    setup: [
      { kind: 'char', char: 'v' },
      { kind: 'char', char: '1' },
    ],
    inputs: [
      {
        step: { kind: 'key', key: 'Enter' },
        schedule: { at: 0 },
        expect: { kind: 'grid', active: 'D3', cells: { D2: 'v1' }, zoom: 100 },
      },
      {
        step: { kind: 'key', key: 'ArrowDown' },
        schedule: after(0),
        expect: { kind: 'grid', active: 'D4', cells: { D2: 'v1' }, zoom: 100 },
      },
    ],
    hold: { input: 0, until: 1 },
    faultKeys: [],
  },
  {
    // A commit, then a newer edit that supersedes the commit's deferred work, then its own commit.
    // The first commit's deferred work waits until the second commit has started and painted, so
    // it cannot settle during the draft.
    id: 'edit.supersede',
    variant: {},
    goTo: 'D2',
    setup: [
      { kind: 'char', char: 'v' },
      { kind: 'char', char: '1' },
    ],
    inputs: [
      {
        step: { kind: 'key', key: 'Enter' },
        schedule: { at: 0 },
        expect: { kind: 'grid', active: 'D3', cells: { D2: 'v1' }, zoom: 100 },
      },
      {
        step: { kind: 'char', char: 'w' },
        schedule: after(0),
        expect: draft('w', 1, { cell: 'D3', cells: { D2: 'v1' } }),
      },
      {
        // The newer edit commits: its revision must stay painted after the held work of the
        // first commit runs.
        step: { kind: 'key', key: 'Enter' },
        schedule: after(1),
        expect: { kind: 'grid', active: 'D4', cells: { D2: 'v1', D3: 'w' }, zoom: 100 },
      },
    ],
    hold: { input: 0, until: 2 },
    faultKeys: [],
  },
];

/** The case IDs, for flag checks. */
export const CASE_IDS: readonly string[] = RESPONSE_CASES.map((c) => c.id);
