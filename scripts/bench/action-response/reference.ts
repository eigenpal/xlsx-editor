// Fresh views of each expected state (change `workbook-action-performance`, diagnostics.md,
// "Check visible work and the next input", item 4: check final text and geometry against a fresh
// view). A fresh view opens a file variant that already holds the expected cells, at the
// expected zoom, in a new browser context. A draft then opens with F2 and takes its caret,
// selection and composition. Its pixels never come from the edit path under test.
//
// The reference is checked before use, because a fresh view that shows the wrong state would
// make a wrong frame match (diagnostics.md, item 2: the draft, caret, selection and clipping at
// the expected zoom, the formula bar, and the painted cells):
// - the zoom control shows the expected zoom;
// - the formula bar and the name box are present, the name box names the expected cell, and the
//   formula bar shows the expected content: the draft, or the content of the active cell;
// - the grid, the name box, and the formula bar when it holds text, show text ink: a blank
//   paint is never a reference;
// - for a draft, the editor box is in the frame, its interior shows the draft text, and the
//   caret shows at the column that the editor's font metrics give.
// A reference that fails its own check is captured again, at most three times, and is otherwise a
// gap.
//
// No ECMA-376 subclause applies here; the file variants cite theirs in `fixture.ts`.

import type { Step, ViewSpec } from './cases.ts';
import { baseValue, responseWorkbook } from './fixture.ts';
import {
  borderBoxes,
  crop,
  darkRows,
  decodePng,
  type Image,
  type Rect,
  type Rgb,
} from './pixels.ts';
import {
  captureFrame,
  closeSession,
  goTo,
  openSession,
  readFacts,
  readShown,
  sendAndSettle,
  type BrowserHandle,
  type DomFacts,
} from './session.ts';
import { referenceShowsCaret, type DraftView, type ExpectedView, type Region } from './verdict.ts';

/** Why a fresh view could not serve as a reference. */
export type ReferenceGap =
  'reference-editor' | 'reference-caret' | 'reference-state' | 'reference-shown';

/** A fresh view, or the reason it is missing. */
export type Reference =
  | {
      readonly ok: true;
      readonly view: ExpectedView;
      readonly frame: Image;
      readonly facts: DomFacts;
    }
  | { readonly ok: false; readonly gap: ReferenceGap };

const ATTEMPTS = 3;

/**
 * The least share of the grid's rows that hold text ink in a fresh view. The response workbook
 * has text in columns A and B of every row (`fixture.ts`), so each visible row shows ink; a
 * blank or unpainted grid shows none.
 */
export const MIN_GRID_INK_SHARE = 0.1;

/** The zoom control's text for a zoom percent, as both adapters show it. */
export const zoomText = (zoom: number): string => `${zoom}%`;

const CELL = /^([A-Z]+)([1-9][0-9]*)$/;

/**
 * The content that the formula bar shows for `ref` in the response workbook with `cells`, under
 * the `en-US` locale of the session: the text, or the number in a form that reads back. A cell
 * that `cells` does not name has its generated value (`baseValue` of `fixture.ts`). Null when the
 * bench cannot predict the content: a text that the formula bar would show with a leading
 * apostrophe.
 */
export function expectedContent(
  cells: Readonly<Record<string, string | number>>,
  ref: string
): string | null {
  const m = CELL.exec(ref);
  if (!m) return null;
  const value = Object.hasOwn(cells, ref) ? cells[ref]! : (baseValue(m[1]!, Number(m[2])) ?? '');
  if (typeof value === 'number') return String(value);
  // A text that reads back as a number, a boolean, or a formula, or that starts with an
  // apostrophe, shows with a leading apostrophe. The bench texts never do.
  if (/^(?:[-+=@'0-9.]|TRUE$|FALSE$)/i.test(value)) return null;
  return value;
}

/**
 * The text that the grid shows for `ref` in the response workbook with `cells`, under the
 * `en-US` locale of the session, or null when the bench cannot predict it. Column C has the
 * built-in number format 4, `#,##0.00` (ECMA-376 Part 1, 18.8.30, "All Languages"; `fixture.ts`
 * writes it through `x:xf/@numFmtId`, 18.8.45): two decimals and a group separator. A whole
 * number elsewhere shows in `General` as its digits. A text shows as it is.
 */
export function expectedShown(
  cells: Readonly<Record<string, string | number>>,
  ref: string
): string | null {
  const m = CELL.exec(ref);
  if (!m) return null;
  const value = Object.hasOwn(cells, ref) ? cells[ref]! : (baseValue(m[1]!, Number(m[2])) ?? '');
  if (typeof value === 'string') return value;
  if (m[1] === 'C')
    return value.toLocaleString('en-US', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
      useGrouping: true,
    });
  return Number.isInteger(value) && Math.abs(value) < 1e11 ? String(value) : null;
}

/**
 * Whether the grid shows the expected text in each cell of `cells`. It moves the active cell, so
 * it runs after every capture and after every trace read.
 */
export async function shownMatches(
  session: Parameters<typeof readShown>[0],
  cells: Readonly<Record<string, string | number>>
): Promise<boolean> {
  for (const ref of Object.keys(cells)) {
    const expected = expectedShown(cells, ref);
    if (expected === null || (await readShown(session, ref)) !== expected) return false;
  }
  return true;
}

/**
 * The rows of the grid that hold text ink outside the cell editor: the editor's text is not the
 * grid's content. Zero when the grid is not inside the frame.
 */
function gridInkRows(frame: Image, facts: DomFacts): number {
  let grid: Image;
  try {
    grid = crop(frame, facts.grid);
  } catch {
    return 0;
  }
  const e = facts.editor?.rect;
  if (e) {
    // Blank the editor box, with the margin of the region mask, in the copy of the grid.
    const x0 = Math.max(0, e.x - 2 - facts.grid.x);
    const y0 = Math.max(0, e.y - 2 - facts.grid.y);
    const x1 = Math.min(grid.width, e.x + e.width + 2 - facts.grid.x);
    const y1 = Math.min(grid.height, e.y + e.height + 2 - facts.grid.y);
    for (let y = y0; y < y1; y += 1)
      grid.data.fill(255, (y * grid.width + x0) * 4, (y * grid.width + x1) * 4);
  }
  return darkRows(grid, { x: 0, y: 0, width: grid.width, height: grid.height });
}

/** Whether the frame shows text ink in the grid, the name box and the formula bar. */
function paintShowsText(frame: Image, facts: DomFacts, formulaText: string): boolean {
  if (gridInkRows(frame, facts) < Math.ceil(facts.grid.height * MIN_GRID_INK_SHARE)) return false;
  if (!facts.nameBox || darkRows(frame, facts.nameBox) === 0) return false;
  if (formulaText !== '' && (!facts.formulaBar || darkRows(frame, facts.formulaBar) === 0))
    return false;
  return true;
}

/**
 * Whether `interior` shows text ink outside the caret window (the caret column and one column on
 * each side), or anywhere when a selection hides the caret.
 */
function interiorShowsText(frame: Image, interior: Rect, caretX: number | null): boolean {
  if (caretX === null) return darkRows(frame, interior) > 0;
  const end = interior.x + interior.width;
  const left = { ...interior, width: Math.max(0, caretX - 1 - interior.x) };
  const right = { ...interior, x: caretX + 2, width: Math.max(0, end - caretX - 2) };
  return darkRows(frame, left) > 0 || darkRows(frame, right) > 0;
}

/** Whether the DOM facts show the chrome of `spec`: zoom, name box and formula bar content. */
function chromeMatches(facts: DomFacts, zoom: number, cell: string, formulaText: string): boolean {
  return (
    facts.zoomLabel === zoomText(zoom) &&
    facts.formulaBar !== null &&
    facts.nameBox !== null &&
    facts.nameValue === cell &&
    facts.formulaValue === formulaText
  );
}

/** Parses a computed CSS color `rgb(r, g, b)` or `rgba(...)`. */
export function cssColor(text: string): Rgb {
  const m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(text);
  if (!m) throw new Error('an unexpected computed color');
  return { r: Number(m[1]), g: Number(m[2]), b: Number(m[3]) };
}

/** The visible value and caret of a draft spec. */
export function draftValue(spec: Extract<ViewSpec, { kind: 'draft' }>): {
  value: string;
  caret: number;
} {
  const compose = spec.compose ?? '';
  return {
    value: spec.text.slice(0, spec.caret) + compose + spec.text.slice(spec.caret),
    caret: spec.caret + compose.length,
  };
}

/** The file variant of a fresh view of `spec`. */
export function variantOf(spec: ViewSpec): {
  cells: Record<string, string | number>;
  zoom: number;
} {
  if (spec.kind === 'grid') return { cells: { ...spec.cells }, zoom: spec.zoom };
  // A draft of a plain number is a number cell: a text cell of digits edits with a leading
  // apostrophe, which a typed number never shows.
  const value = /^-?[0-9]+(?:\.[0-9]+)?$/.test(spec.text) ? Number(spec.text) : spec.text;
  return { cells: { ...(spec.cells ?? {}), [spec.cell]: value }, zoom: spec.zoom };
}

/** The inputs that open a draft of `spec` from a file that holds its text. */
export function draftSteps(spec: Extract<ViewSpec, { kind: 'draft' }>): Step[] {
  const steps: Step[] = [
    { kind: 'key', key: 'F2' },
    { kind: 'key', key: 'Home' },
  ];
  const [from, to] = spec.select ?? [spec.caret, spec.caret];
  for (let i = 0; i < from; i += 1) steps.push({ kind: 'key', key: 'ArrowRight' });
  for (let i = from; i < to; i += 1) steps.push({ kind: 'key', key: 'ArrowRight', shift: true });
  if (spec.compose) steps.push({ kind: 'compose', text: spec.compose });
  return steps;
}

function regionsOf(
  facts: DomFacts,
  frame: Image,
  gridCode: Region['code'],
  mask: readonly Rect[]
): Region[] {
  const out: Region[] = [
    { code: gridCode, rect: facts.grid, reference: crop(frame, facts.grid), mask },
  ];
  if (facts.formulaBar)
    out.push({
      code: 'wrong-formula-bar',
      rect: facts.formulaBar,
      reference: crop(frame, facts.formulaBar),
    });
  if (facts.nameBox)
    out.push({
      code: 'wrong-name-box',
      rect: facts.nameBox,
      reference: crop(frame, facts.nameBox),
    });
  return out;
}

/** The expected view from a captured fresh frame and its DOM facts, or the gap. */
export function viewFromFrame(spec: ViewSpec, frame: Image, facts: DomFacts): Reference {
  if (spec.kind === 'grid') {
    const content = expectedContent(spec.cells, spec.active);
    if (
      facts.editor ||
      content === null ||
      !chromeMatches(facts, spec.zoom, spec.active, content) ||
      !paintShowsText(frame, facts, content)
    )
      return { ok: false, gap: 'reference-state' };
    return {
      ok: true,
      view: { kind: 'grid', regions: regionsOf(facts, frame, 'wrong-cell-paint', []) },
      frame,
      facts,
    };
  }
  const e = facts.editor;
  const { value, caret } = draftValue(spec);
  const selection = spec.select ?? [caret, caret];
  if (
    !e ||
    e.value !== value ||
    e.selection[0] !== selection[0] ||
    e.selection[1] !== selection[1] ||
    !chromeMatches(facts, spec.zoom, spec.cell, value) ||
    !paintShowsText(frame, facts, value)
  )
    return { ok: false, gap: 'reference-state' };
  const border = cssColor(e.border);
  // The box as painted: the border box nearest the element's rectangle.
  const box = borderBoxes(frame, e.stage, border)
    .filter((b) => Math.abs(b.x - e.rect.x) <= 2 && Math.abs(b.y - e.rect.y) <= 2)
    .sort(
      (a, b) =>
        Math.hypot(a.x - e.rect.x, a.y - e.rect.y) - Math.hypot(b.x - e.rect.x, b.y - e.rect.y)
    )[0];
  if (!box) return { ok: false, gap: 'reference-editor' };
  const interior = {
    x: box.x + e.borderWidth,
    y: box.y + e.borderWidth,
    width: box.width - 2 * e.borderWidth,
    height: box.height - 2 * e.borderWidth,
  };
  // The interior shows the draft text, not only the caret: ink outside the caret window.
  if (value !== '' && !interiorShowsText(frame, interior, e.caretX))
    return { ok: false, gap: 'reference-editor' };
  const mask = [{ x: box.x - 2, y: box.y - 2, width: box.width + 4, height: box.height + 4 }];
  const view: DraftView = {
    kind: 'draft',
    stage: e.stage,
    box,
    borderWidth: e.borderWidth,
    border,
    background: cssColor(e.background),
    interior: crop(frame, interior),
    caretX: e.caretX,
    lineTop: e.lineTop,
    lineBottom: e.lineBottom,
    selection: selection[0] !== selection[1],
    regions: regionsOf(facts, frame, 'wrong-cell-paint', mask),
  };
  if (!referenceShowsCaret(frame, view)) return { ok: false, gap: 'reference-caret' };
  return { ok: true, view, frame, facts };
}

/**
 * Opens a fresh view of `spec` on the served build at `url` and captures it. The caret blinks:
 * each attempt sends the last input again, or moves the caret away and back, so the capture comes
 * right after a caret reset.
 */
export async function freshView(
  handle: BrowserHandle,
  url: string,
  spec: ViewSpec
): Promise<Reference> {
  const session = await openSession(handle, { url, workbook: responseWorkbook(variantOf(spec)) });
  try {
    const target = spec.kind === 'grid' ? spec.active : spec.cell;
    const pointer = await goTo(session, target);
    if (spec.kind === 'draft')
      for (const step of draftSteps(spec)) await sendAndSettle(session, step, pointer);
    let last: Reference = { ok: false, gap: 'reference-state' };
    for (let attempt = 0; attempt < ATTEMPTS; attempt += 1) {
      if (attempt > 0 && spec.kind === 'draft') {
        // Reset the blink with no change of state.
        if (spec.compose)
          await sendAndSettle(session, { kind: 'compose', text: spec.compose }, pointer);
        else if (!spec.select) {
          await sendAndSettle(session, { kind: 'key', key: 'ArrowLeft' }, pointer);
          await sendAndSettle(session, { kind: 'key', key: 'ArrowRight' }, pointer);
        }
      }
      const frame = decodePng(await captureFrame(session));
      const facts = await readFacts(session);
      last = viewFromFrame(spec, frame, facts);
      if (last.ok) break;
    }
    // The committed cells of a grid view show their formatted text: a reference that painted
    // the typed text of a formatted number would make the same wrong paint match. After the
    // capture, as it moves the active cell.
    if (last.ok && spec.kind === 'grid' && !(await shownMatches(session, spec.cells)))
      return { ok: false, gap: 'reference-shown' };
    return last;
  } finally {
    await closeSession(handle, session);
  }
}
