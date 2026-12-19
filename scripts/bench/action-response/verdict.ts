// The verdict of one painted frame against one expected view (change
// `workbook-action-performance`, diagnostics.md, "Check visible work and the next input", items
// 2 and 4). A frame is correct only when its pixels match a fresh view of the expected state: the
// whole visible draft, the caret column, the selection, the editor box and the clipping, the
// formula bar and the name box. A correct model or a frame callback never makes a frame correct.
//
// Each failure has its own code, so an injected hidden caret, clipped glyph, stale suffix and
// wrong active cell each give a distinct failure. The order of the checks decides the code:
// geometry first, then the draft left of the caret, then the suffix right of it, then the caret.
//
// A missing caret is a blink, not a failure of the state, only when nothing else differs: the
// pixels under the caret window and every region (formula bar, name box, grid) must match. A
// frame that differs elsewhere fails with that code, so a blink never hides a fault.
//
// No ECMA-376 subclause applies: the verdict reads browser pixels, not workbook content.

import {
  borderBoxes,
  fullColumns,
  caretColumns,
  CARET_DARK,
  crop,
  difference,
  inkSpan,
  luminance,
  pixel,
  type Image,
  type Rect,
  type Rgb,
} from './pixels.ts';

/** The failure codes of one frame. `ok` is the only correct code. */
export const FRAME_CODES = [
  'ok',
  'editor-missing',
  'wrong-active-cell',
  'glyph-clipped',
  'wrong-geometry',
  'wrong-draft',
  'wrong-selection',
  'stale-suffix',
  'caret-hidden',
  'caret-misplaced',
  'wrong-formula-bar',
  'wrong-name-box',
  'wrong-cell-paint',
] as const;
export type FrameCode = (typeof FRAME_CODES)[number];

/** A region that must equal its reference pixels, and the code of a difference. */
export interface Region {
  readonly code: 'wrong-formula-bar' | 'wrong-name-box' | 'wrong-cell-paint';
  readonly rect: Rect;
  readonly reference: Image;
  /** Rectangles inside `rect`, in frame coordinates, that another check judges. */
  readonly mask?: readonly Rect[];
}

/** The view of an open cell editor, measured on a fresh view of the same state. */
export interface DraftView {
  readonly kind: 'draft';
  /** Where the observer looks for the editor box: the grid stage. */
  readonly stage: Rect;
  /** The outer box of the editor, border included. */
  readonly box: Rect;
  /** The border width in whole pixels. */
  readonly borderWidth: number;
  readonly border: Rgb;
  readonly background: Rgb;
  /** The pixels inside the border of the fresh view. */
  readonly interior: Image;
  /** The frame column of the caret, or null when a selection hides it. */
  readonly caretX: number | null;
  /** The rows of the text line, for the caret search. */
  readonly lineTop: number;
  readonly lineBottom: number;
  /** The selected text, for the code of a difference. */
  readonly selection: boolean;
  readonly regions: readonly Region[];
}

/** The view of the grid with no open editor, after a commit or a move. */
export interface GridView {
  readonly kind: 'grid';
  readonly regions: readonly Region[];
}

export type ExpectedView = DraftView | GridView;

/** The verdict of one frame against one view. */
export interface FrameVerdict {
  readonly code: FrameCode;
  readonly correct: boolean;
  /**
   * True when the only difference is a missing caret: the caret blinks, so after the first
   * correct frame such a frame is still the same state. False for any frame with another
   * difference, in the draft or in a region.
   */
  readonly blinkOnly: boolean;
  /** The differing pixels that decided the code, 0 for `ok`. */
  readonly pixels: number;
}

/**
 * Differing pixels that one region may hold and still match. Two frames of one build on one
 * machine paint the same pixels; this only absorbs one antialiased pixel at an edge.
 */
export const NOISE_PIXELS = 2;

/** The share of differing interior pixels that a moved editor box may hold. */
const MOVED_SHARE = 0.02;

/** The share of the line height that a caret run must reach. */
const CARET_RUN = 0.8;

const verdict = (code: FrameCode, pixels = 0, blinkOnly = false): FrameVerdict => ({
  code,
  correct: code === 'ok',
  blinkOnly,
  pixels,
});

const interiorOf = (box: Rect, border: number): Rect => ({
  x: box.x + border,
  y: box.y + border,
  width: box.width - 2 * border,
  height: box.height - 2 * border,
});

/** The interior of `box` in `frame`, or null when it is outside the frame. */
function interiorPixels(frame: Image, box: Rect, border: number): Image | null {
  try {
    return crop(frame, interiorOf(box, border));
  } catch {
    return null;
  }
}

function regionsVerdict(frame: Image, regions: readonly Region[]): FrameVerdict | null {
  for (const region of regions) {
    let pixels: number;
    const mask = (region.mask ?? []).map((m) => ({
      ...m,
      x: m.x - region.rect.x,
      y: m.y - region.rect.y,
    }));
    try {
      pixels = difference(crop(frame, region.rect), region.reference, undefined, mask).pixels;
    } catch {
      return verdict(region.code, region.rect.width * region.rect.height);
    }
    if (pixels > NOISE_PIXELS) return verdict(region.code, pixels);
  }
  return null;
}

/**
 * The differing pixels of the caret window (the caret column and one column on each side) that a
 * missing caret does not explain. The fresh view paints its caret over these columns; a frame
 * between two blinks shows what is under it. So only the dark caret pixels of the fresh view are
 * left out, and every other pixel of the window must match.
 */
function blinkResidue(
  observed: Image,
  view: DraftView,
  caretLocal: number,
  minRun: number
): number {
  const x0 = Math.max(0, caretLocal - 1);
  const x1 = Math.min(view.interior.width, caretLocal + 2);
  if (x1 <= x0) return 0;
  const window: Rect = { x: x0, y: 0, width: x1 - x0, height: view.interior.height };
  const top = Math.max(0, view.lineTop - (view.box.y + view.borderWidth));
  const bottom = Math.min(view.interior.height, view.lineBottom - (view.box.y + view.borderWidth));
  const mask: Rect[] = [];
  if (bottom > top)
    for (const x of caretColumns(
      view.interior,
      { ...window, y: top, height: bottom - top },
      minRun
    ))
      for (let y = top; y < bottom; y += 1)
        if (luminance(pixel(view.interior, x, y)) <= CARET_DARK)
          mask.push({ x: x - x0, y, width: 1, height: 1 });
  return difference(crop(observed, window), crop(view.interior, window), undefined, mask).pixels;
}

function draftVerdict(frame: Image, view: DraftView): FrameVerdict {
  const boxes = borderBoxes(frame, view.stage, view.border);
  const atPlace = (b: Rect) => Math.abs(b.x - view.box.x) <= 1 && Math.abs(b.y - view.box.y) <= 1;
  const sameSize = (b: Rect) =>
    Math.abs(b.width - view.box.width) <= 1 && Math.abs(b.height - view.box.height) <= 1;
  // A box of the same size whose interior shows the expected draft: the editor itself. Subpixel
  // placement can move antialiasing, so a moved box allows a small share of differing pixels.
  const area = view.interior.width * view.interior.height;
  const showsDraft = (b: Rect, limit: number) => {
    const inner = interiorPixels(
      frame,
      { ...b, width: view.box.width, height: view.box.height },
      view.borderWidth
    );
    return inner !== null && difference(inner, view.interior).pixels <= limit;
  };
  const movedLimit = Math.max(NOISE_PIXELS * 4, Math.floor(area * MOVED_SHARE));
  const moved = boxes.find((b) => !atPlace(b) && sameSize(b) && showsDraft(b, movedLimit));
  const exact = boxes.find((b) => atPlace(b) && sameSize(b));
  // The grid paints its own outline around the active cell under the editor, so a box at the
  // place can be that outline while the editor shows elsewhere.
  if (moved && !(exact && showsDraft(exact, movedLimit))) return verdict('wrong-active-cell');
  const inner = interiorOf(view.box, view.borderWidth);
  const ink = inkSpan(
    view.interior,
    { x: 0, y: 0, width: inner.width, height: inner.height },
    view.background
  );
  if (!exact) {
    const at = boxes.find(atPlace);
    if (!at) return verdict('editor-missing');
    // A narrower box clips the text when the fresh view has ink past its right edge.
    const visibleRight = at.x + at.width - view.borderWidth - inner.x;
    if (at.width < view.box.width - 1 && ink !== null && ink.last >= visibleRight)
      return verdict('glyph-clipped', inner.width - visibleRight);
    return verdict('wrong-geometry');
  }
  // A border line inside the interior is the right edge of a narrower editor over the outline.
  const observedInterior = interiorPixels(frame, view.box, view.borderWidth);
  if (!observedInterior) return verdict('editor-missing');
  const lines = fullColumns(observedInterior, view.border);
  const edge = lines.find((x) => lines.includes(x + view.borderWidth - 1));
  if (edge !== undefined) {
    if (ink !== null && ink.last >= edge) return verdict('glyph-clipped', ink.last - edge + 1);
    return verdict('wrong-geometry');
  }
  const diff = difference(observedInterior, view.interior);
  if (view.caretX === null) {
    if (diff.pixels > NOISE_PIXELS)
      return verdict(view.selection ? 'wrong-selection' : 'wrong-draft', diff.pixels);
    return regionsVerdict(frame, view.regions) ?? verdict('ok');
  }
  const caretLocal = view.caretX - inner.x;
  const lineRect = (x: number, width: number): Rect => ({
    x,
    y: view.lineTop,
    width,
    height: view.lineBottom - view.lineTop,
  });
  const minRun = Math.max(4, Math.floor((view.lineBottom - view.lineTop) * CARET_RUN));
  const caretShown = caretColumns(frame, lineRect(view.caretX - 1, 3), minRun).length > 0;
  let left = 0;
  let right = 0;
  let window = 0;
  diff.columns.forEach((n, x) => {
    if (x < caretLocal - 1) left += n;
    else if (x > caretLocal + 1) right += n;
    else window += n;
  });
  if (!caretShown) {
    // A caret at another column explains a difference on both sides of the expected caret.
    const elsewhere = caretColumns(frame, lineRect(inner.x, inner.width), minRun).filter(
      (x) => Math.abs(x - view.caretX!) > 1
    );
    if (elsewhere.length > 0) {
      const explained = new Set(
        elsewhere.flatMap((x) => [x - 1, x, x + 1].map((c) => c - inner.x))
      );
      let rest = 0;
      diff.columns.forEach((n, x) => {
        if (!explained.has(x) && Math.abs(x - caretLocal) > 1) rest += n;
      });
      if (rest <= NOISE_PIXELS) return verdict('caret-misplaced', diff.pixels);
    }
  }
  if (left > NOISE_PIXELS) return verdict('wrong-draft', left);
  if (right > NOISE_PIXELS) return verdict('stale-suffix', right);
  if (!caretShown) {
    // A missing caret is a blink only when it is the only difference: the caret window differs
    // only at the caret pixels of the fresh view, and every region matches. Else the frame shows
    // another state, and a blink must not hide it.
    const residue = blinkResidue(observedInterior, view, caretLocal, minRun);
    if (residue > NOISE_PIXELS) return verdict('wrong-draft', residue);
    return regionsVerdict(frame, view.regions) ?? verdict('caret-hidden', window, true);
  }
  if (window > NOISE_PIXELS) return verdict('wrong-draft', window);
  return regionsVerdict(frame, view.regions) ?? verdict('ok');
}

/** The verdict of `frame` against `view`. */
export function judgeFrame(frame: Image, view: ExpectedView): FrameVerdict {
  if (view.kind === 'grid') return regionsVerdict(frame, view.regions) ?? verdict('ok');
  return draftVerdict(frame, view);
}

/**
 * Whether the fresh view itself shows its caret at `caretX`: a reference without its caret
 * cannot judge a frame, so the observer captures it again.
 */
export function referenceShowsCaret(frame: Image, view: DraftView): boolean {
  if (view.caretX === null) return true;
  const minRun = Math.max(4, Math.floor((view.lineBottom - view.lineTop) * CARET_RUN));
  return (
    caretColumns(
      frame,
      { x: view.caretX - 1, y: view.lineTop, width: 3, height: view.lineBottom - view.lineTop },
      minRun
    ).length > 0
  );
}
