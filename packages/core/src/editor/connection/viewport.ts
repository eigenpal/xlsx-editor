// A viewport requests a bounded projection of the writer, never an address
// list. A frozen pane can be very far from the scrolling pane. Keep the
// scrolling pane in that case, and withhold unproven results elsewhere.
import type { ConnectionRange } from './types.ts';
import { MAX_VIEW_CELLS } from './views.ts';
import { MAX_ROWS, MAX_COLS } from '../../store/index.ts';

type Axis = readonly { readonly index: number }[];
type Focus = { readonly row: number; readonly col: number };

// Very distant panes or two adjacent visible cells across a hidden interval
// can exceed the page budget. Give a visible active cell first access.
function activePane(panes: VisiblePanes, active: Focus | undefined): number {
  if (!active) return -1;
  return panes.findIndex(
    (p) =>
      p.rows.some((r) => r.index === active.row) && p.columns.some((c) => c.index === active.col)
  );
}

function origin(lo: number, hi: number, focus: number | undefined, size: number): number {
  return focus === undefined
    ? lo
    : Math.max(lo, Math.min(hi - size + 1, focus - Math.floor(size / 2)));
}
export type VisiblePanes = readonly { readonly rows: Axis; readonly columns: Axis }[];

function limits(entries: Axis) {
  let lo = Infinity,
    hi = -1;
  for (const entry of entries) {
    lo = Math.min(lo, entry.index);
    hi = Math.max(hi, entry.index);
  }
  return [lo, hi] as const;
}

function fit(top: number, left: number, bottom: number, right: number) {
  return (bottom - top + 1) * (right - left + 1) <= MAX_VIEW_CELLS;
}

/** Keep a small margin so a one-cell scroll normally uses the same view. */
export function viewportRange(
  panes: VisiblePanes,
  previous?: ConnectionRange,
  active?: Focus
): ConnectionRange | null {
  let top = Infinity,
    left = Infinity,
    bottom = -1,
    right = -1;
  const first = activePane(panes, active);
  for (let i = panes.length; i >= 0; i--) {
    if (i === first || (i === panes.length && first < 0)) continue;
    const pane = panes[i === panes.length ? first : i]!;
    if (!pane.rows.length || !pane.columns.length) continue;
    const [row0, row1] = limits(pane.rows);
    const [col0, col1] = limits(pane.columns);
    const t = Math.min(top, row0),
      l = Math.min(left, col0),
      b = Math.max(bottom, row1),
      r = Math.max(right, col1);
    if (fit(t, l, b, r)) {
      top = t;
      left = l;
      bottom = b;
      right = r;
    } else if (bottom < 0) {
      // A low zoom or a large hidden span can exceed the transport cap.
      const height = Math.min(
        b - t + 1,
        Math.max(Math.floor(Math.sqrt(MAX_VIEW_CELLS)), Math.floor(MAX_VIEW_CELLS / (r - l + 1)))
      );
      const width = Math.min(r - l + 1, Math.floor(MAX_VIEW_CELLS / height));
      top = origin(t, b, first < 0 ? undefined : active?.row, height);
      left = origin(l, r, first < 0 ? undefined : active?.col, width);
      bottom = top + height - 1;
      right = left + width - 1;
    }
  }
  if (bottom < 0) return null;
  if (
    previous &&
    top >= previous.top &&
    left >= previous.left &&
    bottom <= previous.bottom &&
    right <= previous.right
  )
    return previous;
  const t = Math.max(0, top - 32),
    l = Math.max(0, left - 12);
  const b = Math.min(MAX_ROWS - 1, Math.max(bottom + 32, t + 127));
  const r = Math.min(MAX_COLS - 1, Math.max(right + 12, l + 63));
  if (fit(t, l, b, r)) return { top: t, left: l, bottom: b, right: r };
  return { top, left, bottom, right };
}

/** Coalesce paints. Never call host listeners while painting. */
export class ViewportFollower {
  #wanted: { sheet: string; range: ConnectionRange } | null = null;
  #queued = false;
  constructor(private readonly request: (sheet: string, range: ConnectionRange) => boolean) {}
  paint(sheet: string, panes: VisiblePanes, active?: Focus) {
    const previous = this.#wanted?.sheet === sheet ? this.#wanted.range : undefined;
    const range = viewportRange(panes, previous, active);
    if (!range || range === previous) return;
    this.#wanted = { sheet, range };
    if (this.#queued) return;
    this.#queued = true;
    queueMicrotask(() => {
      this.#queued = false;
      const wanted = this.#wanted;
      if (wanted && !this.request(wanted.sheet, wanted.range) && this.#wanted === wanted)
        this.#wanted = null;
    });
  }
}
