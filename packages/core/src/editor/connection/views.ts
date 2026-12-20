// Assemble the ordered pages of one view into one published result (server design section 2, step
// 6), and hold pages for a slow reader within the transport's credit (section 6).
//
// - Pages of different results never combine: a page belongs to one generation, revision, run and
//   view, and its sequence starts at 0 and counts up by one.
// - A late page (an older view, revision or run) is dropped. A page whose cursor repeats or goes
//   back is a duplicate: it is dropped, never acknowledged, and starts nothing, so a host that
//   repeats a cursor cannot make the client loop. A cursor that skips forward is a gap.
// - The cells, pages and bytes of one view are bounded, whatever the pages state.
// - A reader that pauses holds at most `MAX_OUTSTANDING_PAGES` unacknowledged pages and
//   `MAX_HELD_BYTES`. One more page breaks the credit that the client gave: a flow violation.
//   The host restarts a view for a newer run with a full credit, so held pages of an older run
//   are obsolete: they leave the hold unacknowledged, and a late page is never held.

import type { ConnectionCell, ConnectionRange, PageMessage, PublishedView } from './types.ts';
import { MAX_PAGE_BYTES } from './validate.ts';

/** The most cells of one assembled view: a viewport, never a sheet. */
export const MAX_VIEW_CELLS = 65_536;
/** The most pages of one view. */
export const MAX_VIEW_PAGES = 64;
/** The most bytes of one view: the server caps in-flight bytes across sessions at 16 MiB. */
export const MAX_VIEW_BYTES = 16 * 1024 * 1024;
/** The pages that the host may send before an acknowledgement: four per session. */
export const MAX_OUTSTANDING_PAGES = 4;
/** The most bytes held for a slow reader: four pages of 256 KiB. */
export const MAX_HELD_BYTES = MAX_OUTSTANDING_PAGES * MAX_PAGE_BYTES;

/** The view that the controller asked for. */
export interface ViewRequest {
  readonly viewId: number;
  readonly sheet: string;
  readonly range: ConnectionRange;
  /** The revision that the request named: a page of an older revision is late. */
  readonly revision: number;
}

export type PageOutcome =
  | { readonly kind: 'partial' }
  | { readonly kind: 'published'; readonly view: PublishedView }
  /** A page of another view, an older revision or an older run. Dropped. */
  | { readonly kind: 'late' }
  /** A cursor that repeats or goes back within the same result. Dropped, starts nothing. */
  | { readonly kind: 'duplicate' }
  /** A cursor that skips forward, or a new result in the middle of one. */
  | { readonly kind: 'gap' }
  /** A cell outside the requested range. */
  | { readonly kind: 'bad' }
  | { readonly kind: 'too-large' };

const inside = (r: ConnectionRange, c: ConnectionCell) =>
  c.row >= r.top && c.row <= r.bottom && c.col >= r.left && c.col <= r.right;

/** The pages of the active view, for one result at a time. */
export class ViewAssembler {
  #request: ViewRequest | null = null;
  #result: { revision: number; runId: number } | null = null;
  /** The result that this view published last: its pages are repeats from now on. */
  #done: { revision: number; runId: number } | null = null;
  #next = 0;
  #bytes = 0;
  #cells: ConnectionCell[] = [];

  /** Start a new view: the pages of every earlier view are late from now on. */
  start(request: ViewRequest): void {
    this.#request = request;
    this.#done = null;
    this.#reset();
  }

  /** Forget the active view, such as after a dispose or a change of generation. */
  clear(): void {
    this.#request = null;
    this.#done = null;
    this.#reset();
  }

  get request(): ViewRequest | null {
    return this.#request;
  }

  /**
   * Take one page. `latestRun` is the newest run that the controller knows for the page's
   * revision: a page of an older run is late.
   */
  accept(page: PageMessage, latestRun: number): PageOutcome {
    const req = this.#request;
    if (!req || page.viewId !== req.viewId || page.revision < req.revision) return { kind: 'late' };
    if (page.runId < latestRun) return { kind: 'late' };
    const done = this.#done;
    if (done && page.revision === done.revision && page.runId === done.runId)
      return { kind: 'duplicate' };
    if (done && (page.revision < done.revision || page.runId < done.runId)) return { kind: 'late' };
    const result = this.#result;
    if (result && (page.revision < result.revision || page.runId < result.runId))
      return { kind: 'late' };
    const same = result && result.revision === page.revision && result.runId === page.runId;
    if (same && page.sequence < this.#next) return { kind: 'duplicate' };
    if (!same) {
      // A newer result can start only at its first page; it replaces the partial pages.
      if (page.sequence !== 0) return this.#gap();
      this.#reset();
      this.#result = { revision: page.revision, runId: page.runId };
    } else if (page.sequence !== this.#next) return this.#gap();
    if (
      this.#next >= MAX_VIEW_PAGES ||
      this.#cells.length + page.cells.length > MAX_VIEW_CELLS ||
      this.#bytes + page.bytes > MAX_VIEW_BYTES
    ) {
      this.#reset();
      return { kind: 'too-large' };
    }
    for (const c of page.cells) {
      if (!inside(req.range, c)) {
        this.#reset();
        return { kind: 'bad' };
      }
    }
    this.#cells.push(...page.cells);
    this.#bytes += page.bytes;
    this.#next += 1;
    if (!page.last) return { kind: 'partial' };
    const view: PublishedView = Object.freeze({
      viewId: req.viewId,
      sheet: req.sheet,
      range: req.range,
      revision: page.revision,
      runId: page.runId,
      cells: Object.freeze(this.#cells),
    });
    this.#done = { revision: page.revision, runId: page.runId };
    this.#reset();
    return { kind: 'published', view };
  }

  #gap(): PageOutcome {
    this.#reset();
    return { kind: 'gap' };
  }

  #reset(): void {
    this.#result = null;
    this.#next = 0;
    this.#bytes = 0;
    this.#cells = [];
  }
}

/** Pages that a paused reader holds, unacknowledged, within the credit of the transport. */
export class PageHold {
  #pages: PageMessage[] = [];
  #bytes = 0;

  get size(): number {
    return this.#pages.length;
  }

  /** Hold one page, or return false when it breaks the credit: the caller restarts the view. */
  hold(page: PageMessage): boolean {
    if (this.#pages.length >= MAX_OUTSTANDING_PAGES || this.#bytes + page.bytes > MAX_HELD_BYTES)
      return false;
    this.#pages.push(page);
    this.#bytes += page.bytes;
    return true;
  }

  /** Drop the held pages of runs older than `runId`: the host gave their credit back. */
  dropBefore(runId: number): number {
    const kept = this.#pages.filter((p) => p.runId >= runId);
    const dropped = this.#pages.length - kept.length;
    if (dropped === 0) return 0;
    this.#pages = kept;
    this.#bytes = kept.reduce((sum, p) => sum + p.bytes, 0);
    return dropped;
  }

  /** Every held page, oldest first, and an empty hold. */
  take(): PageMessage[] {
    const pages = this.#pages;
    this.#pages = [];
    this.#bytes = 0;
    return pages;
  }
}
