// The refusal of an edit stays in the part of the window that shows. The status strip is below the
// grid, where a message moves no cell. But an on-screen keyboard, or the end of the window, can
// hide the end of the editor. A refused edit stays open, so its keyboard stays open too, and the
// user then sees no reason why Enter did nothing.
//
// So a refusal that is out of view goes up, over the grid, only as far as it must. It never covers
// the open cell editor: it goes directly above it, or directly below it when there is no room
// above. It stays inside the grid, so it covers no toolbar and no content of the host page. The
// strip keeps its height, so no cell moves. Over the grid, the refusal shows in full: the strip can
// cut it (`strip-details.ts`), and its button is out of view too. A refusal goes at the next change
// of the selection, and with a correct edit. The notices do not go up: they can stay for the whole
// session, and would cover cells for that time.
//
// A layout with the strip above the grid keeps its refusal in place. The standard does not describe
// a status message. `refusal-lift.test.ts` holds this rule.

import { visibleArea, windowScale } from './host-frame.ts';
import { hostDocumentOf, hostWindowOf } from './host-realm.ts';

/** A vertical span, in window pixels. */
interface Span {
  readonly top: number;
  readonly bottom: number;
}

/** A hidden part of less than this many window pixels is rounding. */
const ROUNDING = 0.5;

/**
 * The top of a refusal in window pixels. `box` is its place in the strip, `room` the part of the
 * grid that shows, and `editor` the open cell editor.
 */
export function refusalTop(box: Span, room: Span, editor: Span | null): number {
  if (box.bottom <= room.bottom + ROUNDING) return box.top;
  const height = box.bottom - box.top;
  const top = Math.max(room.top, room.bottom - height);
  // It only goes up.
  const from = (at: number) => Math.min(at, box.top);
  if (!editor || editor.bottom <= top || editor.top >= top + height) return from(top);
  const above = editor.top - height;
  return from(above >= room.top ? above : editor.bottom);
}

/**
 * Keep `refusal`, the refusal of a status strip, in view until the returned function runs. Call it
 * when the element is in the document. @internal
 */
export function keepRefusalInView(refusal: HTMLElement): () => void {
  const root = refusal.closest<HTMLElement>('.xlsx-editor');
  const win = hostWindowOf(refusal);
  const doc = hostDocumentOf(refusal);
  // The part of the window that an on-screen keyboard leaves.
  const seen = win.visualViewport as VisualViewport | null | undefined;
  const input = () => root?.querySelector<HTMLElement>('.xlsx-cell-editor') ?? null;
  /** How far the refusal is above its place, in its layout pixels. */
  let lift = 0;
  /** The height of the refusal in the strip, in window pixels. Over the grid, it can be higher. */
  let kept = 0;
  let frame: number | null = null;

  const place = (): void => {
    const grid = root?.querySelector<HTMLElement>('.xlsx-canvas');
    if (!grid || !refusal.isConnected) return;
    const scale = windowScale(refusal).y;
    const now = refusal.getBoundingClientRect();
    if (lift === 0) kept = now.bottom - now.top;
    const box = { top: now.top + lift * scale, bottom: now.bottom + lift * scale };
    const area = visibleArea(grid);
    const room = {
      top: Math.max(area.top, seen?.offsetTop ?? 0, grid.getBoundingClientRect().top),
      bottom: Math.min(area.bottom, seen ? seen.offsetTop + seen.height : Infinity),
    };
    const field = input();
    const open = !!field && !field.hidden && !field.hasAttribute('data-offscreen');
    const shows = box.top + kept <= room.bottom + ROUNDING;
    const top = shows
      ? box.top
      : refusalTop(box, room, open ? field.getBoundingClientRect() : null);
    const next = Math.max(0, (box.top - top) / scale);
    if (next === lift || (next > 0 && Math.abs(next - lift) < ROUNDING)) return;
    const turned = lift > 0 !== next > 0;
    lift = next;
    refusal.style.top = lift > 0 ? `${-lift}px` : '';
    refusal.toggleAttribute('data-lifted', lift > 0);
    // The full text can take more lines than the strip showed.
    if (turned && lift > 0) place();
  };
  // The grid paints in the frame after the same event, and that paint can move the cell editor. So
  // this waits for the frame after it.
  const later = (): void => {
    if (frame !== null) return;
    frame = win.requestAnimationFrame(() => {
      frame = win.requestAnimationFrame(() => {
        frame = null;
        place();
      });
    });
  };

  const sizes = typeof win.ResizeObserver === 'function' ? new win.ResizeObserver(later) : null;
  for (const el of [refusal, refusal.parentElement, root, input()]) if (el) sizes?.observe(el);
  seen?.addEventListener('resize', later);
  seen?.addEventListener('scroll', later);
  // A scroll of the grid, of the page, and of each container between them.
  doc.addEventListener('scroll', later, { capture: true, passive: true });
  place();
  later();
  return () => {
    sizes?.disconnect();
    seen?.removeEventListener('resize', later);
    seen?.removeEventListener('scroll', later);
    doc.removeEventListener('scroll', later, { capture: true });
    if (frame !== null) win.cancelAnimationFrame(frame);
    frame = null;
    refusal.style.top = '';
    refusal.removeAttribute('data-lifted');
  };
}
