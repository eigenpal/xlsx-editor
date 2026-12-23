// The room of the status strip while a mouse button is down on the grid. The press can commit an
// open edit, and results can arrive during it, so a message can come to the strip above the grid.
// Its room would move the grid under the pointer, and a drag would select other cells than the
// user points at. So the strip keeps its height until the release. A message that comes meanwhile
// shows at once, over the chrome before the strip, never over a cell (`data-held` in
// `editor.css`). Its live text does not wait either. At the release, the strip takes its room.
//
// A dialog of the host page can take the release. The browser then ends the capture of the pointer,
// but not before the pointer moves again. The window loses the focus at once, so the hold ends
// there. It ends no drag: the button can still be down after the dialog.
//
// The adapters render the strip (`StatusMessage`) and set no inline style on it. The strip of a
// layout that keeps it outside the viewport does not wait: `grid-motion.ts` then holds the row.
// The standard does not describe a pointer. `scripts/verify-demo-double-click.ts` holds this rule.

import { hostWindowOf } from './host-realm.ts';

/** The status strip of an editor whose grid has a button down on it. */
export class StripHold {
  #held: {
    readonly strip: HTMLElement;
    readonly height: string;
    readonly own: string;
    readonly offBlur: () => void;
  } | null = null;
  readonly #left: () => void;

  /** `left` runs when the window loses the focus during a hold. */
  constructor(left: () => void) {
    this.#left = left;
  }

  /** Whether a strip keeps its height. */
  get active(): boolean {
    return this.#held !== null;
  }

  /** A press on `stage`: its status strip keeps the height that it has now. */
  start(stage: HTMLElement): void {
    this.end();
    const strip = stage.closest('.xlsx-editor')?.querySelector<HTMLElement>('.xlsx-status-strip');
    if (!strip) return;
    const win = hostWindowOf(strip);
    const { height } = win.getComputedStyle(strip);
    // A strip that no stylesheet lays out has no height to keep.
    if (!height.endsWith('px')) return;
    win.addEventListener('blur', this.#left);
    const offBlur = () => win.removeEventListener('blur', this.#left);
    this.#held = { strip, height, own: strip.style.height, offBlur };
    strip.style.height = height;
    strip.setAttribute('data-held', '');
  }

  /** The release: the strip takes the room of its messages. Returns whether its height changed. */
  end(): boolean {
    const held = this.#held;
    if (!held) return false;
    this.#held = null;
    const { strip, height, own } = held;
    held.offBlur();
    strip.style.height = own;
    strip.removeAttribute('data-held');
    return strip.isConnected && hostWindowOf(strip).getComputedStyle(strip).height !== height;
  }
}
