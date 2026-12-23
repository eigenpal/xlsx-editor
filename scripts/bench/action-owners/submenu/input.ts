// A mouse, a touch, a pen and a keyboard for the submenu probe: the events that a browser sends,
// in its order, over a DOM that has no input of its own. A move sends the `out`, `leave`, `over`
// and `enter` events with both ends named, so an adapter that derives a hover from `over` and
// `out` and one that listens to `enter` and `leave` get the same input. A press on an element
// that does not show sends nothing.

export type Kind = 'mouse' | 'touch' | 'pen';

const chain = (el: Element | null): Element[] => {
  const out: Element[] = [];
  for (let at = el; at; at = at.parentElement) out.push(at);
  return out;
};
const shows = (el: Element): boolean => el.isConnected && el.closest('[hidden]') === null;
/** Each event returns to the page before the next, as in a browser, so each one can render. */
const turn = () => new Promise<void>((done) => setTimeout(done, 0));

export function createInput(start: Element) {
  /** The element under the pointer, for the pointer events and for the mouse events. */
  const over: Record<'pointer' | 'mouse', Element | null> = { pointer: start, mouse: start };

  function send(el: Element, type: string, kind: Kind, extra: MouseEventInit = {}): boolean {
    const init = { bubbles: true, cancelable: true, composed: true, ...extra };
    return el.dispatchEvent(
      type.startsWith('pointer')
        ? new PointerEvent(type, { ...init, pointerType: kind, isPrimary: true })
        : new MouseEvent(type, init)
    );
  }

  async function shift(events: 'pointer' | 'mouse', to: Element | null, kind: Kind) {
    const from = over[events]?.isConnected ? over[events] : null;
    if (from === to) return;
    over[events] = to;
    const [left, entered] = [chain(from), chain(to)];
    const quiet = { bubbles: false, cancelable: false };
    if (from) {
      send(from, `${events}out`, kind, { relatedTarget: to });
      for (const el of left.filter((e) => !entered.includes(e)))
        send(el, `${events}leave`, kind, { ...quiet, relatedTarget: to });
    }
    if (to) {
      send(to, `${events}over`, kind, { relatedTarget: from });
      for (const el of entered.filter((e) => !left.includes(e)).reverse())
        send(el, `${events}enter`, kind, { ...quiet, relatedTarget: from });
    }
    await turn();
  }

  async function click(el: HTMLElement, kind: Kind) {
    if (send(el, 'mousedown', kind)) el.focus();
    await turn();
    send(el, 'mouseup', kind);
    send(el, 'click', kind);
    await turn();
  }

  return {
    /** Move the mouse, or a pen above the surface, to `to`. */
    async move(to: Element | null, kind: 'mouse' | 'pen' = 'mouse') {
      if (to && !shows(to)) return;
      await shift('pointer', to, kind);
      await shift('mouse', to, kind);
    },
    /** Move the mouse to `el` and press it. */
    async press(el: HTMLElement | null) {
      if (!el || !shows(el)) return;
      await this.move(el);
      send(el, 'pointerdown', 'mouse');
      send(el, 'pointerup', 'mouse');
      await click(el, 'mouse');
    },
    /** A tap: the touch enters, presses and leaves, then the mouse events of the tap follow. */
    async tap(el: HTMLElement | null) {
      if (!el || !shows(el)) return;
      over.pointer = null;
      await shift('pointer', el, 'touch');
      send(el, 'pointerdown', 'touch');
      await turn();
      send(el, 'pointerup', 'touch');
      await shift('pointer', null, 'touch');
      await shift('mouse', el, 'touch');
      await click(el, 'touch');
    },
    /** A key at the focused element. A button takes Enter and Space as a press. */
    async key(key: string): Promise<boolean> {
      const el = document.activeElement as HTMLElement;
      const kept = el.dispatchEvent(
        new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, composed: true })
      );
      if (kept && el.tagName === 'BUTTON' && (key === 'Enter' || key === ' '))
        send(el, 'click', 'mouse');
      await turn();
      return !kept;
    },
  };
}
export type Input = ReturnType<typeof createInput>;
