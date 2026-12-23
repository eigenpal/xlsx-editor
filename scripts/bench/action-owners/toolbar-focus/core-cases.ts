// The core checks of `listenForOutsidePress` (`cases.ts`): the real function over a popup in a
// simulated window of its own. No global DOM is installed, so these checks run in the runner's own
// process on every call. A check that throws observes nothing.

import { Window } from 'happy-dom';
import { listenForOutsidePress } from '../../../../packages/core/src/editor/popup-escape.ts';
import type { SubmenuRow } from '../submenu/index.ts';
import { coreChecks, type CoreFault } from './cases.ts';

const PRESS = 'pointerdown';

function rig(fault: CoreFault | null) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const { addEventListener: add, removeEventListener: remove } = doc;
  const held = new Set<unknown>();
  let closes = 0;
  doc.addEventListener = ((type: string, run: never, options: unknown) => {
    if (type !== PRESS) return add.call(doc, type, run, options as never);
    if (fault === 'deaf') return;
    held.add(run);
    add.call(doc, type, run, (fault === 'bubble' ? false : options) as never);
  }) as typeof add;
  doc.removeEventListener = ((type: string, run: never, options: unknown) => {
    if (type === PRESS && fault === 'keepListener') return;
    if (type === PRESS) held.delete(run);
    remove.call(doc, type, run, options as never);
  }) as typeof remove;

  const box = (parent: Element, marks: Readonly<Record<string, string>> = {}) => {
    const el = parent.ownerDocument.createElement('div');
    for (const [name, value] of Object.entries(marks)) el.setAttribute(name, value);
    parent.append(el);
    return el;
  };
  return {
    win,
    doc,
    box,
    live: () => held.size,
    listen: (popup: Element) => listenForOutsidePress({ popup, close: () => void (closes += 1) }),
    /** Press `el` of the window `of`, and give the closes so far. */
    press(el: Element, of = win): number {
      const event = new of.PointerEvent(PRESS, { bubbles: true, composed: true });
      el.dispatchEvent(event as unknown as Event);
      return closes;
    },
  };
}
type Rig = ReturnType<typeof rig>;

const MODAL = { 'aria-modal': 'true' };
const DIALOG = { ...MODAL, 'data-xlsx-dialog': 'numberFormat' };

const BODIES: Readonly<Record<string, (r: Rig) => unknown>> = {
  closes(r) {
    const popup = r.box(r.doc.body);
    const surface = r.box(r.doc.body);
    surface.addEventListener(PRESS, (event) => event.stopPropagation());
    r.listen(popup);
    const closes = [r.press(r.box(popup)), r.press(r.doc.body), r.press(surface)];
    return { closes, live: r.live() };
  },
  dialogs(r) {
    const holder = r.box(r.doc.body, DIALOG);
    r.listen(r.box(holder));
    const above = r.box(r.doc.body, DIALOG);
    const own = r.box(r.doc.body, MODAL);
    const closes = [r.press(r.box(above)), r.press(r.box(holder)), r.press(r.box(own))];
    return { closes, live: r.live() };
  },
  elsewhere(r) {
    const other = new Window();
    r.listen(r.box(r.doc.body));
    const page = other.document.body as unknown as Element;
    return { closes: [r.press(page, other), r.press(r.doc.body)] };
  },
  again(r) {
    const popup = r.box(r.doc.body);
    const stop = r.listen(popup);
    const live = [r.live()];
    const closes = [r.press(r.doc.body)];
    stop();
    live.push(r.live());
    r.listen(popup);
    live.push(r.live());
    closes.push(r.press(r.doc.body));
    return { closes, live };
  },
  stopped(r) {
    const stop = r.listen(r.box(r.doc.body));
    const live = [r.live()];
    const closes = [r.press(r.doc.body)];
    stop();
    live.push(r.live());
    closes.push(r.press(r.doc.body));
    return { closes, live };
  },
};

/** Run one core check, with `fault`. */
export async function observeCore(body: string, fault: CoreFault | null): Promise<unknown> {
  const r = rig(fault);
  try {
    return BODIES[body]?.(r);
  } catch {
    return undefined;
  } finally {
    await r.win.happyDOM.close();
  }
}

/** Run every core check, and again with each of its faults. */
export async function runCoreChecks(): Promise<SubmenuRow[]> {
  const out: SubmenuRow[] = [];
  for (const check of coreChecks()) {
    const faults: Record<string, unknown> = {};
    for (const fault of check.faults) faults[fault] = await observeCore(check.body, fault);
    out.push({ check, actual: await observeCore(check.body, null), faults });
  }
  return out;
}
