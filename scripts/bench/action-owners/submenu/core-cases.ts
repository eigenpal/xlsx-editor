// The core checks of `placeMenuPanel` (`cases.ts`): the real function over panels in a
// simulated window of its own, with boxes that the check sets. No global DOM is installed, so these
// checks run in the runner's own process on every call. A check that throws observes nothing.

import { Window } from 'happy-dom';
import { placeMenuPanel } from '../../../../packages/core/src/editor/menu-placement.ts';
import { coreChecks, MOVED_TOP, ROW_TOP, type CoreFault, type SubmenuCheck } from './cases.ts';

interface Submenu {
  readonly panel: HTMLElement;
  /** Show the panel and place it, as an adapter does. */
  show(): void;
  /** Hide the panel, and then stop its placement, as an adapter does. */
  hide(): void;
}

function rig(event: string, fault: CoreFault | null) {
  const win = new Window({ width: 800, height: 400 });
  const doc = win.document as unknown as Document;
  let top = ROW_TOP;
  let reads = 0;
  let live = 0;
  const closed: string[] = [];
  /** Count the listeners of the event that `target` holds, and add the fault. */
  const watch = (target: EventTarget) => {
    const held = new Set<unknown>();
    const { addEventListener: add, removeEventListener: remove } = target;
    target.addEventListener = (type: string, ...rest: [never, never]) => {
      if (type === event && fault === 'deaf') return;
      if (type === event && !held.has(rest[0])) {
        held.add(rest[0]);
        live += 1;
      }
      add.call(target, type, ...rest);
    };
    target.removeEventListener = (type: string, ...rest: [never, never]) => {
      if (type === event && fault === 'keepListener') return;
      if (type === event && held.delete(rest[0])) live -= 1;
      remove.call(target, type, ...rest);
    };
  };
  const menu = doc.createElement('div');
  menu.className = 'xlsx-menu-panel';
  doc.body.append(menu);
  watch(win as unknown as EventTarget);
  watch(menu);

  const submenu = (parent: HTMLElement, name: string): Submenu => {
    const wrapper = doc.createElement('div');
    const row = doc.createElement('button');
    row.setAttribute('aria-haspopup', 'menu');
    row.getBoundingClientRect = () => {
      reads += 1;
      return { left: 100, right: 300, top, bottom: top + 30, width: 200, height: 30 } as DOMRect;
    };
    const panel = doc.createElement('div');
    panel.className = 'xlsx-menu-panel';
    panel.hidden = true;
    if (parent !== menu) watch(parent);
    wrapper.append(row, panel);
    parent.append(wrapper);
    let stop = (): void => {};
    const hide = () => {
      panel.hidden = true;
      stop();
    };
    const close = () => {
      closed.push(name);
      hide();
    };
    return {
      panel,
      hide,
      show() {
        panel.hidden = false;
        stop = placeMenuPanel(panel, { submenu: true, close });
      },
    };
  };
  return {
    win,
    menu,
    submenu,
    closed,
    live: () => live,
    /** Move the row and send the event. Returns how often a row was measured. */
    move(to: number): number {
      top = to;
      reads = 0;
      const target = event === 'resize' ? win : menu;
      target.dispatchEvent(new win.Event(event) as never);
      return reads;
    },
    moveBack: () => void (top = ROW_TOP),
  };
}
type Rig = ReturnType<typeof rig>;

const BODIES: Readonly<Record<string, (r: Rig) => unknown>> = {
  follows(r) {
    const first = r.submenu(r.menu, 'first');
    first.show();
    const before = first.panel.style.top;
    r.move(MOVED_TOP);
    return { tops: [before, first.panel.style.top], live: r.live() };
  },
  replaced(r) {
    const [first, second] = [r.submenu(r.menu, 'first'), r.submenu(r.menu, 'second')];
    first.show();
    second.show();
    r.move(MOVED_TOP);
    const tops = { first: first.panel.style.top, second: second.panel.style.top };
    return { closed: r.closed, ...tops, live: r.live() };
  },
  hidden(r) {
    const first = r.submenu(r.menu, 'first');
    first.show();
    first.panel.hidden = true;
    const hidden = { reads: r.move(MOVED_TOP), top: first.panel.style.top };
    first.panel.hidden = false;
    r.move(MOVED_TOP);
    return { hidden, shown: first.panel.style.top };
  },
  again(r) {
    const first = r.submenu(r.menu, 'first');
    first.show();
    first.hide();
    r.move(MOVED_TOP);
    const closed = first.panel.style.top;
    r.moveBack();
    first.show();
    const before = first.panel.style.top;
    r.move(MOVED_TOP);
    return { closed, tops: [before, first.panel.style.top], live: r.live() };
  },
  stopped(r) {
    const first = r.submenu(r.menu, 'first');
    first.show();
    const live = [r.live()];
    first.hide();
    live.push(r.live());
    // Shown again with no placement: a listener that stayed would measure and place it.
    first.panel.hidden = false;
    return { live, reads: r.move(MOVED_TOP), top: first.panel.style.top };
  },
  nested(r) {
    const first = r.submenu(r.menu, 'first');
    const nested = r.submenu(first.panel, 'nested');
    const second = r.submenu(r.menu, 'second');
    first.show();
    nested.show();
    second.show();
    second.hide();
    for (const s of [first, nested]) s.panel.hidden = false;
    return { closed: r.closed, live: r.live(), reads: r.move(MOVED_TOP) };
  },
};

/** Run one core check, with `fault`. */
export async function observeCore(
  check: SubmenuCheck<CoreFault>,
  fault: CoreFault | null
): Promise<unknown> {
  const r = rig(check.subject, fault);
  try {
    return BODIES[check.body]?.(r);
  } catch {
    return undefined;
  } finally {
    await r.win.happyDOM.close();
  }
}

export interface CoreRun {
  readonly check: SubmenuCheck<CoreFault>;
  readonly actual: unknown;
  readonly faults: Readonly<Record<string, unknown>>;
}

/** Run every core check, and again with each of its faults. */
export async function runCoreChecks(): Promise<CoreRun[]> {
  const out: CoreRun[] = [];
  for (const check of coreChecks()) {
    const faults: Record<string, unknown> = {};
    for (const fault of check.faults) faults[fault] = await observeCore(check, fault);
    out.push({ check, actual: await observeCore(check, null), faults });
  }
  return out;
}
