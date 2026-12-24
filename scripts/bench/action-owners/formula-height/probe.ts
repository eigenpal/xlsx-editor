// The formula height probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each check of the host (`cases.ts`) it mounts the real adapter over
// the generated workbook, sends the events of the check to the control or to the field, and reads
// what the user meets. Then each fault of the check runs it again.
//
// It prints one JSON line of observations: rows, offsets, counts, states, cell references and the
// typed digit of the generated edit. It prints no path. Any failure prints `probe-failed` only.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { Mounted } from '../formula-draft/mount.ts';
import type { Fault, HeightCheck } from './cases.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

// The engine and the adapters load after the DOM is there.
const { FROM, ROOM, SELECTED, SMALL_ROOM, TO, TYPED, hostChecks } = await import('./cases.ts');
const { cellOf, settle } = await import('../formula-draft/bodies.ts');
const { createMeter } = await import('../formula-draft/meter.ts');
const { installPage } = await import('../formula-draft/page.ts');
const { mount } = await import('../formula-draft/mount.ts');
type Page = ReturnType<typeof installPage>;

/** The type of the event that `deaf` stops: the one that the check is about. */
const eventOf = ({ body, arg }: HeightCheck): string =>
  body === 'drag' ? arg : body === 'click' ? 'click' : 'keydown';

function createRig(m: Mounted, page: Page) {
  const e = m.editor()!;
  const find = <T extends HTMLElement>(css: string) => m.container.querySelector<T>(css)!;
  const field = () => find<HTMLTextAreaElement>('textarea.xlsx-cell-content');
  const control = () => find('.xlsx-formula-height');
  const rows = () => Number(control().getAttribute('aria-valuenow'));
  const sizing = () => find('.xlsx-formula-bar').hasAttribute('data-sizing');
  // A document without layout: the grid gives its room to the rows, except while a drag holds it.
  let room = ROOM;
  Object.defineProperty(find('.xlsx-surface'), 'clientHeight', {
    configurable: true,
    get: () => room - (sizing() ? 0 : (rows() - 1) * 20),
  });
  const work = createMeter(e);
  let text = '';
  const rig = {
    m,
    page,
    field,
    control,
    rows,
    shrink: () => void (room = SMALL_ROOM),
    focus(): string {
      const at = document.activeElement;
      return at === field()
        ? 'field'
        : at === control()
          ? 'control'
          : at === find('.xlsx-scroller')
            ? 'grid'
            : 'other';
    },
    /** Select a cell and give the field the keyboard. The gesture of the check starts after it. */
    async begin(ref: string, typed = '') {
      if (!e.select(cellOf(ref))) throw new Error('no cell');
      await settle();
      field().focus();
      if (typed && !field().readOnly) page.insert(field(), typed);
      await settle();
      rig.start();
    },
    start() {
      text = field().value;
      work.start();
    },
    stored: async () => {
      await rig.begin('D1');
      field().setSelectionRange(...SELECTED);
    },
    seen() {
      const at = field();
      return {
        rows: rows(),
        sizing: sizing(),
        focus: rig.focus(),
        caret: [at.selectionStart, at.selectionEnd],
        same: at.value === text,
        editing: e.snapshot().editing,
        writes: work.read().writes,
      };
    },
    cost: () => work.read().indexBuilds + work.read().windows,
    key(chord: string, target: HTMLElement) {
      const parts = chord.split('+');
      const init = {
        key: parts.pop()!,
        ctrlKey: parts.includes('Control'),
        shiftKey: parts.includes('Shift'),
        bubbles: true,
        cancelable: true,
        composed: true,
      };
      return work.around(() => page.send(target, new KeyboardEvent('keydown', init)));
    },
    pointer(type: string, clientY: number, target: HTMLElement = control()) {
      const init = { pointerId: 1, isPrimary: true, pointerType: 'mouse', clientY };
      work.around(() =>
        page.send(
          target,
          new PointerEvent(type, { ...init, bubbles: true, cancelable: true, composed: true })
        )
      );
    },
    drag() {
      rig.pointer('pointerdown', FROM);
      rig.pointer('pointermove', TO);
    },
    /** What a key that ends the edit or leaves the field gives. */
    async leave(chord: string) {
      rig.key('Control+ArrowDown', field());
      const { taken } = rig.key(chord, field());
      await settle();
      const { selectionRef, editing } = e.snapshot();
      const [tall, focus] = [rows(), rig.focus()];
      const { writes } = work.read();
      if (!e.select(cellOf('E3'))) throw new Error('no cell');
      await settle();
      const { value } = field();
      return { taken, rows: tall, cell: selectionRef, value, editing, focus, writes };
    },
  };
  return rig;
}
type Rig = ReturnType<typeof createRig>;

const BODIES: Readonly<Record<string, (r: Rig, arg: string) => Promise<unknown>>> = {
  async drag(r, arg) {
    await r.stored();
    r.drag();
    if (arg !== 'pointerdown' && arg !== 'pointermove') r.pointer(arg, TO);
    if (arg === 'pointerup') r.pointer('pointermove', TO + 40);
    return { ...r.seen(), cost: r.cost() };
  },
  async click(r) {
    await r.stored();
    const mark = r.control().firstElementChild as HTMLElement;
    const click = () => {
      r.pointer('pointerdown', FROM, mark);
      r.pointer('pointerup', FROM);
      // The capture of the press makes the control the target of the click.
      const init = { bubbles: true, cancelable: true, composed: true, detail: 1 };
      r.page.send(r.control(), new MouseEvent('click', init));
      return r.seen();
    };
    return { first: click(), second: click() };
  },
  async field(r, arg) {
    await r.stored();
    if (arg === 'ArrowUp') r.key('Control+ArrowDown', r.field());
    const before = r.rows();
    const { taken } = r.key(`Control+${arg}`, r.field());
    return { taken, before, ...r.seen() };
  },
  async 'drag-escape'(r, arg) {
    if (arg === 'back') await r.begin('E3', TYPED);
    else await r.stored();
    r.drag();
    const sent = r.key('Escape', r.field());
    return arg === 'back' ? r.seen() : sent;
  },
  async 'control-escape'(r, arg) {
    if (arg === 'open') await r.begin('E3', TYPED);
    else await r.stored();
    r.control().focus();
    const sent = r.key('Escape', r.control());
    return arg === 'take' ? sent : r.seen();
  },
  async 'control-keys'(r, arg) {
    await r.stored();
    r.control().focus();
    const press = (chord: string) => {
      r.key(chord, r.control());
      return r.rows();
    };
    if (arg === 'take') return r.key('ArrowDown', r.control());
    if (arg === 'limit') {
      const rows = [press('End'), press('Home')];
      r.shrink();
      rows.push(press('End'));
      return { rows, most: r.control().getAttribute('aria-valuemax') };
    }
    const keys = ['ArrowDown', 'ArrowDown', 'ArrowUp', 'End', 'Home', 'Enter', ' '];
    return { rows: [...keys, 'Shift+ArrowDown'].map(press), ...restOf(r) };
  },
  async life(r, arg) {
    await r.stored();
    if (arg === 'gone') {
      r.drag();
      const during = r.page.live();
      r.m.show(false);
      await settle();
      const grid = r.m.container.querySelector<HTMLElement>('.xlsx-surface')!;
      const live = r.page.live();
      return { during, live, ...r.key('Escape', grid) };
    }
    r.key('Control+ArrowDown', r.field());
    const [before, live] = [r.rows(), r.page.live()];
    r.m.show(false);
    await settle();
    r.m.show(true);
    await settle();
    return { before, live, after: r.rows(), next: r.page.live() };
  },
  async commit(r, chord) {
    await r.begin('E3', TYPED);
    return r.leave(chord);
  },
  async leave(r, arg) {
    await r.begin('E3', arg === 'open' ? TYPED : '');
    return r.leave('Escape');
  },
};
/** What the field shows after the keys of the control, without the rows. */
function restOf(r: Rig) {
  const { rows: _, ...rest } = r.seen();
  return rest;
}

/** Run one check in a fresh editor. A failed setup observes nothing. */
async function runCheck(check: HeightCheck, fault: Fault | null): Promise<unknown> {
  const page = installPage(fault === 'keep' ? 'keep' : null, {
    type: 'keydown',
    from: 'formula-height.ts',
  });
  const stop = (event: Event) => event.stopImmediatePropagation();
  let mounted: Mounted | null = null;
  try {
    const mode = check.state === 'read-only' && fault !== 'swap' ? 'view' : 'edit';
    const m = await mount(check.runtime as 'react' | 'vue', mode);
    mounted = m;
    const ready = () =>
      m.editor()?.snapshot().status === 'ready' &&
      m.container.querySelector('.xlsx-formula-height') !== null &&
      m.container.querySelector('.xlsx-row-heads [data-row="6"]') !== null;
    for (let i = 0; i < 4000 && !ready(); i += 1) await Bun.sleep(5);
    if (!ready()) return undefined;
    await settle();
    if (fault === 'deaf') window.addEventListener(eventOf(check), stop, true);
    return await BODIES[check.body]!(createRig(m, page), check.arg);
  } catch (error) {
    if (process.env.FORMULA_HEIGHT_PROBE_DEBUG) console.error(check.check, fault, error);
    return undefined;
  } finally {
    window.removeEventListener(eventOf(check), stop, true);
    mounted?.unmount();
    await settle();
    page.restore();
    document.body.replaceChildren();
  }
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const observed: Record<string, unknown> = {};
  const faults: Record<string, Record<string, unknown>> = {};
  for (const check of hostChecks(host)) {
    observed[check.check] = await runCheck(check, null);
    const own: Record<string, unknown> = {};
    for (const fault of check.faults) own[fault] = await runCheck(check, fault);
    faults[check.check] = own;
  }
  return { schema: 1, host, observed, faults };
}

if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await main(process.argv[2]));
  } catch (error) {
    if (process.env.FORMULA_HEIGHT_PROBE_DEBUG) console.error(error);
    line = JSON.stringify({ schema: 1, error: 'probe-failed' });
  }
  // The process ends here: an adapter may still hold scheduled work for the global DOM.
  await new Promise((done) => process.stdout.write(line + '\n', () => done(null)));
  process.exit(0);
}
