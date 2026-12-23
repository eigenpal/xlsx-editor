// The submenu probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue source|faults`. For each check of the host (`cases.ts`) it mounts the
// real adapter over the generated workbook, sends the mouse, touch, pen and key events of the
// check (`input.ts`), and reads what a user meets: which submenu shows, where the focus is, and
// what a row did to the workbook or the view.
//
// `source` runs the sources as they are. `faults` loads the same sources with the switches of
// `faults.ts`: it runs each check with every switch off, and again with each fault of the check.
//
// It prints one JSON line of observations. It prints no workbook text other than the fixed values
// of the generated workbook, and no path. Any failure prints the code `probe-failed` only.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { DRAFT, hostChecks, MOVED_TOP, ROW_TOP, ZOOM, type SubmenuCheck } from './cases.ts';
import { faultPlugin, setFault, type Fault } from './faults.ts';
import { createInput, type Input } from './input.ts';
import { mount, type Mounted } from './mount.ts';
import type { Host } from './subjects.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

const settle = async () => {
  for (let i = 0; i < 4; i++) await Bun.sleep(2);
};

/** The live `resize` listeners of the window. */
function watchResize() {
  const view = document.defaultView!;
  const { addEventListener: add, removeEventListener: remove } = view;
  const live = new Set<unknown>();
  view.addEventListener = ((type: string, run: never, options: never) => {
    if (type === 'resize') live.add(run);
    add.call(view, type, run, options);
  }) as typeof add;
  view.removeEventListener = ((type: string, run: never, options: never) => {
    if (type === 'resize') live.delete(run);
    remove.call(view, type, run, options);
  }) as typeof remove;
  return {
    count: () => live.size,
    restore() {
      Object.assign(view, { addEventListener: add, removeEventListener: remove });
    },
  };
}

function createPage(m: Mounted, e: XlsxEditorInstance, fault: Fault | null, watches: () => number) {
  const grid = document.activeElement!;
  const input: Input = createInput(grid);
  const all = <T extends HTMLElement>(css: string) => [...document.querySelectorAll<T>(css)];
  const bar = () => document.querySelector<HTMLElement>('[role="menubar"]');
  const label = (row: Element) => row.querySelector('.xlsx-menu-label')?.textContent ?? '';
  const sub = (text: string) =>
    all('.xlsx-menu-sub > [role="menuitem"]').find((row) => label(row) === text) ?? null;
  const panel = (text: string) =>
    sub(text)?.parentElement?.querySelector<HTMLElement>(':scope > [role="menu"]') ?? null;
  const slot = (id: string) => bar()?.querySelector<HTMLElement>(`[data-slot="${id}"]`) ?? null;
  const focus = (): string => {
    const at = document.activeElement as HTMLElement | null;
    if (at === grid) return 'grid';
    if (at?.classList.contains('xlsx-cell-editor')) return 'editor';
    if (at?.dataset.slot) return at.dataset.slot;
    return at?.matches('.xlsx-menu-sub > [role="menuitem"]') ? `row:${label(at)}` : 'other';
  };
  /** Whether a submenu shows, by its row and by its panel, and where the focus is. */
  const state = (text: string): string => {
    const [row, box] = [sub(text), panel(text)];
    if (!row || !box) return `absent ${focus()}`;
    const open = row.getAttribute('aria-expanded') === 'true';
    const agrees =
      open === !box.hidden && row.getAttribute('aria-controls') === (open ? box.id : null);
    return `${agrees ? (open ? 'open' : 'closed') : 'mixed'} ${focus()}`;
  };
  const act = async <T>(run: Promise<T>): Promise<T> => {
    const out = await run;
    await settle();
    return out;
  };
  const page = {
    e,
    m,
    fault,
    watches,
    sub,
    panel,
    state,
    focus,
    menu: () => bar()?.querySelector('[role="menu"]') !== null,
    bar: () => bar() !== null,
    move: (to: Element | null, kind?: 'mouse' | 'pen') => act(input.move(to, kind)),
    press: (el: HTMLElement | null) => act(input.press(el)),
    tap: (el: HTMLElement | null) => act(input.tap(el)),
    key: (key: string) => act(input.key(key)),
    openMenu: (id: string) =>
      page.press(
        bar()?.querySelector<HTMLElement>(`[data-menu="${id}"] > [role="menuitem"]`) ?? null
      ),
    /** Move the pointer from the submenu to the grid, or back to its row. */
    out: () => page.move(grid),
    over: (text: string) => page.move(sub(text)),
    /** Move the focus with ArrowDown to the row of a submenu. */
    async walkTo(text: string) {
      for (let i = 0; i < 20 && document.activeElement !== sub(text); i++)
        await page.key('ArrowDown');
    },
    pressSlot: (id: string) => page.press(slot(id)),
    slots: (text: string) =>
      [...(panel(text)?.querySelectorAll<HTMLElement>('[data-slot]') ?? [])].map(
        (row) => row.dataset.slot
      ),
    /** Whether a submenu row is disabled and names a reason that an assistive tool reads. */
    reason(text: string): boolean {
      const row = sub(text);
      const id = row?.getAttribute('aria-describedby');
      const words = id ? document.getElementById(id)?.textContent : '';
      return row?.getAttribute('aria-disabled') === 'true' && !!words && row.title.includes(words);
    },
    a1: () => e.snapshot().activeCell?.content ?? '',
    cell: () => e.snapshot().selectionRef,
    async setMode(mode: 'edit' | 'view') {
      e.setMode(mode);
      await settle();
    },
    /** Put the row of a submenu at `top`: the DOM of this process has no layout. */
    rowAt(text: string, top: number) {
      const box = { left: 100, right: 300, top, bottom: top + 30, width: 200, height: 30 };
      const row = sub(text);
      if (row) row.getBoundingClientRect = () => box as DOMRect;
    },
    async resize() {
      document.defaultView!.dispatchEvent(new Event('resize'));
      await settle();
    },
  };
  return page;
}
type Page = ReturnType<typeof createPage>;
type Body = (p: Page, arg: string) => Promise<unknown>;

/** The states of a submenu after each step. */
async function states(p: Page, text: string, steps: readonly (() => Promise<unknown>)[]) {
  const out: string[] = [];
  for (const step of steps) {
    await step();
    out.push(p.state(text));
  }
  return out;
}

const hoverThenPress = (text: string): Body => {
  return async (p) => {
    await p.openMenu('edit');
    const press = () => p.press(p.sub(text));
    const seen = await states(p, text, [() => p.over(text), press, press, press]);
    return { states: seen, ran: text === ZOOM ? await zoomIn(p) : await clear(p) };
  };
};

/** Press the first row of an open submenu, and read what it did. */
async function clear(p: Page) {
  await p.pressSlot('clear.contents');
  return { menu: p.menu(), a1: p.a1(), focus: p.focus() };
}
async function zoomIn(p: Page, run = () => p.pressSlot('view.zoomIn')) {
  const before = p.e.snapshot().zoom;
  await run();
  return { menu: p.menu(), zoomed: p.e.snapshot().zoom > before, a1: p.a1() };
}

/** Leave a submenu that holds the focus, and give the keyboard back with Escape. */
async function leaveWithFocus(p: Page, text: string) {
  const seen = await states(p, text, [() => p.key('ArrowRight'), () => p.out()]);
  await p.key('Escape');
  return { states: seen, escaped: { menu: p.menu(), focus: p.focus() } };
}

const BODIES: Readonly<Record<string, Body>> = {
  'press.after-hover': hoverThenPress('Clear'),
  'press.after-hover-view': hoverThenPress(ZOOM),
  async 'press.tap'(p) {
    await p.openMenu('edit');
    const tap = () => p.tap(p.sub('Clear'));
    return { states: await states(p, 'Clear', [tap, tap, tap]) };
  },
  async 'press.closes-on-focus'(p) {
    await p.openMenu('edit');
    await p.press(p.sub('Clear'));
    await p.walkTo('Clear');
    const press = () => p.press(p.sub('Clear'));
    return { states: await states(p, 'Clear', [() => p.key('ArrowRight'), press]) };
  },
  async 'press.refused'(p) {
    await p.openMenu('edit');
    const row = () => p.sub('Clear');
    const seen = await states(p, 'Clear', [() => p.press(row()), () => p.tap(row())]);
    return { states: seen, reason: p.reason('Clear'), a1: p.a1() };
  },
  async 'enter.opens'(p) {
    await p.openMenu('edit');
    await p.over('Clear');
    return { state: p.state('Clear'), rows: p.slots('Clear') };
  },
  async 'enter.mouse-only'(p) {
    await p.openMenu('edit');
    const pen = () => p.move(p.sub('Clear'), 'pen');
    const mouse = async () => {
      await p.out();
      await p.over('Clear');
    };
    return { states: await states(p, 'Clear', [pen, mouse]) };
  },
  async 'enter.opens-view'(p) {
    await p.openMenu('edit');
    return { states: await states(p, ZOOM, [() => p.over(ZOOM)]), ran: await zoomIn(p) };
  },
  async 'enter.refused'(p) {
    await p.openMenu('edit');
    const seen = await states(p, 'Clear', [() => p.over('Clear')]);
    return { states: seen, reason: p.reason('Clear'), a1: p.a1() };
  },
  async 'leave.focus-to-grid'(p, text) {
    await p.openMenu('edit');
    await p.over(text);
    await p.walkTo(text);
    const seen = await leaveWithFocus(p, text);
    await p.key('ArrowDown');
    return { ...seen, cell: p.cell() };
  },
  async 'leave.focus-to-draft'(p) {
    if (!p.e.beginEdit(DRAFT).ok) return undefined;
    await settle();
    await p.openMenu('edit');
    const first = await states(p, 'Clear', [() => p.over('Clear')]);
    await p.walkTo('Clear');
    const { states: rest, escaped } = await leaveWithFocus(p, 'Clear');
    return { states: [...first, ...rest], escaped, draft: p.e.snapshot().editText ?? null };
  },
  async 'leave.mouse-only'(p) {
    await p.openMenu('edit');
    const pen = async () => {
      await p.move(p.sub('Clear'), 'pen');
      await p.move(document.body, 'pen');
    };
    const mouse = async () => {
      await p.over('Clear');
      await p.out();
    };
    return { states: await states(p, 'Clear', [() => p.tap(p.sub('Clear')), pen, mouse]) };
  },
  async 'key.opens'(p, key) {
    await p.openMenu('edit');
    let taken = false;
    const press = async () => (taken = await p.key(key));
    const steps = [() => p.walkTo('Clear'), press, () => p.key('ArrowDown')];
    return { states: await states(p, 'Clear', steps), taken };
  },
  async 'key.then-press'(p, key) {
    await p.openMenu('edit');
    await p.over('Clear');
    await p.walkTo('Clear');
    const press = () => p.press(p.sub('Clear'));
    const hovered = await states(p, 'Clear', [() => p.key(key), press, press]);
    // The pointer stays on the row, so no hover comes between the key and the press.
    return { hovered, alone: await states(p, 'Clear', [() => p.key(key), press]) };
  },
  async 'key.opens-view'(p, key) {
    await p.openMenu('edit');
    let taken = false;
    const press = async () => (taken = await p.key(key));
    const seen = await states(p, ZOOM, [() => p.walkTo(ZOOM), press]);
    return { states: seen, taken, ran: await zoomIn(p, async () => void (await p.key('Enter'))) };
  },
  async 'key.refused'(p, key) {
    await p.openMenu('edit');
    let taken = false;
    const press = async () => (taken = await p.key(key));
    const seen = await states(p, 'Clear', [() => p.walkTo('Clear'), press]);
    return { states: seen, reason: p.reason('Clear'), a1: p.a1(), taken };
  },
  'key.enters': (p, key) => enterByKey(p, key, 'Clear'),
  'key.enters-view': (p, key) => enterByKey(p, key, ZOOM),
  async 'placement.follows'(p) {
    await p.openMenu('edit');
    const before = p.watches();
    p.rowAt('Clear', ROW_TOP);
    await p.over('Clear');
    const top = () => p.panel('Clear')?.style.top ?? null;
    const tops = [top()];
    p.rowAt('Clear', MOVED_TOP);
    await p.resize();
    return { tops: [...tops, top()], watches: p.watches() - before };
  },
  async 'placement.one-submenu'(p) {
    await p.openMenu('format');
    const before = p.watches();
    await p.walkTo('Alignment');
    const first = await states(p, 'Alignment', [
      () => p.key('ArrowRight'),
      () => p.over('Borders'),
    ]);
    return { first, second: p.state('Borders'), watches: p.watches() - before };
  },
  async 'placement.closed'(p) {
    await p.openMenu('edit');
    const before = p.watches();
    p.rowAt('Clear', ROW_TOP);
    await p.over('Clear');
    const live = p.watches() - before;
    await p.out();
    const top = () => p.panel('Clear')?.style.top ?? null;
    const tops = [top()];
    await p.resize();
    return { live, state: p.state('Clear'), tops: [...tops, top()], watches: p.watches() - before };
  },
  async 'placement.menu-closed'(p) {
    await p.openMenu('edit');
    const before = p.watches();
    await p.tap(p.sub('Clear'));
    const live = p.watches() - before;
    await p.key('Escape');
    const closed = { live, menu: p.menu(), watches: p.watches() - before };
    await p.openMenu('edit');
    return { ...closed, again: p.state('Clear') };
  },
  async 'placement.unmounted'(p) {
    await p.openMenu('edit');
    const before = p.watches();
    await p.over('Clear');
    const live = p.watches() - before;
    await p.m.removeBar();
    const watches = p.watches() - before;
    await p.key('ArrowDown');
    return { live, bar: p.bar(), watches, status: p.e.snapshot().status, cell: p.cell() };
  },
  async 'rows.follow-mode'(p) {
    await p.openMenu('edit');
    const reads = p.m.reads();
    await p.over('Clear');
    const seen = [p.state('Clear')];
    const reasons = [p.reason('Clear')];
    const press = () => p.press(p.sub('Clear'));
    for (const mode of ['view', 'edit'] as const) {
      await p.setMode(mode);
      reasons.push(p.reason('Clear'));
      seen.push(...(await states(p, 'Clear', [press])));
    }
    return { reasons, states: seen, read: p.m.reads() > reads };
  },
  async 'rows.menu-closed'(p) {
    await p.openMenu('edit');
    if (p.fault !== 'keepOpen') await p.key('Escape');
    const reads = p.m.reads();
    await p.setMode('view');
    const during = p.m.reads() - reads;
    if (!p.menu()) await p.openMenu('edit');
    await p.over('Clear');
    return { reads: during, reason: p.reason('Clear'), state: p.state('Clear') };
  },
};

async function enterByKey(p: Page, key: string, text: string) {
  await p.openMenu('edit');
  await p.over(text);
  let taken = false;
  // The arrow that closes a submenu is the other one of the arrow that opens it.
  const back = key === 'ArrowLeft' ? 'ArrowRight' : 'ArrowLeft';
  const seen = await states(p, text, [
    () => p.walkTo(text),
    async () => (taken = await p.key(key)),
    () => p.key(back),
    async () => {
      await p.out();
      await p.over(text);
    },
  ]);
  return { states: seen, taken };
}

/** Run one check in a fresh editor. A failed setup observes nothing. */
async function runCheck(host: Host, check: SubmenuCheck, fault: Fault | null): Promise<unknown> {
  setFault(fault);
  const resize = watchResize();
  let mounted: Mounted | null = null;
  try {
    mounted = await mount(host, {
      mode: check.state === 'read-only' || /(?:view|refused)$/.test(check.body) ? 'view' : 'edit',
      dir: check.arg === 'ArrowLeft' ? 'rtl' : 'ltr',
    });
    const m = mounted;
    for (let i = 0; i < 2000 && m.editor()?.snapshot().status !== 'ready'; i++) await Bun.sleep(5);
    const e = m.editor();
    if (e?.snapshot().status !== 'ready' || !e.select({ row: 0, col: 0 })) return undefined;
    e.focus();
    await settle();
    return await BODIES[check.body]?.(createPage(m, e, fault, resize.count), check.arg ?? '');
  } finally {
    mounted?.unmount();
    resize.restore();
    setFault(null);
  }
}

async function main(host: string | undefined, run: string | undefined) {
  if ((host !== 'react' && host !== 'vue') || (run !== 'source' && run !== 'faults'))
    throw new Error('unknown run');
  const patched = run === 'faults' ? faultPlugin(host) : null;
  if (patched) Bun.plugin(patched.plugin);
  const observed: Record<string, unknown> = {};
  const faults: Record<string, Record<string, unknown>> = {};
  for (const check of hostChecks(host)) {
    observed[check.check] = await runCheck(host, check, null);
    if (!patched) continue;
    const own: Record<string, unknown> = {};
    for (const fault of check.faults) own[fault] = await runCheck(host, check, fault);
    faults[check.check] = own;
  }
  if (patched && !patched.loaded()) throw new Error('the faults did not load');
  return { schema: 1, host, run, observed, faults };
}

if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await main(process.argv[2], process.argv[3]));
  } catch (error) {
    if (process.env.SUBMENU_PROBE_DEBUG) console.error(error);
    line = JSON.stringify({ schema: 1, error: 'probe-failed' });
  }
  // The process ends here: an adapter may still hold scheduled work for the global DOM.
  await new Promise((done) => process.stdout.write(line + '\n', () => done(null)));
  process.exit(0);
}
