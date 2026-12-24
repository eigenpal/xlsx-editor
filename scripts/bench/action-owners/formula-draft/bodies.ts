// The bodies of the adapter checks (`cases.ts`). Each one acts as a user does on the real formula
// bar and the real grid of a mounted adapter: it types only in a field that takes text, and it
// applies the default action of a press that no listener took. It returns what the user meets,
// and the work of the gesture.

import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import { cellPoint } from '../clipboard/rig.ts';
import type { DraftCheck, Fault } from './cases.ts';
import { createMeter } from './meter.ts';
import type { Mounted } from './mount.ts';
import { LETTER, LINE, type Page } from './page.ts';
import { REPEAT_BODIES } from './repeat-bodies.ts';

/** Two frames, and the tasks between them: an adapter renders, and the grid paints. */
export async function settle(): Promise<void> {
  for (let i = 0; i < 2; i += 1) {
    await new Promise((done) => requestAnimationFrame(done));
    await Bun.sleep(1);
  }
}

/** `B2` as a zero-based row and column. */
export function cellOf(ref: string) {
  return { row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 };
}

export function createRig(m: Mounted, page: Page, check: DraftCheck, fault: Fault | null) {
  const e = m.editor()!;
  const find = <T extends HTMLElement>(css: string) => m.container.querySelector<T>(css);
  const all = (css: string) => [...document.querySelectorAll<HTMLElement>(css)];
  const bar = () => find<HTMLTextAreaElement>('textarea.xlsx-cell-content')!;
  const cell = () => find<HTMLTextAreaElement>('.xlsx-cell-editor')!;
  const stage = find('.xlsx-stage')!;
  const scroller = find('.xlsx-scroller')!;
  const rows = () => all('.xlsx-formula-menu [role="option"]');
  const name = (row: Element | null | undefined) =>
    row?.querySelector('.xlsx-formula-menu-name')?.textContent ?? null;

  const work = createMeter(e);
  const send = (target: EventTarget, event: Event) => work.around(() => page.send(target, event));

  const rig = {
    e,
    m,
    page,
    check,
    fault,
    send,
    /** Count the work from now on. Call the result for the counts. */
    meter() {
      work.start();
      return work.read;
    },
    bar,
    cell,
    all,
    rows,
    /** The name in a row of the list, or null. */
    nameOf: name,
    stage,
    scroller,
    focus(): string {
      const at = document.activeElement;
      return at === bar() ? 'bar' : at === cell() ? 'cell' : at === scroller ? 'grid' : 'other';
    },
    /** The text and the caret of the formula bar, and what the editor holds. */
    seen() {
      const field = bar();
      const { editing, selectionRef, editText } = e.snapshot();
      return {
        text: field.value,
        caret: [field.selectionStart, field.selectionEnd],
        editing,
        draft: editText,
        cell: selectionRef,
        focus: rig.focus(),
      };
    },
    list: () => ({
      options: rows().length,
      chosen: name(rows().find((row) => row.getAttribute('aria-selected') === 'true')),
    }),
    /** Whether the open popup shows the help of the active function. */
    help: () => all('.xlsx-formula-help:not([hidden])').length > 0,
    /** Select a cell, give the bar the keyboard, and select a part of its text. */
    async stored(ref: string, start: number, end: number) {
      if (!e.select(cellOf(ref))) throw new Error('no cell');
      await settle();
      bar().focus();
      bar().setSelectionRange(start, end);
      await settle();
    },
    /** Type in a field, one input event for each character. A read-only field takes none. */
    async type(field: HTMLTextAreaElement, text: string) {
      for (const letter of field.readOnly ? '' : text) {
        page.insert(field, letter);
        await Bun.sleep(1);
      }
      await settle();
    },
    /** Open an edit of an empty cell with `text`, in the formula bar. */
    async typed(ref: string, text: string) {
      await rig.stored(ref, 0, 0);
      await rig.type(bar(), text);
    },
    /** Type `text` on the grid at a cell: the first key opens the edit in the cell editor. */
    async typedInCell(ref: string, text: string) {
      if (!e.select(cellOf(ref))) throw new Error('no cell');
      e.focus();
      await settle();
      if (!(await rig.key(text[0]!)).taken) throw new Error('the grid took no key');
      await rig.type(cell(), text.slice(1));
      if (rig.focus() !== 'cell' || e.snapshot().editText !== text) throw new Error('no edit');
    },
    /** Whether the open cell editor is out of the window. */
    away: () => cell().hasAttribute('data-offscreen'),
    /** Scroll the grid to its first row. */
    async scrollUp() {
      scroller.scrollTop = 0;
      scroller.dispatchEvent(new Event('scroll'));
      await settle();
      flushEditor(e);
    },
    /** Send each key, and read whether a listener took it and the draft after it. */
    async keys(...sent: readonly (readonly [string, KeyboardEventInit?])[]) {
      const out: unknown[] = [];
      for (const [key, init] of sent)
        out.push([(await rig.key(key, init)).taken, e.snapshot().editText]);
      return out;
    },
    /** Send a pointer event at the middle of a cell, moved by `dx` pixels. */
    pointer(type: string, ref: string, init: PointerEventInit & { dx?: number } = {}) {
      const { row, col } = cellOf(ref);
      // A cell that the grid scrolled away has no point: the event then gives its own.
      const at = cellPoint(m.container, row, col) ?? { x: init.clientX, y: init.clientY };
      if (at.x === undefined || at.y === undefined) throw new Error('no cell');
      const { dx = 0, ...rest } = init;
      return send(
        stage,
        new PointerEvent(type, {
          bubbles: type !== 'pointerleave',
          cancelable: true,
          composed: true,
          pointerId: 1,
          pointerType: 'mouse',
          button: type === 'pointermove' ? -1 : 0,
          clientX: at.x + dx,
          clientY: at.y,
          ...rest,
        })
      );
    },
    /** A mouse event of a press. The browser moves the focus when nothing takes a `mousedown`. */
    mouse(type: 'mousedown' | 'click' | 'dblclick', target: HTMLElement, ref?: string) {
      const at = ref ? cellPoint(m.container, cellOf(ref).row, cellOf(ref).col) : null;
      const init = { bubbles: true, cancelable: true, composed: true, button: 0 };
      const place = at ? { clientX: at.x, clientY: at.y } : {};
      const sent = send(target, new MouseEvent(type, { ...init, ...place }));
      if (type === 'mousedown' && !sent.taken && target.isConnected)
        (target.closest<HTMLElement>('[tabindex]') ?? scroller).focus();
      return sent;
    },
    async drag(from: string, to: string) {
      rig.pointer('pointerdown', from, { buttons: 1 });
      await settle();
      rig.pointer('pointermove', to, { buttons: 1 });
      await settle();
    },
    async click(ref: string) {
      rig.pointer('pointerdown', ref, { buttons: 1 });
      const down = rig.mouse('mousedown', stage, ref);
      rig.pointer('pointerup', ref);
      await settle();
      return down;
    },
    /** A key at the field that has the keyboard, or at the grid. */
    async key(key: string, init: KeyboardEventInit = {}) {
      const target = document.activeElement ?? document.body;
      const sent = send(
        target,
        new KeyboardEvent('keydown', {
          key,
          bubbles: true,
          cancelable: true,
          composed: true,
          ...init,
        })
      );
      await settle();
      return sent;
    },
    /** Left or Right in the cell editor. The browser moves the caret when no listener took the key. */
    async walk(key: 'ArrowLeft' | 'ArrowRight') {
      const { taken } = await rig.key(key);
      const field = cell();
      if (!taken) {
        const at = field.selectionStart + (key === 'ArrowLeft' ? -1 : 1);
        field.setSelectionRange(at, at);
        document.dispatchEvent(new Event('selectionchange'));
        await settle();
      }
      return [taken, field.selectionStart, field.selectionEnd];
    },
    outlines: (kind = '') => all(`.xlsx-formula-outline${kind}`),
    /** The color of the strong outline, or null. */
    strong: () =>
      /xlsx-formula-color-(\d)/.exec(
        rig
          .outlines('--active')
          .map((el) => el.className)
          .join()
      )?.[1] ?? null,
    /** Move the pointer over the character at `offset` of the formula bar. */
    async over(offset: number, type = 'pointermove', pointerType = 'mouse') {
      const at = { clientX: (offset + 0.5) * LETTER, clientY: LINE / 2 };
      send(bar(), new PointerEvent(type, { bubbles: true, buttons: 0, pointerType, ...at }));
    },
  };
  return rig;
}
export type Rig = ReturnType<typeof createRig>;

type Body = (r: Rig) => Promise<Record<string, unknown>>;

/** The row of the open list that a check acts on. A read-only check then goes to view mode. */
async function openRow(r: Rig, index: number): Promise<HTMLElement> {
  await r.typed('D2', '=su');
  const row = r.rows()[index];
  if (!row) throw new Error('no function list');
  if (r.check.state === 'read-only' && r.fault !== 'swap') {
    // Keep the unfinished name in the editor until the user cancels it.
    if (
      r.e.setMode('view') ||
      r.e.snapshot().refusal?.code !== 'unfinished-name' ||
      !r.e.snapshot().editing
    )
      throw new Error('view mode must wait for a complete formula');
    r.e.cancelEdit();
    if (!r.e.setMode('view')) throw new Error('cannot enter view mode after cancellation');
    await settle();
  }
  return row;
}
const panels = (r: Rig) => r.all('.xlsx-formula-menu').length > 0;

/** Type `text` in the cell editor of D2, and show the other sheet for the next reference. */
async function goAway(r: Rig, text: string): Promise<void> {
  r.e.select(cellOf('D2'));
  await settle();
  r.e.beginEdit('', 'enter');
  await r.type(r.cell(), text);
  if (!r.e.setActiveSheet(1)) throw new Error('the other sheet did not show');
  await settle();
}
/** What the user meets while the other sheet shows, and after it. */
const awaySeen = (r: Rig) => ({
  ...r.seen(),
  ...r.list(),
  sheet: r.e.snapshot().activeSheet,
  standsIn: r.bar().hasAttribute('data-stands-in'),
});

/** Close the open list of `field` with Escape, report the caret again, and type one more letter. */
async function dismiss(r: Rig, field: HTMLTextAreaElement) {
  const text = () => (field.readOnly ? field.value : (r.e.snapshot().editText ?? ''));
  const shown = () => (r.rows().length > 0 ? r.list().chosen : 'closed');
  const cost = r.meter();
  const lists = [shown()];
  const texts = [text()];
  await r.key('Escape', { shiftKey: r.fault === 'swap' });
  lists.push(shown());
  texts.push(text());
  document.dispatchEvent(new Event('selectionchange'));
  await settle();
  lists.push(shown());
  await r.type(field, 'm');
  lists.push(shown());
  texts.push(text());
  return { ...awaySeen(r), lists, texts, writes: cost().writes };
}

function scrollMarks(r: Rig) {
  const at = () =>
    r.bar().nextElementSibling?.querySelector<HTMLElement>('.xlsx-formula-ink-text')?.style
      .transform ?? null;
  const moved = [at()];
  r.bar().scrollLeft = 30;
  (r.check.arg === 'resize' ? window : r.bar()).dispatchEvent(new Event(r.check.arg));
  moved.push(at());
  return moved;
}

/** Give the watched list or marks up, and count what still listens. */
async function closeEdit(r: Rig): Promise<number> {
  r.e.cancelEdit();
  r.bar().blur();
  await settle();
  return r.page.live();
}

/** Type the text of the check in the cell editor of D2, and press Enter, which refuses it. */
async function refuse(r: Rig) {
  await r.typedInCell('D2', r.check.arg);
  await r.key('Enter');
  const { editing, refusal } = r.e.snapshot();
  if (!editing || !refusal) throw new Error('no refused edit');
  return refusal;
}

const showCaret = async (r: Rig, focus = true) => {
  await r.stored('A1', 4, 4);
  const field = r.bar();
  field.style.lineHeight = `${LINE}px`;
  if (!focus) r.e.focus();
  await settle();
  field.scrollTop = 7;
  const before = r.page.heard();
  document.dispatchEvent(new Event('selectionchange'));
  return { live: r.page.live(), heard: r.page.heard() - before, top: field.scrollTop };
};

export const BODIES: Readonly<Record<string, Body>> = {
  ...REPEAT_BODIES,
  async 'press.stored'(r) {
    await r.stored('D1', 5, 10);
    const cost = r.meter();
    const { reached } = r.pointer('pointerdown', 'B2', { buttons: 1 });
    await settle();
    return { ...r.seen(), reached, cost: cost() };
  },
  async 'press.typed'(r) {
    await r.typed('D2', '=SUM(');
    const cost = r.meter();
    const { reached } = r.pointer('pointerdown', 'B2', { buttons: 1 });
    await settle();
    return { ...r.seen(), reached, cost: cost() };
  },
  async 'move.drag'(r) {
    await r.stored('D1', 5, 10);
    const cost = r.meter();
    await r.drag('B2', 'C4');
    return { ...r.seen(), cost: cost() };
  },
  async 'move.hover'(r) {
    await r.stored('D1', 5, 10);
    const cost = r.meter();
    const create = document.createElement;
    let count = 0;
    document.createElement = function (this: Document, ...a: [string]) {
      count += 1;
      return create.apply(this, a);
    } as typeof create;
    try {
      const made: number[] = [];
      for (const moves of [[0], [1, 2, 3, 4, 5, 6, 7, 8, 9]]) {
        count = 0;
        for (const dx of moves) r.pointer('pointermove', 'C3', { buttons: 0, dx });
        made.push(count);
      }
      await settle();
      return { ...r.seen(), hover: r.outlines('--hover').length, made, cost: cost() };
    } finally {
      document.createElement = create;
    }
  },
  async 'release.ends'(r) {
    await r.stored('D1', 5, 10);
    const cost = r.meter();
    await r.drag('B2', 'C4');
    r.pointer('pointerup', 'C4');
    r.pointer('pointermove', 'C6', { buttons: 1 });
    await settle();
    return { ...r.seen(), cost: cost() };
  },
  async 'release.steps'(r) {
    await r.stored('D1', 5, 10);
    const cost = r.meter();
    await r.drag('B2', 'C4');
    // The point is below the window, which is 400 pixels high.
    const below = { clientX: cellPoint(r.m.container, 3, 2)?.x ?? 0, clientY: 450 };
    r.pointer('pointermove', 'C4', { buttons: 1, ...below });
    const text = () => r.bar().value;
    const from = text();
    for (let i = 0; i < 400 && text() === from; i += 1) await Bun.sleep(5);
    const grew = text() !== from;
    r.pointer('pointerup', 'C4', below);
    await settle();
    const at = text();
    await Bun.sleep(250);
    const still = text() === at;
    const first = from.slice(0, '=SUM(B2:C'.length);
    return { ...r.seen(), first, grew, still, writes: cost().writes };
  },
  async 'release.tap'(r) {
    await r.stored('D1', 5, 10);
    const touch = { pointerType: 'touch' };
    r.pointer('pointerdown', 'B2', { ...touch, buttons: 1 });
    r.pointer('pointermove', 'C5', { ...touch, buttons: 1 });
    r.pointer('pointerup', 'C5', touch);
    await settle();
    const panned = r.bar().value;
    r.pointer('pointerdown', 'B3', { ...touch, buttons: 1 });
    await settle();
    const pressed = r.bar().value;
    r.pointer('pointerup', 'B3', touch);
    await settle();
    return { ...r.seen(), panned, pressed };
  },
  async 'lose.drag'(r) {
    await r.stored('D1', 5, 10);
    await r.drag('B2', 'C4');
    const during = r.bar().value;
    // Another pointer that goes is not the one of the drag.
    r.pointer(r.check.arg, 'C4', { pointerId: 9 });
    await settle();
    const other = r.bar().value;
    r.pointer(r.check.arg, 'C4');
    await settle();
    return { ...r.seen(), during, other };
  },
  async 'leave.hover'(r) {
    await r.stored('D1', 5, 10);
    r.pointer('pointermove', 'C3', { buttons: 0 });
    const hover = [r.outlines('--hover').length];
    r.pointer('pointerleave', 'C3');
    hover.push(r.outlines('--hover').length);
    return { ...r.seen(), hover };
  },
  async 'mousedown.keyboard'(r) {
    await r.stored('D1', 5, 10);
    const { taken } = await r.click('B2');
    return { ...r.seen(), taken };
  },
  async 'double.pick'(r) {
    await r.stored('D1', 5, 10);
    await r.click('B2');
    await r.click('B2');
    const sent = r.mouse('dblclick', r.stage, 'B2');
    await settle();
    return { ...r.seen(), ...sent };
  },
  async 'text.hover'(r) {
    await r.stored('D5', 8, 8);
    const cost = r.meter();
    const over: (string | null)[] = [];
    // The first mark answers for the first reference, so each read counts one box.
    const reads = r.page.markReads();
    for (let i = 0; i < 10; i += 1) await r.over(1);
    await settle();
    const asks = r.page.markReads() - reads;
    over.push(r.strong());
    for (const offset of [4, 7]) {
      await r.over(offset);
      await settle();
      over.push(r.strong());
    }
    return { ...r.seen(), over, asks, cost: cost() };
  },
  async 'text.touch'(r) {
    await r.stored('D5', 8, 8);
    const over: (string | null)[] = [r.strong()];
    for (const kind of ['touch', 'mouse']) {
      await r.over(4, 'pointermove', kind);
      await settle();
      over.push(r.strong());
    }
    return { over };
  },
  async 'text.leave'(r) {
    await r.stored('D5', 8, 8);
    await r.over(4);
    await settle();
    const over = [r.strong()];
    await r.over(4, r.check.arg);
    await settle();
    return { over: [...over, r.strong()] };
  },
  async 'text.scroll'(r) {
    await r.typed('D2', '=B1+C3*2');
    const moved = scrollMarks(r);
    return { moved, live: [r.page.live(), await closeEdit(r)] };
  },
  async 'text.stored'(r) {
    await r.stored('D5', 8, 8);
    const moved = scrollMarks(r);
    // The selected formula still shows its marks after the blur. A number needs none.
    const live = [r.page.live(), await closeEdit(r)];
    if (!r.e.select(cellOf('B1'))) throw new Error('no number');
    await settle();
    return { moved, live: [...live, r.page.live()] };
  },
  async 'row.click'(r) {
    const row = await openRow(r, 1);
    // The list was open in both modes, so one listener was live.
    const live = [1];
    r.mouse('mousedown', row);
    r.mouse('click', row);
    await settle();
    return { ...r.seen(), ...r.list(), live: [...live, r.page.live()] };
  },
  async 'row.mousedown'(r) {
    const row = await openRow(r, 1);
    const sent = r.mouse('mousedown', row);
    await settle();
    return { ...r.seen(), ...sent, open: panels(r), live: r.page.live() };
  },
  async 'row.press'(r) {
    const row = await openRow(r, 1);
    const { reached } = r.send(
      row,
      new PointerEvent('pointerdown', { bubbles: true, cancelable: true, composed: true })
    );
    await settle();
    return { ...r.seen(), reached, open: panels(r), live: r.page.live() };
  },
  async 'row.hover'(r) {
    const row = await openRow(r, 2);
    const cost = r.meter();
    // The row that the keys take, and the row that the pointer marks.
    const chosen: (string | null)[] = [];
    const hovered: number[] = [];
    const marked: (string | null)[] = [];
    const note = () => {
      chosen.push(r.list().chosen);
      const at = r.rows().findIndex((item) => item.hasAttribute('data-hover'));
      hovered.push(at);
      marked.push(r.nameOf(r.rows()[at]));
    };
    note();
    const move = (to: HTMLElement, x: number, pointerType = 'mouse') => {
      const init = { bubbles: true, composed: true, pointerType, clientX: x, clientY: x };
      r.send(to, new PointerEvent('pointermove', init));
      note();
    };
    const first = r.rows()[0] ?? row;
    move(row, 5);
    await r.key('ArrowUp');
    note();
    move(row, 5);
    move(first, 6);
    return { ...r.seen(), chosen, hovered, marked, open: panels(r), cost: cost() };
  },
  async 'row.leave'(r) {
    const row = await openRow(r, 2);
    // View mode closed the list, so its old row stands in no panel.
    const panel = row.closest('.xlsx-formula-menu') ?? row;
    const cost = r.meter();
    const chosen: (string | null)[] = [];
    const hovered: number[] = [];
    const read = () => {
      chosen.push(r.list().chosen);
      hovered.push(r.rows().findIndex((item) => item.hasAttribute('data-hover')));
    };
    // A browser sends the leave to each element that the pointer left, and it does not bubble.
    const pointer = (type: string, to: Element) =>
      r.send(to, new PointerEvent(type, { bubbles: type === 'pointermove', pointerType: 'mouse' }));
    read();
    pointer('pointermove', row);
    read();
    pointer('pointerleave', row);
    read();
    pointer('pointerleave', panel);
    read();
    await r.key('ArrowDown');
    read();
    const work = cost();
    await r.key('Enter');
    return { ...r.seen(), chosen, hovered, cost: work };
  },
  async 'key.list'(r) {
    await r.typed('D2', '=su');
    const cost = r.meter();
    let sent: object = {};
    // Page Up returns to the initial choice. Also prove the choice changed before that key.
    let previous: string | null = null;
    for (const key of r.check.arg.split(',')) {
      previous = r.list().chosen;
      sent = await r.key(key.replace('*', ''), { repeat: key.endsWith('*') });
    }
    return { ...r.seen(), ...r.list(), previous, ...sent, cost: cost() };
  },
  async 'dismiss.bar'(r) {
    await r.typed('D2', '=su');
    return dismiss(r, r.bar());
  },
  async 'dismiss.away'(r) {
    await goAway(r, '=');
    await r.type(r.cell(), 'su');
    return dismiss(r, r.cell());
  },
  async 'key.hint'(r) {
    await r.typed('D2', '=SUM(');
    const shown = panels(r);
    const cost = r.meter();
    const sent = await r.key('Escape');
    return { ...r.seen(), ...sent, shown, open: panels(r), cost: cost() };
  },
  async 'key.name'(r) {
    const whole = r.check.arg === 'Enter' && r.fault !== 'swap';
    await r.typed('D2', whole ? '=Unit' : '=Uni');
    const { chosen } = r.list();
    const cost = r.meter();
    await r.key(r.check.arg);
    return { ...r.seen(), chosen, writes: cost().writes };
  },
  async 'key.resume'(r) {
    await r.typed('D2', '=SUM(');
    await r.drag('B2', 'C4');
    const during = r.bar().value;
    if (r.bar().readOnly) r.bar().focus();
    await r.key('Escape');
    return { ...r.seen(), during, open: panels(r) };
  },
  async 'key.drag'(r) {
    await r.stored('D1', 5, 10);
    await r.drag('B2', 'C4');
    const during = r.bar().value;
    // The keyboard is in the formula bar, or in the grid that took the press.
    if (r.bar().readOnly) r.bar().focus();
    const sent = await r.key(r.check.arg);
    return { ...r.seen(), during, ...sent };
  },
  async 'key.markers'(r) {
    await r.stored('D1', 5, 10);
    const cost = r.meter();
    const texts: string[] = [];
    let sent: object = {};
    for (let i = 0; i < 4; i += 1) {
      sent = await r.key(r.check.arg);
      texts.push(r.bar().value);
    }
    return { ...sent, texts, cost: cost() };
  },
  async 'key.help'(r) {
    await r.typed('D2', '=su');
    const cost = r.meter();
    const help = [r.help()];
    let sent: object = {};
    for (let i = 0; i < 2; i += 1) {
      sent = await r.key('F1');
      help.push(r.help());
    }
    return { ...r.seen(), ...r.list(), ...sent, help, cost: cost() };
  },
  async 'key.pick'(r) {
    await r.typed('D2', '=SUM(');
    const cost = r.meter();
    const sent: unknown[] = [];
    for (const key of r.check.arg.split(',')) sent.push([(await r.key(key)).taken, r.bar().value]);
    return { ...r.seen(), sent, cost: cost() };
  },
  async 'undo.stop'(r) {
    await r.typed('D2', '=1');
    const cost = r.meter();
    const undo = () => r.key('z', { ctrlKey: true });
    const taken = [(await undo()).taken];
    if (r.fault !== 'swap') r.page.undoTo(r.bar(), '');
    await settle();
    taken.push((await undo()).taken);
    return { ...r.seen(), taken, cost: cost() };
  },
  async 'pick.away'(r) {
    r.e.select(cellOf('D60'));
    await settle();
    r.e.beginEdit('', 'enter');
    await r.type(r.cell(), '=B1+');
    r.scroller.scrollTop = 0;
    r.scroller.dispatchEvent(new Event('scroll'));
    await settle();
    flushEditor(r.e);
    const away = r.cell().hasAttribute('data-offscreen');
    await r.click('B2');
    const picked = r.e.snapshot().editText;
    const cost = r.meter();
    await r.key(r.fault === 'swap' ? 'Shift' : r.check.arg, { shiftKey: r.fault === 'swap' });
    return { ...r.seen(), away, picked, writes: cost().writes };
  },
  async 'cell.show'(r) {
    await r.typedInCell('D60', '12');
    await r.scrollUp();
    const cost = r.meter();
    const away = [r.away()];
    await r.key('Shift', { shiftKey: true });
    away.push(r.away());
    const last = r.fault === 'swap' ? 'Control' : r.check.arg;
    const { taken } = await r.key(last, { ctrlKey: r.fault === 'swap' });
    away.push(r.away());
    return { ...r.seen(), away, taken, writes: cost().writes };
  },
  async 'cell.region'(r) {
    const refused = r.check.arg.startsWith('=');
    await r.typedInCell('D2', refused && r.fault === 'swap' ? '12' : r.check.arg);
    const cost = r.meter();
    await r.key('F6', { altKey: !refused && r.fault === 'swap' });
    const at = document.activeElement;
    const region = at?.closest('.xlsx-formula-bar') ? 'bar' : r.stage.contains(at) ? 'grid' : null;
    return { ...r.seen(), region, writes: cost().writes };
  },
  async 'cell.hold'(r) {
    await r.typedInCell('D60', '12');
    if (r.fault !== 'swap') await r.scrollUp();
    const cost = r.meter();
    const away = [r.away()];
    const press = async () => {
      const { taken } = await r.key(r.check.arg);
      const { draft, cell } = r.seen();
      return [taken, draft, cell, cost().writes];
    };
    const first = await press();
    away.push(r.away());
    return { first, next: await press(), away };
  },
  async 'cell.arrow'(r) {
    await r.typedInCell('D2', '12');
    if (r.fault === 'swap') await r.key('F2');
    const cost = r.meter();
    const sent = await r.keys(...r.check.arg.split(',').map((key) => [key] as const));
    return { ...r.seen(), sent, writes: cost().writes };
  },
  async 'draft.undo'(r) {
    await r.typed('D2', '=SUM(');
    await r.click('B2');
    const picked = r.bar().value;
    const cost = r.meter();
    const held = { ctrlKey: r.fault !== 'swap' };
    return { sent: await r.keys(['z', held], ['y', held]), picked, writes: cost().writes };
  },
  async 'draft.reference'(r) {
    const at = r.fault === 'swap' ? 3 : 6;
    await r.stored('D1', at, at);
    const cost = r.meter();
    // F2 selects text. Only the arrow opens an edit, so the first two drafts are null.
    const sent = await r.keys(['F2'], ['F2', { repeat: true }]);
    const field = r.bar();
    const selected = field.value.slice(field.selectionStart, field.selectionEnd);
    const last = await r.keys(['ArrowRight']);
    return { ...r.seen(), sent: [...sent, ...last], selected, writes: cost().writes };
  },
  async 'draft.pick'(r) {
    await r.typedInCell('D2', r.fault === 'swap' ? '=B1' : r.check.arg);
    const cost = r.meter();
    const sent = await r.keys(['ArrowLeft'], ['ArrowDown', { shiftKey: true }]);
    return { ...r.seen(), sent, writes: cost().writes };
  },
  async 'draft.list'(r) {
    await r.typedInCell('D2', '=su');
    const listed = r.rows().length > 0;
    if (r.fault === 'swap') await r.key('Escape');
    const cost = r.meter();
    const { taken } = await r.key(r.check.arg);
    const refusal = r.e.snapshot().refusal?.code ?? null;
    // A missing part of an observation is null too, so no refusal shows as its own word.
    return { ...r.seen(), listed, taken, refusal: refusal ?? 'none', writes: cost().writes };
  },
  async 'refused.caret'(r) {
    const first = await refuse(r);
    if (r.fault === 'swap') {
      await r.walk('ArrowLeft');
      await r.type(r.cell(), ',2');
    }
    const cost = r.meter();
    const walked = [await r.walk('ArrowLeft'), await r.walk('ArrowLeft')];
    const { refusal } = r.e.snapshot();
    // Each refused commit gives a new refusal, so the same one shows that no key tried a commit.
    const kept = refusal === first && refusal.code;
    return { ...r.seen(), walked, kept, writes: cost().writes };
  },
  async 'refused.keys'(r) {
    if (r.fault === 'swap') await r.typedInCell('D2', r.check.arg);
    const first = r.fault === 'swap' ? r.e.snapshot().refusal : await refuse(r);
    const cost = r.meter();
    const sent = await r.keys(['ArrowUp'], ['ArrowDown']);
    const { refusal } = r.e.snapshot();
    return { ...r.seen(), sent, kept: refusal === first && refusal?.code, writes: cost().writes };
  },
  async 'draft.markers'(r) {
    await r.typed('D2', r.fault === 'swap' ? '=1+C3' : r.check.arg);
    const cost = r.meter();
    const sent = await r.keys(['F4']);
    if (r.fault !== 'swap') await r.type(r.bar(), 'B2');
    sent.push(...(await r.keys(['F4'])));
    return { sent, writes: cost().writes };
  },
  async 'draft.help'(r) {
    await r.typed('D2', r.fault === 'swap' ? '=1' : r.check.arg);
    const cost = r.meter();
    const help = [r.help()];
    const sent = await r.keys(['F1']);
    help.push(r.help());
    sent.push(...(await r.keys(['F1'])));
    help.push(r.help());
    return { sent, help, writes: cost().writes };
  },
  async 'draft.unseen'(r) {
    await r.typedInCell('D60', r.check.arg);
    if (r.fault !== 'swap') await r.scrollUp();
    const cost = r.meter();
    const away = [r.away()];
    const sent = await r.keys(['F4']);
    away.push(r.away());
    sent.push(...(await r.keys(['F4'])));
    return { away, sent, writes: cost().writes };
  },
  async 'away.pick'(r) {
    await goAway(r, '=');
    await r.click('A1');
    // The draft and the shown sheet, after the pick and after each key.
    const at = () => [r.e.snapshot().editText, r.e.snapshot().activeSheet];
    const seen = [at()];
    const cost = r.meter();
    for (const key of r.check.arg.split(',')) {
      const swapped = r.fault === 'swap' && key === 'F4';
      await r.key(swapped ? 'Shift' : key, { shiftKey: swapped });
      seen.push(at());
    }
    const met = { ...awaySeen(r), seen, writes: cost().writes };
    if (r.e.snapshot().editing) return met;
    r.e.select(cellOf('D2'));
    await settle();
    return { ...met, stored: r.bar().value };
  },
  async 'away.list'(r) {
    await goAway(r, '=');
    await r.type(r.cell(), 'su');
    for (const key of r.check.arg.split(',')) await r.key(key);
    return awaySeen(r);
  },
  async 'away.row'(r) {
    await goAway(r, '=');
    await r.type(r.cell(), 'su');
    const row = r.rows()[1];
    if (!row) throw new Error('no function list');
    r.mouse('mousedown', row);
    r.mouse('click', row);
    await settle();
    return awaySeen(r);
  },
  async 'away.hover'(r) {
    await goAway(r, '=');
    await r.click('A1');
    await r.type(r.cell(), '+');
    const over = [r.strong()];
    await r.over(2);
    await settle();
    return { ...awaySeen(r), over: [...over, r.strong()] };
  },
  async 'list.follow'(r) {
    await r.typed('D2', '=su');
    const top = () => r.all('.xlsx-formula-menu')[0]?.style.top ?? null;
    const target = r.check.arg === 'resize' ? window : document;
    const send = async (count: number) => {
      const before = r.page.fieldReads();
      for (let i = 0; i < count; i += 1) target.dispatchEvent(new Event(r.check.arg));
      await settle();
      return r.page.fieldReads() - before;
    };
    const tops = [top()];
    r.page.moveField(200);
    const one = await send(1);
    tops.push(top());
    r.page.moveField(300);
    const many = await send(10);
    tops.push(top());
    const burst = one > 0 && many === one ? 'one' : 'other';
    return { tops, burst, live: [r.page.live(), await closeEdit(r)] };
  },
  'caret.active': (r) => showCaret(r),
  'caret.inactive': (r) => showCaret(r, r.fault === 'swap'),
  async 'caret.reopened'(r) {
    r.m.show(false);
    await settle();
    r.m.show(true);
    await settle();
    return showCaret(r);
  },
  async 'caret.disposed'(r) {
    await r.stored('A1', 4, 4);
    const field = r.bar();
    field.style.lineHeight = `${LINE}px`;
    r.m.show(false);
    await settle();
    field.scrollTop = 7;
    const before = r.page.heard();
    document.dispatchEvent(new Event('selectionchange'));
    return { live: r.page.live(), heard: r.page.heard() - before, top: field.scrollTop };
  },
};

/** The part of an observation that a check names. A missing part observes nothing. */
export function named(check: DraftCheck, seen: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.keys(check.expected).map((key) => [key, seen[key] ?? null]));
}
