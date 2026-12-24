// The full texts of the messages in the strip directly below the grid (`strip-details.ts`). The
// strip keeps its height, so a text that does not fit has a button. The standard does not describe a
// status message, so this file holds the rule. happy-dom lays nothing out: `mount` gives the strip,
// the grid, and the active cell their boxes by hand, and says which message is too long.
// `scripts/verify-demo-status-strip.ts` checks the real layout.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { cycleRegion } from '../chrome-focus.ts';
import { detailsPlace } from '../strip-details.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute' as const,
  },
];
const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

describe('detailsPlace', () => {
  const room = { top: 100, bottom: 500 };
  const cell = (top: number, height = 20) => ({ top, bottom: top + height });
  for (const [when, height, at, want] of [
    ['with no active cell in view, the texts end where the strip ends', 90, null, [500, 90]],
    ['they are never higher than the room', 900, null, [500, 400]],
    ['a cell above them does not count', 90, cell(390), [500, 90]],
    ['a cell above the grid does not count', 400, cell(60), [500, 400]],
    ['a cell below them does not count', 90, cell(500), [500, 90]],
    ['they end above the active cell in the last row', 90, cell(451), [451, 90]],
    ['with too little room above, they get shorter there', 390, cell(451), [451, 351]],
    ['in a low grid, they stay under a cell in the first row', 390, cell(105), [500, 375]],
    ['a cell as high as the grid leaves them the strip', 90, cell(100, 371), [500, 29]],
  ] as const)
    test(when, () =>
      expect(detailsPlace(height, room, at)).toEqual({ bottom: want[0], height: want[1] })
    );
});

/** The grid ends at 471, and the strip is 29 pixels high. Its texts need 90 pixels. */
const GRID = { top: 100, height: 371 };
const STRIP = 29;
const FULL = 90;
const NOTICE = '<div class="xlsx-notice" role="status"></div>';
const BUTTON = '<button class="xlsx-status-more" aria-expanded="false" hidden></button>';

/** An editor with an empty strip `after` its grid, or before it, and another control on the page. */
async function mount({ after = true, late = false } = {}) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  doc.body.innerHTML =
    '<input class="other"><div class="xlsx-editor"><div class="card"><div class="xlsx-canvas"></div>' +
    '</div></div>';
  const q = <T extends HTMLElement>(s: string) => doc.querySelector<T>(s)!;
  const [root, card, canvas] = [q('.xlsx-editor'), q('.card'), q('.xlsx-canvas')];
  const strip = doc.createElement('div');
  strip.className = 'xlsx-status-strip';
  strip.innerHTML = NOTICE + NOTICE + BUTTON;
  const show = () => (after ? card.append(strip) : card.prepend(strip));
  if (!late) show();
  let resized = () => {};
  Object.assign(win, {
    ResizeObserver: class {
      constructor(readonly run: () => void) {}
      // The editor observes its own surface: the strip follows the size of the canvas.
      observe(el: Element) {
        if (el === canvas) resized = this.run;
      }
      disconnect() {}
    },
  });
  const n = (v: string) => Number.parseFloat(v) || 0;
  const box = (top: number, height: number) =>
    ({ left: 0, right: 800, width: 800, top, height, bottom: top + height }) as DOMRect;
  /** The messages whose text does not fit, and the active cell, 20 pixels high. */
  const page = { long: new Set<Element>(), cell: 200 };
  canvas.getBoundingClientRect = () => box(GRID.top, GRID.height);
  const height = () => n(strip.style.height) || STRIP;
  const end = () => GRID.top + GRID.height + n(strip.style.marginTop) + height();
  strip.getBoundingClientRect = () => box(end() + n(strip.style.top) - height(), height());
  const { getBoundingClientRect: own } = win.HTMLElement.prototype;
  win.HTMLElement.prototype.getBoundingClientRect = function (this: never) {
    const el = this as HTMLElement;
    return (el.className === 'xlsx-active-cell' ? box(page.cell, 20) : own.call(this)) as never;
  };
  const size = (el: Element, sizes: Record<string, () => number>) => {
    for (const [name, get] of Object.entries(sizes))
      Object.defineProperty(el, name, { configurable: true, get });
  };
  const notices = [...strip.querySelectorAll<HTMLElement>('.xlsx-notice')];
  for (const el of notices)
    size(el, { scrollHeight: () => (page.long.has(el) ? 64 : 28), clientHeight: () => 28 });
  size(strip, {
    offsetHeight: height,
    clientHeight: () => height() - 1,
    scrollHeight: () => (strip.hasAttribute('data-open') ? FULL - 1 : height() - 1),
  });
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(canvas);
  size(q('.xlsx-scroller'), { clientWidth: () => 800, clientHeight: () => GRID.height });
  await editor.load(
    buildXlsx({ sheets: [{ name: 'Waste', rows: row(1, [c('A1', 'Bought'), c('B1', 12)]) }] })
  );
  flushEditor(editor);
  /** The callbacks of the observers run after the current step. */
  const settle = () => new Promise<void>((done) => setTimeout(done));
  await settle();
  const more = strip.querySelector('button')!;
  const W = win as unknown as typeof globalThis;
  const send = (on: Element, type: string, init: EventInit & { key?: string } = {}) => {
    const all = { bubbles: true, cancelable: true, composed: true, ...init };
    const Type = type.startsWith('key')
      ? W.KeyboardEvent
      : type.startsWith('pointer')
        ? W.PointerEvent
        : type === 'scroll'
          ? W.Event
          : W.MouseEvent;
    const event = new Type(type, all);
    on.dispatchEvent(event);
    return !event.defaultPrevented;
  };
  return {
    doc,
    root,
    card,
    strip,
    notices,
    more,
    page,
    editor,
    q,
    send,
    settle,
    show,
    resize: () => resized(),
    /** A message comes to a notice, or goes. */
    async say(i: number, text: string, { long = false, short = false } = {}) {
      const el = notices[i]!;
      page.long[long ? 'add' : 'delete'](el);
      el.toggleAttribute('data-short', short);
      el.textContent = text;
      await settle();
    },
    open: () => strip.hasAttribute('data-open'),
    /** The inline style that the module gives the strip. */
    style: () => {
      const { height: h, marginTop, top, overflowY } = strip.style;
      return [h, marginTop, top, overflowY];
    },
    edit(text: string) {
      editor.select({ row: 0, col: 1 });
      editor.beginEdit(text);
      flushEditor(editor);
    },
  };
}
type Mounted = Awaited<ReturnType<typeof mount>>;

describe('the button of a message that is cut', () => {
  test('it shows only while a text is cut or short', async () => {
    const m = await mount();
    const state = () => [!m.more.hidden, m.strip.hasAttribute('data-cut')];
    expect(state()).toEqual([false, false]);
    await m.say(0, 'It fits.');
    expect(state()).toEqual([false, false]);
    await m.say(0, 'A long text', { long: true });
    expect(state()).toEqual([true, true]);
    await m.say(0, '');
    expect(state()).toEqual([false, false]);
    await m.say(1, 'Short', { short: true });
    expect(state()).toEqual([true, true]);
    // The width of the editor changes what fits, and no message changes then.
    await m.say(1, 'Full');
    m.page.long.add(m.notices[1]!);
    expect(state()).toEqual([false, false]);
    m.resize();
    expect(state()).toEqual([true, true]);
  });

  test('it says when only a short text needs it, so a warning keeps its full text', async () => {
    const m = await mount();
    const mark = () => m.strip.getAttribute('data-cut');
    await m.say(0, 'A warning that fits');
    await m.say(1, 'Short', { short: true });
    expect([m.more.hidden, mark()]).toEqual([false, 'short']);
    // The button takes room: a text can fit only without it.
    const warning = m.notices[0]!;
    const width = () => (m.strip.hasAttribute('data-cut') ? 760 : 800);
    Object.defineProperty(warning, 'clientWidth', { configurable: true, get: width });
    Object.defineProperty(warning, 'scrollWidth', { configurable: true, get: () => 780 });
    m.resize();
    expect([m.more.hidden, mark()]).toEqual([false, '']);
    // A wider editor has room for both.
    Object.defineProperty(warning, 'scrollWidth', { configurable: true, get: () => 700 });
    m.resize();
    expect(mark()).toBe('short');
    await m.say(0, 'A long warning', { long: true });
    expect(mark()).toBe('');
  });

  test('a refusal that comes back from over the grid has it again', async () => {
    const m = await mount();
    const refusal = m.doc.createElement('div');
    refusal.className = 'xlsx-refusal';
    refusal.textContent = 'A long reason';
    // Over the grid, it has the height of its text (`refusal-lift.ts`).
    const height = () => (refusal.hasAttribute('data-lifted') ? 64 : 28);
    for (const [name, get] of [
      ['clientHeight', height],
      ['scrollHeight', () => 64],
    ] as const)
      Object.defineProperty(refusal, name, { get });
    refusal.setAttribute('data-lifted', '');
    m.strip.prepend(refusal);
    await m.settle();
    expect(m.more.hidden).toBe(true);
    refusal.removeAttribute('data-lifted');
    await m.settle();
    expect(m.more.hidden).toBe(false);
  });

  test('it follows a strip that comes after the grid, and goes with it', async () => {
    const m = await mount({ late: true });
    m.notices[0]!.textContent = 'Short';
    m.notices[0]!.setAttribute('data-short', '');
    m.show();
    await m.settle();
    expect(m.more.hidden).toBe(false);
    m.send(m.more, 'click');
    expect(m.open()).toBe(true);
    m.strip.remove();
    await m.settle();
    expect([m.open(), ...m.style()]).toEqual([false, '', '', '', '']);
  });

  test('a strip above the grid never has it', async () => {
    const m = await mount({ after: false });
    await m.say(0, 'A long text', { long: true });
    await m.say(1, 'Short', { short: true });
    m.resize();
    expect([m.more.hidden, m.strip.hasAttribute('data-cut')]).toEqual([true, false]);
  });

  test('when it goes, the keyboard goes back to the grid, or to the open cell editor', async () => {
    const m = await mount();
    for (const [edits, to] of [
      [false, '.xlsx-scroller'],
      [true, '.xlsx-cell-editor'],
    ] as const) {
      await m.say(0, 'A long text', { long: true });
      if (edits) m.edit('=SUM(');
      m.more.focus();
      expect(m.doc.activeElement).toBe(m.more);
      await m.say(0, '');
      expect(m.doc.activeElement).toBe(m.q(to));
    }
  });
});

describe('the full texts', () => {
  const long = async () => {
    const m = await mount();
    await m.say(0, 'A long text', { long: true });
    m.q('.xlsx-scroller').focus();
    return m;
  };

  test('they grow over the grid, and the strip keeps its place in the layout', async () => {
    const m = await long();
    // The mouse press leaves the keyboard on the grid.
    expect(m.send(m.more, 'mousedown')).toBe(false);
    m.send(m.more, 'click');
    expect([m.open(), m.more.getAttribute('aria-expanded')]).toEqual([true, 'true']);
    expect(m.style()).toEqual([`${FULL}px`, `${STRIP - FULL}px`, '', '']);
    expect(m.strip.getBoundingClientRect().bottom).toBe(500);
    m.send(m.more, 'click');
    expect([m.open(), m.more.getAttribute('aria-expanded')]).toEqual([false, 'false']);
    expect(m.style()).toEqual(['', '', '', '']);
  });

  test('they end above an active cell in the last row, and scroll when the room is too low', async () => {
    const m = await long();
    m.page.cell = 451;
    m.send(m.more, 'click');
    expect(m.style()).toEqual([`${FULL}px`, `${STRIP - FULL}px`, '-49px', '']);
    expect(m.strip.getBoundingClientRect().bottom).toBe(451);
    m.send(m.more, 'click');
    m.page.cell = 420;
    GRID.top += 270;
    GRID.height -= 270;
    try {
      m.send(m.more, 'click');
      // The room is 370 to 500, and the cell goes from 420 to 440.
      expect(m.style()).toEqual(['60px', '-31px', '', 'auto']);
    } finally {
      GRID.top -= 270;
      GRID.height += 270;
    }
  });

  const closes: [string, (m: Mounted) => unknown][] = [
    ['a press on the grid', (m) => m.send(m.q('.xlsx-stage'), 'pointerdown')],
    ['a key in the grid', (m) => m.send(m.q('.xlsx-scroller'), 'keydown', { key: 'ArrowDown' })],
    ['a scroll of the grid', (m) => m.send(m.q('.xlsx-scroller'), 'scroll', { bubbles: false })],
    ['a focus that leaves the editor', (m) => m.q('.other').focus()],
    ['the end of the message', (m) => m.say(0, '')],
    ['the end of the editor', (m) => m.editor.detach()],
  ];
  for (const [what, act] of closes)
    test(`${what} closes them`, async () => {
      const m = await long();
      m.send(m.more, 'click');
      expect(m.open()).toBe(true);
      await act(m);
      expect([m.open(), ...m.style()]).toEqual([false, '', '', '', '']);
    });

  test('a modifier key, a press on their text, and a later message keep them open', async () => {
    const m = await long();
    m.send(m.more, 'click');
    m.send(m.q('.xlsx-scroller'), 'keydown', { key: 'Shift' });
    m.send(m.notices[0]!, 'pointerdown');
    m.send(m.strip, 'scroll', { bubbles: false });
    await m.say(1, 'Short', { short: true });
    expect([m.open(), m.more.getAttribute('aria-expanded')]).toEqual([true, 'true']);
    expect(m.style()).toEqual([`${FULL}px`, `${STRIP - FULL}px`, '', '']);
  });

  test('Escape closes them only, and the refused edit stays open', async () => {
    const m = await long();
    m.edit('=SUM(');
    const input = m.q<HTMLTextAreaElement>('.xlsx-cell-editor');
    const help = () => m.doc.querySelector('.xlsx-formula-menu-signature');
    expect(help()?.textContent).toContain('SUM');
    m.send(m.more, 'click');
    expect(help()).toBeNull();
    expect(m.send(input, 'keydown', { key: 'Escape' })).toBe(false);
    expect(help()).toBeNull();
    expect([m.open(), m.editor.snapshot().editing, input.value]).toEqual([false, true, '=SUM(']);
    m.send(input, 'keydown', { key: 'Escape' });
    expect(m.editor.snapshot().editing).toBe(false);
  });

  test('typing after closing a full message shows help again in the same edit', async () => {
    const m = await long();
    m.edit('=SUM(');
    const input = m.q<HTMLTextAreaElement>('.xlsx-cell-editor');
    const help = () => m.doc.querySelector('.xlsx-formula-menu-signature');
    m.send(m.more, 'click');
    m.send(input, 'keydown', { key: 'Escape' });
    flushEditor(m.editor);
    expect(help()).toBeNull();
    input.value = '=SUM(B1,';
    input.dispatchEvent(new m.doc.defaultView!.Event('input', { bubbles: true }));
    expect(help()?.textContent).toContain('SUM');
    expect([m.editor.snapshot().editing, input.value]).toEqual([true, '=SUM(B1,']);
  });

  test('a press on the empty strip leaves the keyboard on the grid, and one on a text does not', async () => {
    const m = await mount();
    expect(m.send(m.strip, 'mousedown')).toBe(false);
    await m.say(0, 'It fits.');
    expect(m.send(m.notices[0]!, 'mousedown')).toBe(true);
  });
});

describe('F6 and the button', () => {
  const f6 = (m: Mounted, shiftKey = false) => {
    // The adapters handle the key at the viewport.
    const { root, editor } = m;
    const key = { key: 'F6', altKey: false, ctrlKey: false, metaKey: false, shiftKey };
    const on = m.doc.activeElement!;
    if (m.send(on, 'keydown', key as never) && on.className !== 'xlsx-cell-editor')
      cycleRegion({ ...key, preventDefault() {} }, root, editor);
  };
  const footer = (m: Mounted) => {
    const el = m.doc.createElement('div');
    el.className = 'xlsx-footer';
    el.innerHTML = '<button class="tab"></button>';
    m.card.append(el);
  };

  test('the key visits the button between the grid and the footer, while it shows', async () => {
    const m = await mount();
    footer(m);
    const visit = (shift = false) => {
      f6(m, shift);
      return (m.doc.activeElement as HTMLElement).className;
    };
    m.q('.xlsx-scroller').focus();
    expect(visit()).toBe('tab');
    await m.say(0, 'A long text', { long: true });
    expect([visit(true), visit(true), visit(), visit()]).toEqual([
      'xlsx-status-more',
      'xlsx-scroller',
      'xlsx-status-more',
      'tab',
    ]);
  });

  test('from a refused cell edit, it goes to the button of a cut reason, and back', async () => {
    const m = await mount();
    footer(m);
    m.edit('=SUM(');
    const input = m.q<HTMLTextAreaElement>('.xlsx-cell-editor');
    input.focus();
    // No reason is cut: the edit keeps the key.
    f6(m);
    expect(m.doc.activeElement).toBe(input);
    await m.say(0, 'A long reason', { long: true });
    f6(m);
    expect(m.doc.activeElement).toBe(m.more);
    expect([m.editor.snapshot().editing, input.value]).toEqual([true, '=SUM(']);
    f6(m, true);
    expect(m.doc.activeElement).toBe(input);
    f6(m, true);
    expect(m.doc.activeElement).toBe(input);
  });
});
