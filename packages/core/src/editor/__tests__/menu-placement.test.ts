// The placement of the menu bar's panels (`menuPanelPlacement`): a bar menu's panel and a
// submenu stay inside the viewport, a submenu opens toward the start of the bar when the end has
// no room, and above or below its row when neither side has room, and a panel is limited to the
// viewport height.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { menuPanelPlacement, placeMenuPanel } from '../menu-placement.ts';

describe('menu panel placement', () => {
  const view = { viewportWidth: 400, viewportHeight: 300 };
  const box = (left: number, right: number, top = 0, bottom = 30) => ({ left, right, top, bottom });

  test('a bar panel lines up with its trigger start, and with its end when the start has no room', () => {
    const at = (left: number, right: number, rtl = false) =>
      menuPanelPlacement({
        submenu: false,
        rtl,
        anchor: box(left, right),
        width: 240,
        height: 200,
        ...view,
      });
    expect(at(20, 60)).toMatchObject({ left: 20, top: 32, side: 'start' });
    expect(at(300, 340)).toMatchObject({ left: 100, top: 32, side: 'end' });
    // Right to left: the start edge is the right edge.
    expect(at(300, 340, true)).toMatchObject({ left: 100, top: 32, side: 'start' });
    expect(at(20, 60, true)).toMatchObject({ left: 20, top: 32, side: 'end' });
  });

  test('the More panel lines up with its end first', () => {
    const at = menuPanelPlacement({
      submenu: false,
      rtl: false,
      prefer: 'end',
      anchor: box(300, 340),
      width: 240,
      height: 200,
      ...view,
    });
    expect(at).toMatchObject({ left: 100, top: 32, side: 'end' });
  });

  test('a panel wider than the room is clamped to the margins', () => {
    const at = menuPanelPlacement({
      submenu: false,
      rtl: false,
      anchor: box(150, 190),
      width: 390,
      height: 100,
      ...view,
    });
    expect(at).toMatchObject({ left: 8, top: 32, side: 'clamped' });
  });

  test('a submenu opens at the end of its row, toward the start when the end has no room', () => {
    const at = (left: number, right: number, rtl = false) =>
      menuPanelPlacement({
        submenu: true,
        rtl,
        anchor: box(left, right, 100, 130),
        width: 150,
        height: 100,
        ...view,
      });
    expect(at(0, 200)).toMatchObject({ left: 204, top: 95, side: 'end' });
    expect(at(150, 350)).toMatchObject({ left: 242, top: 130, side: 'clamped' });
    expect(at(170, 390)).toMatchObject({ left: 16, top: 95, side: 'start' });
    expect(at(200, 390, true)).toMatchObject({ left: 46, top: 95, side: 'end' });
    expect(at(10, 200, true)).toMatchObject({ left: 204, top: 95, side: 'start' });
  });

  test('a bar panel is limited to the viewport space below its trigger, a submenu to the viewport', () => {
    const bar = menuPanelPlacement({
      submenu: false,
      rtl: false,
      anchor: box(20, 60, 0, 30),
      width: 240,
      height: 900,
      ...view,
    });
    // 300 high, an 8 px margin, and a top at 32: 260 px of room.
    expect(bar.maxHeight).toBe(260);
    const sub = menuPanelPlacement({
      submenu: true,
      rtl: false,
      anchor: box(0, 100, 50, 80),
      width: 150,
      height: 900,
      ...view,
    });
    expect(sub).toMatchObject({ top: 8, maxHeight: 284 });
    const none = menuPanelPlacement({
      submenu: false,
      rtl: false,
      anchor: box(20, 60, 290, 320),
      width: 240,
      height: 100,
      ...view,
    });
    expect(none.maxHeight).toBe(0);
  });

  test('a submenu moves up to keep its bottom inside the viewport', () => {
    const at = menuPanelPlacement({
      submenu: true,
      rtl: false,
      anchor: box(0, 100, 250, 280),
      width: 150,
      height: 120,
      ...view,
    });
    expect(at.top).toBe(172);
  });

  test('a submenu with no room beside its row opens above or below it', () => {
    const at = (top: number, height: number, rtl = false, viewportHeight = 300) =>
      menuPanelPlacement({
        submenu: true,
        rtl,
        anchor: box(60, 340, top, top + 30),
        width: 240,
        height,
        viewportWidth: 400,
        viewportHeight,
      });
    // Above the row first, toward the end of the bar, so the start of the other rows stays free.
    expect(at(150, 100)).toEqual({ left: 152, top: 50, side: 'clamped', maxHeight: 142 });
    expect(at(150, 100, true)).toEqual({ left: 8, top: 50, side: 'clamped', maxHeight: 142 });
    // Below it when only that side has room.
    expect(at(60, 100)).toEqual({ left: 152, top: 90, side: 'clamped', maxHeight: 202 });
    // Neither side holds the whole panel: the taller one, with a limit.
    expect(at(150, 400)).toEqual({ left: 152, top: 8, side: 'clamped', maxHeight: 142 });
    expect(at(100, 400)).toEqual({ left: 152, top: 130, side: 'clamped', maxHeight: 162 });
    // A row that is scrolled out of the viewport.
    expect(at(-80, 400)).toEqual({ left: 152, top: 8, side: 'clamped', maxHeight: 284 });
    expect(at(400, 400)).toEqual({ left: 152, top: 8, side: 'clamped', maxHeight: 284 });
    expect(at(2, 100, false, 10)).toMatchObject({ top: 8, maxHeight: 0 });
  });

  test('a submenu never covers its row, and stays inside the margins', () => {
    for (const rtl of [false, true])
      for (const viewportWidth of [320, 390, 430, 480, 540, 600, 768, 1440])
        for (const viewportHeight of [120, 200, 330, 844])
          for (const height of [40, 106, 500])
            for (let top = 8; top + 32 <= viewportHeight - 8; top += 16)
              for (const left of [13, 60, viewportWidth - 261]) {
                const anchor = box(left, left + 248, top, top + 32);
                const width = 240;
                const view = { viewportWidth, viewportHeight };
                const at = menuPanelPlacement({
                  submenu: true,
                  rtl,
                  anchor,
                  width,
                  height,
                  ...view,
                });
                const bottom = at.top + Math.min(height, at.maxHeight);
                const beside = at.left >= anchor.right || at.left + width <= anchor.left;
                const apart = at.top >= anchor.bottom || bottom <= anchor.top;
                const inside =
                  at.left >= 8 &&
                  at.left + width <= viewportWidth - 8 &&
                  at.top >= 8 &&
                  bottom <= viewportHeight - 8;
                if (!((beside || apart) && inside))
                  throw new Error(JSON.stringify({ anchor, height, rtl, ...view, at }));
              }
  });
});

describe('placeMenuPanel', () => {
  test('a submenu of a panel that scrolls stands against the viewport and follows its row', () => {
    const win = new Window({ width: 800, height: 400 });
    const doc = win.document as unknown as Document;
    const outer = doc.createElement('div');
    outer.className = 'xlsx-menu-panel';
    outer.setAttribute('data-scrolls', '');
    const sub = doc.createElement('div');
    const row = doc.createElement('button');
    row.setAttribute('aria-haspopup', 'menu');
    const panel = doc.createElement('div');
    sub.append(row, panel);
    outer.append(sub);
    doc.body.append(outer);
    let rowTop = 100;
    const rect = (top: number) =>
      ({ left: 100, right: 300, top, bottom: top + 30, width: 200, height: 30 }) as DOMRect;
    row.getBoundingClientRect = () => rect(rowTop);
    sub.getBoundingClientRect = () => rect(rowTop);
    // The panel box follows the inline place: no transformed host here.
    panel.getBoundingClientRect = () => rect(parseFloat(panel.style.top) || 0);
    Object.defineProperty(panel, 'offsetWidth', { value: 150 });
    Object.defineProperty(panel, 'offsetHeight', { value: 100 });
    const stop = placeMenuPanel(panel, { submenu: true });
    expect(panel.style.position).toBe('fixed');
    expect(panel.style.top).toBe('95px');
    rowTop = 60;
    outer.dispatchEvent(new win.Event('scroll') as unknown as Event);
    expect(panel.style.top).toBe('55px');
    stop();
    expect(panel.style.top).toBe('');
    rowTop = 20;
    outer.dispatchEvent(new win.Event('scroll') as unknown as Event);
    expect(panel.style.top).toBe('');
  });

  test('a submenu that scrolls takes its whole height again when the window grows', () => {
    const win = new Window({ width: 320, height: 200 });
    const doc = win.document as unknown as Document;
    const sub = doc.createElement('div');
    const row = doc.createElement('button');
    row.setAttribute('aria-haspopup', 'menu');
    const panel = doc.createElement('div');
    sub.append(row, panel);
    doc.body.append(sub);
    row.getBoundingClientRect = () => ({ left: 13, right: 307, top: 100, bottom: 132 }) as DOMRect;
    sub.getBoundingClientRect = () => ({ left: 0, top: 0 }) as DOMRect;
    const content = 150;
    const height = () => Math.min(content, parseFloat(panel.style.maxHeight || '1000'));
    Object.defineProperties(panel, {
      offsetWidth: { value: 240 },
      offsetHeight: { get: height },
      clientHeight: { get: height },
      scrollHeight: { value: content },
    });
    const stop = placeMenuPanel(panel, { submenu: true });
    // 92 px above the row and 60 px below it.
    expect([panel.style.top, panel.style.maxHeight]).toEqual(['8px', '92px']);
    expect(panel.hasAttribute('data-scrolls')).toBe(true);
    Object.defineProperty(win, 'innerHeight', { value: 600 });
    win.dispatchEvent(new win.Event('resize'));
    expect([panel.style.top, panel.style.maxHeight]).toEqual(['132px', '460px']);
    expect(panel.hasAttribute('data-scrolls')).toBe(false);
    stop();
  });

  test('a nested submenu follows its row when an outer panel scrolls', () => {
    const win = new Window({ width: 800, height: 400 });
    const doc = win.document as unknown as Document;
    let top = 100;
    const level = (parent: HTMLElement) => {
      const [sub, row, panel] = [0, 1, 2].map(() => doc.createElement('div'));
      row!.setAttribute('aria-haspopup', 'menu');
      row!.getBoundingClientRect = () =>
        ({ left: 100, right: 300, top, bottom: top + 30 }) as DOMRect;
      panel!.className = 'xlsx-menu-panel';
      sub!.append(row!, panel!);
      parent.append(sub!);
      return panel!;
    };
    const outer = doc.createElement('div');
    outer.className = 'xlsx-menu-panel';
    doc.body.append(outer);
    const nested = level(level(outer));
    const stop = placeMenuPanel(nested, { submenu: true });
    expect(nested.style.top).toBe('95px');
    top = 60;
    outer.dispatchEvent(new win.Event('scroll') as unknown as Event);
    expect(nested.style.top).toBe('55px');
    stop();
    outer.dispatchEvent(new win.Event('scroll') as unknown as Event);
    expect(nested.style.top).toBe('');
  });

  test('a panel shows one submenu at a time, and a submenu closes with its panel', () => {
    const doc = new Window().document as unknown as Document;
    const log: string[] = [];
    /** A submenu inside `parent`, with the function that places its panel. */
    const submenu = (parent: HTMLElement, name: string) => {
      const row = doc.createElement('div');
      const panel = doc.createElement('div');
      panel.className = 'xlsx-menu-panel';
      row.append(panel);
      parent.append(row);
      let stop = (): void => {};
      const hide = (): void => {
        log.push(name);
        panel.hidden = true;
        stop();
      };
      return {
        panel,
        hide,
        show: () => {
          panel.hidden = false;
          stop = placeMenuPanel(panel, { submenu: true, close: hide });
        },
      };
    };
    const menu = doc.createElement('div');
    menu.className = 'xlsx-menu-panel';
    doc.body.append(menu);
    const first = submenu(menu, 'first');
    const second = submenu(menu, 'second');
    const nested = submenu(second.panel, 'nested');
    first.show();
    expect(log).toEqual([]);
    second.show();
    expect(log).toEqual(['first']);
    // A nested submenu is in another panel: both stay open.
    nested.show();
    expect(log).toEqual(['first']);
    first.show();
    expect(log).toEqual(['first', 'second', 'nested']);
    // A submenu that closed is forgotten: the next one closes nothing.
    first.hide();
    log.length = 0;
    second.show();
    expect(log).toEqual([]);
  });
});
