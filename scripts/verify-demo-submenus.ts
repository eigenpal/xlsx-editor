// The submenus of the menu bar, and a press on the top bar around it, with real input and layout,
// in both demos (`examples/vite` and `examples/vue`), each on a left-to-right and a right-to-left
// host page (`dir="rtl"` on the root element), on pages of their own.
//
// - Mouse: hover opens Edit > Clear, the first press keeps it open, and the next press closes it.
//   A pointer that moves 1 pixel at a time from the row to the panel and back keeps it open, also
//   in a menu that scrolls on a short window. The gap at the height of the next row is not the
//   submenu's, and the next row closes it.
// - Keyboard: a key moves the focus into a submenu that hover opened. When the pointer leaves, the
//   focus moves to its row. Escape then gives the keyboard back to the grid, and to an open cell
//   edit, which takes the next typed text.
// - "More menus", in a narrow window: the pointer over another submenu closes the first one, and
//   the focus stays in the menu.
// - Touch: a tap opens a submenu, the next tap closes it, and a tap on another submenu of the same
//   menu closes the first one, also in "More menus" at two widths. The browser sends its own mouse
//   events after each tap.
// - Windows from phone width to desktop width, tall and short, with a touch and with a mouse: two
//   presses at the middle of Edit > Clear run no command, and the cell keeps its value. A press on
//   Clear contents then clears it, and Edit > Undo gives it back. A slow pointer crosses from the
//   row to the submenu above or below it. An open submenu stays off its row through a resize and
//   a scroll of its menu.
// - Top bar: a press or a tap on its empty space leaves the keyboard in the open cell edit, the
//   formula bar, and the grid, also in view only. The next key and Escape then act there. A press
//   beside the workbook name still ends the edit of the name (`examples/vite/src/top-bar-press.ts`).
//
// The event rules in a simulated DOM are in `submenu.test.tsx` and `submenu.test.ts`.

import type { Browser, Locator, Page } from '@playwright/test';
import { join } from 'node:path';
import { createServer } from 'vite';
import { showsSheet } from './verify-demo-browser.ts';

const VUE_DEMO = join(import.meta.dir, '..', 'examples/vue');
/** The cell that the steps select. Only `verifyPressTwice` changes it, and undoes the change. */
const CELL = 'B4';
/** The windows of `verifyPressTwice`. The narrow ones have no room beside the menu. */
const WINDOWS: readonly (readonly [width: number, height: number])[] = [
  ...[320, 390, 430, 480, 540, 600, 1440].map((width) => [width, 844] as const),
  ...[320, 540].flatMap((width) => [330, 260].map((height) => [width, height] as const)),
];
/** The windows on a right-to-left page: the placement swaps the sides, and its rules stay. */
const RTL_WINDOWS: typeof WINDOWS = [
  [320, 844],
  [600, 844],
  [540, 260],
];
const KEPT = 'keep';
const NEXT_CELL = 'B5';

function check(ok: boolean, problem: string): void {
  if (!ok) throw new Error(problem);
}

interface Submenu {
  /** The row that opens the submenu. */
  readonly row: Locator;
  readonly panel: Locator;
}

/** The submenu of an open menu that holds the row of `slot`. */
function submenuOf(page: Page, slot: string): Submenu {
  const wrapper = page
    .locator('.xlsx-menubar .xlsx-menu-sub')
    .filter({ has: page.locator(`[data-slot="${slot}"]`) })
    .last();
  return {
    row: wrapper.locator(':scope > [role="menuitem"]'),
    panel: wrapper.locator(':scope > [role="menu"]'),
  };
}

const isOpen = async ({ row, panel }: Submenu): Promise<boolean> =>
  (await row.getAttribute('aria-expanded')) === 'true' && (await panel.isVisible());

/** Two frames: the input is handled, and the engine has moved the focus off a hidden element. */
const settle = (page: Page) =>
  page.evaluate(async () => {
    for (let i = 0; i < 2; i += 1) await new Promise((done) => requestAnimationFrame(done));
  });

const hasFocus = (el: Locator) => el.evaluate((node) => node === document.activeElement);
const holdsFocus = (el: Locator) => el.evaluate((node) => node.contains(document.activeElement));

const middle = async (el: Locator) => {
  const box = (await el.boundingBox())!;
  return { x: Math.round(box.x + box.width / 2), y: Math.round(box.y + box.height / 2), box };
};

const nameBoxOf = (page: Page) => page.locator('input.xlsx-name-box');

/** Select `CELL` from the name box. */
async function selectCell(page: Page): Promise<void> {
  await nameBoxOf(page).fill(CELL);
  await page.keyboard.press('Enter');
}

/** Focus `row` with ArrowDown, from wherever the keyboard is. */
async function walkTo(page: Page, row: Locator): Promise<void> {
  for (let i = 0; i < 14 && !(await hasFocus(row)); i += 1) await page.keyboard.press('ArrowDown');
  check(await hasFocus(row), 'ArrowDown did not reach the submenu row');
}

/** Move the pointer from the row into the panel and back, 1 pixel at a time. */
async function crossSlowly(page: Page, sub: Submenu, where: string): Promise<void> {
  const row = await middle(sub.row);
  const panel = (await sub.panel.boundingBox())!;
  const toEnd = panel.x > row.box.x;
  const from = toEnd ? row.box.x + row.box.width - 6 : row.box.x + 6;
  const to = toEnd ? panel.x + 6 : panel.x + panel.width - 6;
  const by = toEnd ? 1 : -1;
  const path: number[] = [];
  for (let x = Math.round(from); toEnd ? x <= to : x >= to; x += by) path.push(x);
  check(path.length > 12, `${where}: the row and its panel overlap, so there is no gap to cross`);
  for (const x of [...path, ...[...path].reverse()]) {
    await page.mouse.move(x, row.y);
    check(await isOpen(sub), `${where}: the submenu closed with a slow pointer at x ${x}`);
  }
}

async function verifyMouseAndKeys(page: Page, rtl: boolean): Promise<void> {
  const edit = page.locator('.xlsx-menubar [data-menu="edit"] > [role="menuitem"]');
  const clear = submenuOf(page, 'clear.contents');
  const inKey = rtl ? 'ArrowLeft' : 'ArrowRight';
  await selectCell(page);

  // Hover and presses.
  await edit.click();
  const at = await middle(clear.row);
  await page.mouse.move(at.x, at.y);
  check(await isOpen(clear), 'hover did not open the submenu');
  await page.mouse.click(at.x, at.y);
  check(await isOpen(clear), 'the first press after hover closed the submenu');
  await page.mouse.click(at.x, at.y);
  check(!(await isOpen(clear)), 'the second press left the submenu open');
  await page.mouse.click(at.x, at.y);
  check(await isOpen(clear), 'a press did not open the submenu again');
  await crossSlowly(page, clear, 'a menu with room');

  // The gap beside the next row, and the next row itself.
  const panel = (await clear.panel.boundingBox())!;
  const gapX = panel.x > at.box.x ? at.box.x + at.box.width + 2 : at.box.x - 2;
  const nextY = at.box.y + at.box.height * 1.5;
  await page.mouse.move(at.x, nextY);
  check(!(await isOpen(clear)), 'the submenu stayed open with the pointer on the next row');
  await page.mouse.move(at.x, at.y);
  check(await isOpen(clear), 'hover did not open the submenu again');
  const steals = await clear.row.evaluate(
    (row, [x, y]) => {
      const node = row.parentElement!;
      const menu = node.querySelector<HTMLElement>(':scope > [role="menu"]')!;
      const hit = document.elementFromPoint(x!, y!);
      return node.contains(hit) && !menu.contains(hit);
    },
    [gapX, nextY]
  );
  check(!steals, 'the submenu row takes the gap beside the next row');

  // The keyboard moves in, and the pointer leaves.
  await walkTo(page, clear.row);
  await page.keyboard.press(inKey);
  check(await holdsFocus(clear.panel), 'the arrow key did not move into the submenu');
  await page.mouse.move(at.x, nextY);
  await settle(page);
  check(!(await isOpen(clear)), 'the submenu stayed open after the pointer left');
  check(await hasFocus(clear.row), 'the focus did not move to the submenu row');
  await page.keyboard.press('Escape');
  await page.keyboard.press('ArrowDown');
  const now = await nameBoxOf(page).inputValue();
  check(now === NEXT_CELL, `after Escape, ArrowDown went to ${now}, not ${NEXT_CELL}`);

  // The same with an open cell edit.
  await selectCell(page);
  const content = page.locator('.xlsx-cell-editor');
  await page.keyboard.type('draft');
  await edit.click();
  await page.mouse.move(at.x, at.y);
  await walkTo(page, clear.row);
  await page.keyboard.press(inKey);
  check(await holdsFocus(clear.panel), 'with a cell edit, the key did not move into the submenu');
  await page.mouse.move(at.x, nextY);
  await settle(page);
  await page.keyboard.press('Escape');
  await page.keyboard.type('XY');
  const text = await content.evaluate(
    (el) => (el as HTMLTextAreaElement).value ?? el.textContent ?? ''
  );
  check(text === 'draftXY', `the cell edit holds "${text}", not "draftXY"`);
  await page.keyboard.press('Escape');
}

/** The middle of the widest empty space of the top bar, where no other element is. */
async function emptyTopBar(page: Page): Promise<{ x: number; y: number }> {
  const at = await page.locator('.demo-topbar').evaluate((bar) => {
    const box = bar.getBoundingClientRect();
    const y = Math.round(box.y + box.height / 2);
    let best = { from: 0, width: 0 };
    let from: number | null = null;
    for (let x = Math.ceil(box.left); x <= box.right; x += 1) {
      if (document.elementFromPoint(x, y) === bar) from ??= x;
      else if (from !== null) {
        if (x - from > best.width) best = { from, width: x - from };
        from = null;
      }
    }
    return { x: Math.round(best.from + best.width / 2), y, width: best.width };
  });
  check(at.width > 40, `the widest empty space of the top bar is ${at.width} pixels`);
  return at;
}

/** A press on the empty space of the top bar leaves the keyboard where the user types. */
async function verifyTopBarPress(page: Page, touch: boolean): Promise<void> {
  const editor = page.locator('.xlsx-cell-editor');
  const grid = page.locator('.xlsx-scroller').first();
  const content = page.getByLabel('Cell content');
  const name = page.getByLabel('Workbook name');
  const viewOnly = page.getByRole('checkbox', { name: 'View only' });
  const { x, y } = await emptyTopBar(page);
  const press = async () => {
    if (touch) await page.touchscreen.tap(x, y);
    else await page.mouse.click(x, y);
    // The mouse events that follow a tap have come after this time.
    await page.waitForTimeout(touch ? 150 : 0);
    await settle(page);
  };
  /** The grid has the keyboard after a press: ArrowDown goes to the next cell. */
  const movesOn = async (when: string) => {
    await selectCell(page);
    await grid.focus();
    await press();
    await page.keyboard.press('ArrowDown');
    const now = await nameBoxOf(page).inputValue();
    check(now === NEXT_CELL, `${when}, after a top bar press, ArrowDown went to ${now}`);
  };

  await selectCell(page);
  await grid.focus();
  const was = await content.inputValue();
  await page.keyboard.type('=SUM(L11');
  await press();
  check(await hasFocus(editor), 'a top bar press took the keyboard from the cell edit');
  await page.keyboard.type(')');
  const typed = await editor.inputValue();
  check(typed === '=SUM(L11)', `after a top bar press, the cell edit holds "${typed}"`);
  await press();
  await page.keyboard.press('Escape');
  check(!(await editor.isVisible()), 'after a top bar press, Escape left the cell edit open');
  check((await content.inputValue()) === was, 'after a top bar press, Escape kept the typed text');
  await movesOn('in the grid');

  await selectCell(page);
  await content.click();
  await content.fill('=1+');
  await press();
  check(await hasFocus(content), 'a top bar press took the keyboard from the formula bar');
  await page.keyboard.type('2');
  const inBar = await content.inputValue();
  check(inBar === '=1+2', `after a top bar press, the formula bar holds "${inBar}"`);
  await page.keyboard.press('Escape');
  check((await content.inputValue()) === was, 'Escape in the formula bar kept the typed text');

  await viewOnly.check({ force: true });
  await movesOn('in view only');
  await viewOnly.uncheck({ force: true });

  await name.click();
  await press();
  check(!(await hasFocus(name)), 'a top bar press left the keyboard in the workbook name');
}

/** A menu that scrolls on a short window: its submenu stands against the window. */
async function verifyShortWindow(page: Page): Promise<void> {
  const clear = submenuOf(page, 'clear.contents');
  await page.setViewportSize({ width: 1440, height: 330 });
  await page.locator('.xlsx-menubar [data-menu="edit"] > [role="menuitem"]').click();
  const menu = page.locator('.xlsx-menubar [data-menu="edit"] > [role="menu"]');
  check((await menu.getAttribute('data-scrolls')) !== null, 'the menu does not scroll');
  await clear.row.scrollIntoViewIfNeeded();
  const at = await middle(clear.row);
  await page.mouse.move(at.x, at.y);
  check(await isOpen(clear), 'in a menu that scrolls, hover did not open the submenu');
  const sideways = await menu.evaluate((el) => el.scrollWidth > el.clientWidth);
  check(!sideways, 'the open submenu makes its menu scroll sideways');
  await crossSlowly(page, clear, 'a menu that scrolls');
  await page.keyboard.press('Escape');
}

/** "More menus": each menu that does not fit is a submenu, beside other submenus. */
async function verifyMoreMenus(page: Page, rtl: boolean): Promise<void> {
  await page.setViewportSize({ width: 380, height: 800 });
  const more = page.locator('[data-menu-more] > [role="menuitem"]');
  await more.click();
  const view = submenuOf(page, 'view.zoomIn');
  const insert = submenuOf(page, 'sheet.add');
  await walkTo(page, view.row);
  await page.keyboard.press(rtl ? 'ArrowLeft' : 'ArrowRight');
  check(await holdsFocus(view.panel), 'the arrow key did not move into a menu of "More menus"');
  const at = await middle(insert.row);
  // The narrow window has no room beside the menu, so the open panel can cover the other row.
  const covered = await insert.row.evaluate(
    (node, [x, y]) => !node.contains(document.elementFromPoint(x!, y!)),
    [at.x, at.y]
  );
  const x = covered ? await uncoveredX(insert.row, at.y) : at.x;
  await page.mouse.move(x, at.y);
  await settle(page);
  check(await isOpen(insert), 'hover did not open the other menu');
  check(!(await isOpen(view)), 'two menus of "More menus" are open');
  check(await hasFocus(view.row), 'the focus left the menu when another submenu opened');
  await page.keyboard.press('Escape');
}

/** An x inside `row` at `y` that no other element covers. */
async function uncoveredX(row: Locator, y: number): Promise<number> {
  const x = await row.evaluate((node, atY) => {
    const box = node.getBoundingClientRect();
    for (let px = Math.ceil(box.left) + 1; px < box.right - 1; px += 1)
      if (node.contains(document.elementFromPoint(px, atY))) return px;
    return null;
  }, y);
  if (x === null) throw new Error('the open submenu covers the whole row of the other one');
  return x;
}

async function verifyTouch(page: Page): Promise<void> {
  const tap = async (row: Locator) => {
    const at = await middle(row);
    const covered = await row.evaluate(
      (node, [x, y]) => !node.contains(document.elementFromPoint(x!, y!)),
      [at.x, at.y]
    );
    await page.touchscreen.tap(covered ? await uncoveredX(row, at.y) : at.x, at.y);
    // The mouse events that follow a tap have come after this time.
    await page.waitForTimeout(150);
  };
  await tap(page.locator('.xlsx-menubar [data-menu="edit"] > [role="menuitem"]'));
  const clear = submenuOf(page, 'clear.contents');
  for (const shows of [true, false, true]) {
    await tap(clear.row);
    check((await isOpen(clear)) === shows, `a tap did not ${shows ? 'open' : 'close'} the submenu`);
  }
  await page.keyboard.press('Escape');
  const more = page.locator('[data-menu-more] > [role="menuitem"]');
  const view = submenuOf(page, 'view.zoomIn');
  const insert = submenuOf(page, 'sheet.add');
  // The bar moves its menus into "More menus" after a resize, and "More menus" moves with them. A
  // tap before that lands on the menu that takes its place. So each width starts from a bar that
  // shows every menu, and the first tap waits until View, and Insert after it, left the bar.
  for (const width of [700, 380]) {
    const where = `"More menus" at ${width}`;
    await page.setViewportSize({ width: 1440, height: 800 });
    await more.waitFor({ state: 'detached' });
    await page.setViewportSize({ width, height: 800 });
    await page
      .locator('.xlsx-menubar [role="menubar"] > [data-menu="view"]')
      .waitFor({ state: 'detached' });
    await tap(more);
    check((await more.getAttribute('aria-expanded')) === 'true', `a tap did not open ${where}`);
    await tap(view.row);
    check(await isOpen(view), `a tap did not open a menu of ${where}`);
    await tap(insert.row);
    check(await isOpen(insert), `a tap did not open the other menu of ${where}`);
    check(!(await isOpen(view)), `after a tap, two menus of ${where} are open`);
    await page.keyboard.press('Escape');
  }
}

/** The text of `panel` rows that the point is on, or null when the point is on no row of it. */
const commandAt = (panel: Locator, x: number, y: number) =>
  panel.evaluate(
    (node, at) => {
      const hit = document.elementFromPoint(at[0]!, at[1]!);
      return node.contains(hit) ? (hit?.closest('[role="menuitem"]')?.textContent ?? '') : null;
    },
    [x, y]
  );

/**
 * A submenu that a tap opened stays open and off its row when the window changes its size and its
 * menu scrolls. A touch only: a mouse that stays where it was can leave the row.
 */
async function verifyOpenThroughResize(page: Page): Promise<void> {
  const edit = page.locator('.xlsx-menubar [data-menu="edit"] > [role="menuitem"]');
  const menu = page.locator('.xlsx-menubar [data-menu="edit"] > [role="menu"]');
  const clear = submenuOf(page, 'clear.contents');
  await page.setViewportSize({ width: 1440, height: 844 });
  await edit.tap();
  await clear.row.tap();
  // The mouse events that follow a tap have come after this time.
  await page.waitForTimeout(150);
  for (const [width, height, scrolled] of [
    [390, 844, 0],
    [390, 260, 60],
    [390, 260, 120],
    [390, 200, 120],
    [390, 844, 0],
    [1440, 844, 0],
  ] as const) {
    const where = `an open submenu at ${width} by ${height}, scrolled by ${scrolled}`;
    await page.setViewportSize({ width, height });
    await menu.evaluate((el, top) => (el.scrollTop = top), scrolled);
    await settle(page);
    const [row, panel] = [(await clear.row.boundingBox())!, await clear.panel.boundingBox()];
    check(panel !== null, `${where}: the submenu closed`);
    checkOffRow(row, panel!, where);
  }
  await page.keyboard.press('Escape');
}

type Box = NonNullable<Awaited<ReturnType<Locator['boundingBox']>>>;

/** The panel covers no part of its row. Returns whether it stands beside the row. */
function checkOffRow(row: Box, panel: Box, where: string): boolean {
  const beside = panel.x >= row.x + row.width || panel.x + panel.width <= row.x;
  // The borders can share part of a pixel.
  const apart = panel.y >= row.y + row.height - 1 || panel.y + panel.height <= row.y + 1;
  check(beside || apart, `${where}: the submenu covers its row`);
  return beside;
}

/** Two presses at one point of a submenu row, at each window size, run no command. */
async function verifyPressTwice(page: Page, rtl: boolean, touch: boolean): Promise<void> {
  const edit = page.locator('.xlsx-menubar [data-menu="edit"] > [role="menuitem"]');
  const menu = page.locator('.xlsx-menubar [data-menu="edit"] > [role="menu"]');
  const content = page.getByLabel('Cell content');
  const clear = submenuOf(page, 'clear.contents');
  const press = async (x: number, y: number) => {
    if (touch) await page.touchscreen.tap(x, y);
    else await page.mouse.click(x, y);
    // The mouse events that follow a tap have come after this time.
    await page.waitForTimeout(touch ? 150 : 0);
    await settle(page);
  };
  const pressOn = async (el: Locator) => {
    await el.scrollIntoViewIfNeeded();
    const at = await middle(el);
    await press(at.x, at.y);
  };
  await selectCell(page);
  await page.keyboard.type(KEPT);
  await page.keyboard.press('Enter');
  for (const [width, height] of rtl ? RTL_WINDOWS : WINDOWS) {
    const where = `${width} by ${height}`;
    await page.setViewportSize({ width, height });
    await selectCell(page);
    const holds = async (text: string, after: string) => {
      const now = await content.inputValue();
      check(now === text, `${where}: after ${after}, the cell holds "${now}", not "${text}"`);
    };
    await holds(KEPT, 'the start');
    await pressOn(edit);
    await clear.row.scrollIntoViewIfNeeded();
    const at = await middle(clear.row);
    if (!touch) {
      await page.mouse.move(at.x, at.y);
      check(await isOpen(clear), `${where}: hover did not open the submenu`);
    }
    await press(at.x, at.y);
    check(await menu.isVisible(), `${where}: the first press ran a command and closed the menu`);
    check(await isOpen(clear), `${where}: the first press did not keep the submenu open`);
    const panel = (await clear.panel.boundingBox())!;
    const { box } = at;
    const beside = checkOffRow(box, panel, where);
    check(
      panel.x >= 0 &&
        panel.x + panel.width <= width &&
        panel.y >= 0 &&
        panel.y + panel.height <= height,
      `${where}: the submenu leaves the window`
    );
    if (!touch && !beside) {
      // Straight from the row into the submenu and back, 1 pixel at a time.
      const step = panel.y < box.y ? -1 : 1;
      const far = step < 0 ? box.y - 12 : box.y + box.height + 12;
      const path: number[] = [];
      for (let y = at.y; step < 0 ? y >= far : y <= far; y += step) path.push(y);
      const [first, last] = [panel.x + 12, panel.x + panel.width - 12].map(Math.round);
      const x = Math.max(first!, Math.min(at.x, last!));
      for (const y of [...path, ...[...path].reverse()]) {
        await page.mouse.move(x, y);
        check(await isOpen(clear), `${where}: the submenu closed with a slow pointer at y ${y}`);
      }
    }
    await press(at.x, at.y);
    check(!(await isOpen(clear)), `${where}: the second press left the submenu open`);
    check(await menu.isVisible(), `${where}: the second press closed the menu`);
    await holds(KEPT, 'two presses on the submenu row');

    // An explicit press on the command, and Undo.
    await press(at.x, at.y);
    const command = clear.panel.locator('[data-slot="clear.contents"]');
    await command.scrollIntoViewIfNeeded();
    const to = await middle(command);
    check(
      (await commandAt(clear.panel, to.x, to.y))?.includes('Clear contents') === true,
      `${where}: the Clear contents command does not show`
    );
    await press(to.x, to.y);
    check(!(await menu.isVisible()), `${where}: Clear contents left the menu open`);
    await holds('', 'a press on Clear contents');
    await pressOn(edit);
    await pressOn(menu.locator('[data-slot="history.undo"]'));
    await holds(KEPT, 'Undo');
  }
  if (touch) await verifyOpenThroughResize(page);
}

type PageCheck = (page: Page, rtl: boolean, touch: boolean) => Promise<void>;

/** Runs `run` on the demo at `url`, with a mouse and with a touch, in both directions. */
async function verifyDemo(
  browser: Browser,
  url: string,
  name: string,
  watch: (page: Page) => void,
  adopt: (page: Page, close: () => Promise<void>) => void,
  sheet: string,
  run: PageCheck
): Promise<void> {
  for (const rtl of [false, true])
    for (const touch of [false, true]) {
      const context = await browser.newContext({
        viewport: { width: 1440, height: 900 },
        hasTouch: touch,
      });
      const page = await context.newPage();
      adopt(page, () => context.close());
      watch(page);
      if (rtl)
        // Before the app mounts, as a host page has it: the menu bar reads its direction then.
        await page.addInitScript(() => {
          new MutationObserver((_, observer) => {
            if (!document.documentElement) return;
            document.documentElement.setAttribute('dir', 'rtl');
            observer.disconnect();
          }).observe(document, { childList: true });
        });
      await page.goto(url);
      if (!(await showsSheet(page, sheet))) throw new Error(`${name}: the sample did not open`);
      try {
        await run(page, rtl, touch);
      } catch (cause) {
        const where = `${name}, ${rtl ? 'right to left' : 'left to right'}`;
        throw new Error(`${where}: ${(cause as Error).message}`, { cause });
      }
      await context.close();
    }
}

/**
 * Runs `run` in the first demo at `url` and in the second demo, which gets a server for this step,
 * on `vuePort` or the next free port. `adopt` gives each page to the runner, which takes its
 * screenshot on a failure and then closes it.
 */
async function inBothDemos(
  browser: Browser,
  url: string,
  watch: (page: Page) => void,
  adopt: (page: Page, close: () => Promise<void>) => void,
  sheet: string,
  vuePort: number,
  run: PageCheck
): Promise<void> {
  await verifyDemo(browser, url, 'first demo', watch, adopt, sheet, run);
  const server = await createServer({
    configFile: join(VUE_DEMO, 'vite.config.ts'),
    root: VUE_DEMO,
    server: { host: '127.0.0.1', port: vuePort, strictPort: false },
    logLevel: 'error',
  });
  try {
    await server.listen();
    const vueUrl = server.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vuePort}/`;
    await verifyDemo(browser, vueUrl, 'second demo', watch, adopt, sheet, run);
  } finally {
    await server.close();
  }
}

/** The top bar press, and the hover, key, and tap checks of the submenus. `url` is the first demo. */
export async function verifySubmenus(
  browser: Browser,
  url: string,
  watch: (page: Page) => void,
  adopt: (page: Page, close: () => Promise<void>) => void,
  sheet: string,
  vuePort = 5298
): Promise<string> {
  await inBothDemos(browser, url, watch, adopt, sheet, vuePort, async (page, rtl, touch) => {
    await verifyTopBarPress(page, touch);
    if (touch) return verifyTouch(page);
    await verifyMouseAndKeys(page, rtl);
    await verifyShortWindow(page);
    await verifyMoreMenus(page, rtl);
  });
  return (
    'in both demos and both directions, a slow pointer crosses to a submenu, a press after hover ' +
    'and a tap keep it open, the keyboard stays in the menu when the pointer leaves, and a press ' +
    'on the empty top bar leaves the keyboard in the cell edit, the formula bar, and the grid'
  );
}

/** Two presses on a submenu row at each size (`verifyPressTwice`). `url` is the first demo. */
export async function verifySubmenuPresses(
  browser: Browser,
  url: string,
  watch: (page: Page) => void,
  adopt: (page: Page, close: () => Promise<void>) => void,
  sheet: string,
  vuePort = 5298
): Promise<string> {
  await inBothDemos(browser, url, watch, adopt, sheet, vuePort, verifyPressTwice);
  return (
    'in both demos and both directions, from phone width to desktop width, two presses on ' +
    'Edit > Clear change no cell, and Clear contents and Undo do'
  );
}
