// A double-click on the grid in both demos, in each engine, with real mouse input. The first
// press of a double-click selects the cell, the second press selects it again, and the grid
// paints after each one while the button is down. A browser sends no `dblclick` when a paint
// takes the pressed canvas out of the document, so each double-click here holds both presses
// until the paint ran. No wait is a fixed time, and no event is synthetic.
// `double-click-canvas.test.ts` and `double-press.test.ts` in `packages/core` hold the same rules
// with no browser.
//
// A user enters invoices on a page of its own for each demo:
//
// - A double-click on another cell, and on the active cell, opens the cell editor with the whole
//   text of that cell. Text that the user adds commits, and undo takes it back.
// - A double-click on another cell while an edit is open commits that edit first.
// - A click and then a quick drag from the same cell selects the range, opens no editor, and
//   Delete clears the range. A drag that comes back to its cell, a double-click with Shift, and
//   quick clicks on each side of a cell border open no editor either. Each case also checks that
//   the browser sent `dblclick`.
// - A press that commits an open edit can move the grid: the page takes room above it, or a text
//   with a line break makes a row taller. A double-click then still edits the cell of its first
//   press, at each window width, and the cell that came under the pointer keeps its value. Later,
//   one click there selects that cell. A third click selects the whole text of the first cell.
// - The notice of results that wait for a calculation has its room under the grid, so a double-click
//   in the last row stays on its cell. In a layout of a host that keeps no room for it, the notice
//   comes over the last row. A second click there is on the notice, and still edits the cell of the
//   first press. A third click selects its whole text. A new series of clicks on the notice selects
//   the text of the notice, and edits no cell.
// - A drag whose press commits an open edit selects the cells that show under the pointer: the
//   notice moves no cell, and Delete clears the selected payments only.
//   When the press makes a row above taller, a drag to the side stays on the pressed row.
// - A formula takes the same presses after a refused commit, in the cell editor and in the formula
//   bar: a drag to the side stays on its row, a double-click picks one cell once, and a refused
//   press keeps the keyboard in the formula, also where its message covers the cell.
// - A touch screen gives the same cells. A finger covers more than one point, so the browser can
//   send a tap on a cell to the open cell editor beside it. A double tap on each cell around the
//   editor still commits the draft and edits the tapped cell. After a refused commit, the draft
//   keeps its text and the keyboard. A double tap in the editor selects a word of its text.
// - After a scroll, and at another zoom, a double-click edits the cell under the pointer.
// - A double-click on a column edge fits the column, and one on a heading opens no editor. A drag
//   of the edge still changes the width.
// - On a protected sheet (`x:sheetProtection/@sheet`, `CT_SheetProtection`, ECMA-376 Part 1,
//   18.3.1.85), and in view only, a double-click selects the cell and changes no value.

import type { Browser, Page } from '@playwright/test';
import { join } from 'node:path';
import { createServer } from 'vite';
import { buildXlsx, c, row } from './fixtures/builder.ts';
import { goTo, showsSheet, WAIT_MS } from './verify-demo-browser.ts';

const VUE_DEMO = join(import.meta.dir, '../examples/vue');
const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const ROWS = 300;
const HEADER = row(1, [c('A1', 'Invoice'), c('B1', 'Customer'), c('C1', 'Net')]);
/** The text of column A and B at a 1-based row. */
const invoice = (r: number) => `INV-${1000 + r}`;
const customer = (r: number) => `Customer number ${r}`;
const invoices = (rows: number) =>
  HEADER +
  Array.from({ length: rows - 1 }, (_, i) => i + 2)
    .map((r) => row(r, [c(`A${r}`, invoice(r)), c(`B${r}`, customer(r)), c(`C${r}`, 100 + r)]))
    .join('');
/** A balance with a formula (`x:f`, `CT_CellFormula`, 18.3.1.40), whose result an edit makes old. */
const LEDGER =
  row(1, [c('A1', 'Payment'), c('B1', 'Amount')]) +
  Array.from({ length: 18 }, (_, i) => i + 2)
    .map((r) => row(r, [c(`A${r}`, `PAY-${r}`), c(`B${r}`, 10 * r)]))
    .join('') +
  row(20, [c('A20', 'Balance'), '<c r="B20"><f>SUM(B2:B19)</f><v>1890</v></c>']);
const WORKBOOK = Buffer.from(
  buildXlsx({
    sheets: [
      { name: 'Invoices', headings: true, rows: invoices(ROWS) },
      { name: 'Ledger', headings: true, rows: LEDGER },
      {
        name: 'Locked',
        headings: true,
        rows: invoices(20),
        beforeMerges: '<sheetProtection sheet="1"/>',
      },
    ],
  })
);

/** A cell by its 0-based column and its 1-based row. */
interface Cell {
  readonly col: number;
  readonly row: number;
}
/** Waits until the paint that a step before it asked for ran: a paint takes the next frame. */
const paint = (page: Page) =>
  page.evaluate(async () => {
    for (let i = 0; i < 2; i += 1) await new Promise((done) => requestAnimationFrame(done));
  });

const refOf = ({ col, row: r }: Cell) => `${'ABC'[col]}${r}`;

/**
 * The page box of a painted heading (0-based index). One call of the page reads it, because each
 * paint makes new headings.
 */
async function headBox(page: Page, axis: 'col' | 'row', index: number) {
  await paint(page);
  const box = await page.evaluate(
    ([name, at]) => {
      const head = document.querySelector(`.xlsx-head[data-${name}="${at}"]`);
      return head ? (head.getBoundingClientRect().toJSON() as DOMRect) : null;
    },
    [axis, index] as const
  );
  if (!box) throw new Error(`the ${axis} heading ${index} is not in the window`);
  return box;
}

/** The page point of the middle of a painted cell, from its headings. */
async function middleOf(page: Page, cell: Cell): Promise<{ x: number; y: number }> {
  const across = await headBox(page, 'col', cell.col);
  const down = await headBox(page, 'row', cell.row - 1);
  return { x: across.x + across.width / 2, y: down.y + down.height / 2 };
}

/** The text of the open cell editor, or null when none is open. */
const editorText = (page: Page) =>
  page.evaluate(() => {
    const input = document.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor');
    return input && !input.hidden ? input.value : null;
  });

/** Double-clicks `cell`, with a paint between each press and its release. */
async function doubleClick(page: Page, cell: Cell): Promise<void> {
  const { x, y } = await middleOf(page, cell);
  await page.mouse.move(x, y);
  for (const clickCount of [1, 2]) {
    await page.mouse.down({ clickCount });
    await paint(page);
    await page.mouse.up({ clickCount });
  }
}

/** Double-clicks `cell`, and throws when the cell editor does not open with `text`. */
async function opens(page: Page, cell: Cell, text: string, when: string): Promise<void> {
  await doubleClick(page, cell);
  const shown = await editorText(page);
  if (shown === text) return;
  const got = shown === null ? 'opened no cell editor' : `opened the cell editor with "${shown}"`;
  throw new Error(`${when}, a double-click on ${refOf(cell)} ${got}, not "${text}"`);
}

/** Throws when the cell at `ref` does not hold `text`. The name box moves to it. */
async function holds(page: Page, ref: string, text: string, when: string): Promise<void> {
  const got = await goTo(page, ref);
  if (got !== text) throw new Error(`${when}, ${ref} holds "${got}", not "${text}"`);
}

const columnWidth = async (page: Page, col: number) =>
  Math.round((await headBox(page, 'col', col)).width);

/** Waits until the width of a column is not `was`, and returns the new width. */
async function newWidth(page: Page, col: number, was: number, what: string): Promise<number> {
  await page
    .waitForFunction(
      ([index, width]) => {
        const head = document.querySelector(`.xlsx-column-heads [data-col="${index}"]`);
        return head && Math.round(head.getBoundingClientRect().width) !== width;
      },
      [col, was],
      { timeout: WAIT_MS }
    )
    .catch(() => {
      throw new Error(`${what} kept the column at ${was} pixels`);
    });
  return columnWidth(page, col);
}

/** The edits of a user who enters invoices with double-clicks. */
async function verifyCells(page: Page): Promise<void> {
  const cell = { col: 1, row: 5 };
  await opens(page, cell, customer(5), 'at open');
  await page.keyboard.press('Escape');
  await opens(page, cell, customer(5), 'on the active cell');
  await page.keyboard.press('End');
  await page.keyboard.type(' paid');
  await opens(page, { col: 0, row: 8 }, invoice(8), 'with an open edit');
  await page.keyboard.press('Escape');
  await holds(page, 'B5', `${customer(5)} paid`, 'after the double-click on A8');
  await page.locator('.xlsx-scroller').first().focus();
  await page.keyboard.press('ControlOrMeta+z');
  await holds(page, 'B5', customer(5), 'after undo');
}

/** The number of `dblclick` events that the grid got since the last call. */
const doubleClicks = (page: Page) =>
  page
    .locator('.xlsx-stage')
    .first()
    .evaluate((stage) => {
      const n = Number(stage.getAttribute('data-verify-double') ?? NaN);
      stage.setAttribute('data-verify-double', '0');
      if (Number.isNaN(n))
        stage.addEventListener('dblclick', () => {
          const count = Number(stage.getAttribute('data-verify-double'));
          stage.setAttribute('data-verify-double', String(count + 1));
        });
      return n;
    });

/**
 * Two quick presses, each along the points of its path, that must open no editor. The browser
 * must send `dblclick` for them, or the case proves nothing.
 */
async function opensNone(
  page: Page,
  paths: readonly (readonly { x: number; y: number }[])[],
  selected: string,
  what: string
): Promise<void> {
  await doubleClicks(page);
  for (const [i, path] of paths.entries()) {
    const [from, ...rest] = path;
    await page.mouse.move(from!.x, from!.y);
    await page.mouse.down({ clickCount: i + 1 });
    await paint(page);
    for (const p of rest) {
      await page.mouse.move(p.x, p.y, { steps: 4 });
      await paint(page);
    }
    await page.mouse.up({ clickCount: i + 1 });
  }
  await paint(page);
  if ((await doubleClicks(page)) !== 1) throw new Error(`${what} sent no single dblclick`);
  const shown = await editorText(page);
  if (shown !== null) throw new Error(`${what} opened the cell editor with "${shown}"`);
  const got = await page.getByRole('textbox', { name: 'Cell reference' }).inputValue();
  if (got !== selected) throw new Error(`${what} selected ${got}, not ${selected}`);
}

/** Quick presses that select more than one cell, or two cells, open no editor. */
async function verifySelections(page: Page): Promise<void> {
  const b2 = await middleOf(page, { col: 1, row: 2 });
  const c4 = await middleOf(page, { col: 2, row: 4 });
  await opensNone(page, [[b2], [b2, c4]], 'B2:C4', 'a quick drag after a click');
  await page.keyboard.press('Delete');
  for (const ref of ['B2', 'C4']) await holds(page, ref, '', 'after Delete on the dragged range');
  await page.locator('.xlsx-scroller').first().focus();
  await page.keyboard.press('ControlOrMeta+z');
  await holds(page, 'B2', customer(2), 'after undo of the Delete');
  await holds(page, 'A1', 'Invoice', 'before the drag that comes back');
  await opensNone(page, [[b2], [b2, c4, b2]], 'B2', 'a drag that comes back to its cell');
  await holds(page, 'A1', 'Invoice', 'before the double-click with Shift');
  await page.keyboard.down('Shift');
  await opensNone(page, [[c4], [c4]], 'A1:C4', 'a double-click with Shift');
  await page.keyboard.up('Shift');
  const head = await headBox(page, 'col', 1);
  const border = head.x + head.width;
  const [left, right] = [border - 1, border + 1].map((x) => ({ x, y: b2.y }));
  await opensNone(page, [[left!], [right!]], 'C2', 'a quick click on each side of a cell border');
}

/** A column edge fits and drags, and a column heading opens no cell editor. */
async function verifyHeadings(page: Page): Promise<void> {
  const head = await headBox(page, 'col', 1);
  const y = head.y + head.height / 2;
  await page.mouse.dblclick(head.x + head.width / 2, y);
  if ((await editorText(page)) !== null) throw new Error('a column heading opened a cell editor');
  await page.mouse.dblclick(head.x + head.width - 1, y);
  const fitted = await newWidth(page, 1, Math.round(head.width), 'a double-click on its edge');
  const edge = head.x + fitted - 1;
  await page.mouse.move(edge, y);
  await page.mouse.down();
  await page.mouse.move(edge + 40, y, { steps: 4 });
  await page.mouse.up();
  const dragged = await newWidth(page, 1, fitted, 'a drag of its edge');
  if (Math.abs(dragged - fitted - 40) > 2)
    throw new Error(`a drag of 40 pixels took the column from ${fitted} to ${dragged} pixels`);
}

/** After a scroll and at another zoom, the cell under the pointer opens. */
async function verifyMovedGrid(page: Page): Promise<void> {
  const { x, y } = await middleOf(page, { col: 0, row: 6 });
  await page.mouse.move(x, y);
  await page.mouse.wheel(0, 2400);
  const rowHead = (r: number) => page.locator(`.xlsx-row-heads [data-row="${r - 1}"]`);
  await rowHead(125).waitFor({ timeout: WAIT_MS });
  await opens(page, { col: 0, row: 125 }, invoice(125), 'after a scroll');
  await page.keyboard.press('Escape');
  await goTo(page, 'A1');
  await rowHead(4).waitFor({ timeout: WAIT_MS });
  const was = await columnWidth(page, 0);
  await page.getByRole('button', { name: 'Zoom in', exact: true }).click();
  await newWidth(page, 0, was, 'the zoom');
  await opens(page, { col: 1, row: 4 }, customer(4), 'at another zoom');
  await page.keyboard.press('Escape');
}

/** A cell that cannot change keeps its value after a double-click and typed text. */
async function verifyKept(page: Page, cell: Cell, when: string): Promise<void> {
  await doubleClick(page, cell);
  await page.keyboard.type('9');
  await page.keyboard.press('Enter');
  await page.keyboard.press('Escape');
  if ((await editorText(page)) !== null) throw new Error(`${when}, the cell editor stays open`);
  await holds(page, refOf(cell), customer(cell.row), when);
}

/** Selects `ref`, and types `text` with no commit. A new line is Alt+Enter. */
async function draft(page: Page, ref: string, text: string): Promise<void> {
  await goTo(page, ref);
  await page.locator('.xlsx-scroller').first().focus();
  for (const [i, line] of text.split('\n').entries()) {
    if (i > 0) await page.keyboard.press('Alt+Enter');
    await page.keyboard.type(line);
  }
  await paint(page);
}

/** Opens the workbook, with no edit in it. */
async function openWorkbook(page: Page): Promise<void> {
  await page
    .locator('.demo-topbar input[type=file]')
    .first()
    .setInputFiles({ name: 'invoices.xlsx', mimeType: MIME, buffer: WORKBOOK });
  if (!(await showsSheet(page, 'Invoices'))) throw new Error('the invoices did not open');
}

/** Opens the workbook at the ledger. The first edit then shows the notice of old results. */
async function openLedger(page: Page): Promise<void> {
  await openWorkbook(page);
  await page.getByRole('tab', { name: 'Ledger', exact: true }).click();
  if (!(await showsSheet(page, 'Ledger'))) throw new Error('the ledger did not show');
}

/** The height of the status strip. */
const stripHeight = (page: Page) =>
  page.locator('.xlsx-status-strip').evaluate((el) => el.getBoundingClientRect().height);

/** The host page takes 24 pixels above the grid, more than a row, at the next release of the button. */
const moveAtRelease = (page: Page) =>
  page.evaluate(() => {
    document.querySelector('[data-verify-block]')?.remove();
    const block = document.createElement('div');
    block.setAttribute('data-verify-block', '');
    block.style.cssText = 'flex: none; height: 24px';
    const add = () => document.querySelector('.demo-canvas')!.prepend(block);
    window.addEventListener('pointerup', add, { once: true });
  });
const removeBlock = (page: Page) =>
  page.evaluate(() => document.querySelector('[data-verify-block]')?.remove());

/** The first press of a double-click commits an open edit, and the page then moves the grid. */
async function verifyMovedByCommit(page: Page): Promise<void> {
  const [b4, b5] = [
    { col: 1, row: 4 },
    { col: 1, row: 5 },
  ];
  const rowTop = async (r: number) => (await headBox(page, 'row', r - 1)).y;
  const undo = async () => {
    await page.locator('.xlsx-scroller').first().focus();
    await page.keyboard.press('ControlOrMeta+z');
    await paint(page);
  };
  for (const width of [1280, 600, 390]) {
    const when = `at ${width} px, with a grid that moves`;
    await page.setViewportSize({ width, height: 800 });
    await openLedger(page);
    await draft(page, 'B3', '-400');
    const top = await rowTop(5);
    await moveAtRelease(page);
    await opens(page, b5, '50', when);
    if ((await rowTop(5)) - top < 20) throw new Error(`${when}, the grid did not move`);
    await page.locator('.xlsx-notice:not(:empty)').first().waitFor({ timeout: WAIT_MS });
    await page.keyboard.type('9');
    await page.keyboard.press('Enter');
    for (const [ref, text] of [
      ['B2', '20'],
      ['B3', '-400'],
      ['B4', '40'],
      ['B5', '509'],
    ] as const)
      await holds(page, ref, text, when);
    await undo();
    await holds(page, 'B5', '50', `${when}, after undo`);
    await undo();
    await holds(page, 'B3', '30', `${when}, after a second undo`);
    await removeBlock(page);
  }
  await page.setViewportSize({ width: 1280, height: 800 });
  await openLedger(page);
  await draft(page, 'A2', 'one\ntwo');
  await opens(page, { col: 0, row: 6 }, 'PAY-6', 'with a row above that gets taller');
  // The second press is on a column heading, which paints a selected column.
  await openLedger(page);
  await draft(page, 'B3', '-400');
  await moveAtRelease(page);
  await opens(page, { col: 1, row: 1 }, 'Amount', 'with the column heading under the pointer');
  await removeBlock(page);
  // One click, and another click at the same place that the browser counts as a new one.
  await openLedger(page);
  await draft(page, 'B3', '-400');
  const { x, y } = await middleOf(page, b5);
  await moveAtRelease(page);
  for (let i = 0; i < 2; i += 1) {
    await page.mouse.move(x, y);
    await page.mouse.down({ clickCount: 1 });
    await paint(page);
    await page.mouse.up({ clickCount: 1 });
    await paint(page);
  }
  const got = await page.getByRole('textbox', { name: 'Cell reference' }).inputValue();
  if (got !== refOf(b4) || (await editorText(page)) !== null)
    throw new Error(`a later click on ${refOf(b4)} selected ${got}, or opened an editor`);
  await removeBlock(page);
}

/** The last row that shows whole (1-based), and the pixels of the grid under it. */
const lastRow = (page: Page) =>
  page.evaluate(() => {
    const { bottom } = document.querySelector('.xlsx-stage')!.getBoundingClientRect();
    const rows = [...document.querySelectorAll<HTMLElement>('.xlsx-row-heads [data-row]')]
      .map((el) => ({ row: Number(el.dataset.row) + 1, end: el.getBoundingClientRect().bottom }))
      .filter(({ end }) => end <= bottom + 0.5);
    const last = rows.reduce((a, b) => (a.row > b.row ? a : b));
    return { row: last.row, rest: Math.max(0, bottom - last.end) };
  });

/**
 * A layout of a host has the status strip in a box of its own, so the strip keeps no room for a
 * message. The adapter takes the strip out of its own place, so `false` puts it back first.
 */
const boxStrip = (page: Page, boxed: boolean) =>
  page.evaluate((on) => {
    const strip = document.querySelector('.xlsx-status-strip')!;
    const had = strip.closest('[data-verify-box]');
    if (on && !had) {
      const box = document.createElement('div');
      box.setAttribute('data-verify-box', '');
      strip.before(box);
      box.append(strip);
    } else if (!on && had) had.replaceWith(strip);
  }, boxed);

/** In the default layout, the notice of the first press covers no cell of the last row. */
async function verifyLastRowKept(page: Page): Promise<void> {
  for (const width of [1280, 600, 390]) {
    await page.setViewportSize({ width, height: 480 });
    await openLedger(page);
    const { rest } = await lastRow(page);
    await page.setViewportSize({ width, height: 480 - Math.floor(rest) });
    await paint(page);
    await draft(page, 'B3', '-400');
    const last = { col: 1, row: (await lastRow(page)).row };
    if (last.row < 5 || last.row > 19)
      throw new Error(`the last row at ${width} px is ${last.row}`);
    const when = `at ${width} px, in the last row ${last.row} over the notice`;
    const place = await middleOf(page, last);
    await opens(page, last, String(10 * last.row), when);
    const moved = await middleOf(page, last);
    if (Math.abs(moved.y - place.y) > 0.5)
      throw new Error(`${when}, the row went from ${place.y} to ${moved.y}`);
    if ((await stripHeight(page)) < 28) throw new Error(`${when}, the notice has no room`);
    await page.keyboard.press('Escape');
    await holds(page, 'B3', '-400', when);
  }
  await page.setViewportSize({ width: 1280, height: 800 });
}

/** With no room for it, the notice covers the cell in the last row, also with two lines. */
async function verifyCoveredByNotice(page: Page): Promise<void> {
  // A window so low that the last row that shows is a payment, and ends with the grid.
  for (const width of [1280, 600, 390]) {
    await page.setViewportSize({ width, height: 480 });
    await openLedger(page);
    await boxStrip(page, true);
    await paint(page);
    const { rest } = await lastRow(page);
    await page.setViewportSize({ width, height: 480 - Math.floor(rest) });
    await paint(page);
    await draft(page, 'B3', '-400');
    const last = { col: 1, row: (await lastRow(page)).row };
    const [ref, was] = [refOf(last), String(10 * last.row)];
    if (last.row < 5 || last.row > 19)
      throw new Error(`the last row at ${width} px is ${last.row}`);
    const when = `at ${width} px, with the notice over ${ref}`;
    const place = await middleOf(page, last);
    await opens(page, last, was, when);
    const covered = await page.evaluate(
      ({ x, y }) => !!document.elementFromPoint(x, y)?.closest('.xlsx-status-strip'),
      place
    );
    if (!covered) throw new Error(`${when}, the notice is not at the second press`);
    await page.mouse.down({ clickCount: 3 });
    await page.mouse.up({ clickCount: 3 });
    await page.keyboard.type('Paid');
    await page.keyboard.press('Enter');
    for (const [cell, text] of [
      [ref, 'Paid'],
      ['B2', '20'],
      ['B3', '-400'],
    ] as const)
      await holds(page, cell, text, `${when}, after a third click`);
    // A new series on the notice is for its text.
    for (const clickCount of [1, 2, 3]) {
      await page.mouse.down({ clickCount });
      await page.mouse.up({ clickCount });
    }
    const marked = await page.evaluate(() => String(getSelection()).length);
    if (marked === 0 || (await editorText(page)) !== null)
      throw new Error(`${when}, a triple-click on the notice did not only select its text`);
    await boxStrip(page, false);
  }
  await page.setViewportSize({ width: 1280, height: 800 });
}

const selection = (page: Page) =>
  page.getByRole('textbox', { name: 'Cell reference' }).inputValue();

/** A drag, and a third click, after a press that commits an open edit. */
async function verifyDragsAfterCommit(page: Page): Promise<void> {
  const rowTop = async (r: number) => (await headBox(page, 'row', r - 1)).y;
  const [a10, b10, b12] = [
    { col: 0, row: 10 },
    { col: 1, row: 10 },
    { col: 1, row: 12 },
  ];
  /** Presses `from`, and drags to `to` as it shows after the press painted. */
  const drag = async (from: Cell, to: Cell | 'side') => {
    const start = await middleOf(page, from);
    await page.mouse.move(start.x, start.y);
    await page.mouse.down();
    const top = await rowTop(from.row);
    const end =
      to === 'side' ? { x: (await middleOf(page, b10)).x, y: start.y } : await middleOf(page, to);
    await page.mouse.move(end.x, end.y, { steps: 6 });
    await paint(page);
    const moved = (await rowTop(from.row)) - top;
    await page.mouse.up();
    await paint(page);
    return { top, moved };
  };
  for (const width of [1280, 600, 390]) {
    const when = `at ${width} px, after a drag that commits`;
    await page.setViewportSize({ width, height: 800 });
    await openLedger(page);
    await draft(page, 'B3', '-400');
    const { top, moved } = await drag(a10, b12);
    if (moved !== 0) throw new Error(`${when}, the grid moved ${moved} pixels before the release`);
    if ((await rowTop(10)) !== top) throw new Error(`${when}, the notice moved the grid`);
    await page.locator('.xlsx-notice:not(:empty)').first().waitFor({ timeout: WAIT_MS });
    const got = await selection(page);
    if (got !== 'A10:B12') throw new Error(`${when}, the selection is ${got}, not A10:B12`);
    await page.keyboard.press('Delete');
    for (const [ref, text] of [
      ['B3', '-400'],
      ['B9', '90'],
      ['A10', ''],
      ['B12', ''],
      ['B13', '130'],
    ] as const)
      await holds(page, ref, text, when);
    await page.locator('.xlsx-scroller').first().focus();
    await page.keyboard.press('ControlOrMeta+z');
    await holds(page, 'B12', '120', `${when}, after undo`);
    // Another grid: the first press moves it, and the third click is on another payment.
    await openLedger(page);
    await draft(page, 'B3', '-400');
    await moveAtRelease(page);
    await opens(page, b10, '100', `at ${width} px, before a third click`);
    await page.mouse.down({ clickCount: 3 });
    await paint(page);
    await page.mouse.up({ clickCount: 3 });
    await page.keyboard.type('7');
    await page.keyboard.press('Enter');
    for (const [ref, text] of [
      ['B8', '80'],
      ['B9', '90'],
      ['B10', '7'],
    ] as const)
      await holds(page, ref, text, `at ${width} px, after a third click`);
    await removeBlock(page);
  }
  await page.setViewportSize({ width: 1280, height: 800 });
  await openLedger(page);
  await draft(page, 'A2', 'one\ntwo');
  const before = await rowTop(10);
  await drag(a10, 'side');
  if ((await rowTop(10)) - before < 10) throw new Error('two lines of text kept the row height');
  const got = await selection(page);
  if (got !== 'A10:B10') throw new Error(`a drag to the side selected ${got}, not A10:B10`);
}

/**
 * Presses that an open formula takes, in the cell editor and in the formula bar. The first pick
 * takes the message of a refused commit away, which can move the grid. No step here reads where the
 * message is.
 */
async function verifyFormulaPresses(page: Page): Promise<void> {
  const content = page.getByRole('textbox', { name: 'Cell content' });
  const [a10, b10] = [
    { col: 0, row: 10 },
    { col: 1, row: 10 },
  ];
  for (const [width, height] of [
    [1280, 800],
    [390, 800],
    [360, 520],
  ] as const)
    for (const field of ['cell editor', 'formula bar'] as const) {
      const when = `at ${width} by ${height} px, in the ${field}`;
      await page.setViewportSize({ width, height });
      /** Opens B3 of a new workbook with `text`, with no edit left from the step before. */
      const open = async (text: string) => {
        await page.keyboard.press('Escape');
        await openLedger(page);
        if (field === 'cell editor') return draft(page, 'B3', text);
        await goTo(page, 'B3');
        await content.fill(text);
        await paint(page);
      };
      /** Opens B3 with `text`, and shows the message of its refused commit. */
      const refused = async (text: string) => {
        await open(text);
        await page.keyboard.press('Enter');
        await paint(page);
      };
      const drafted = async (text: string, what: string) => {
        const got = await content.inputValue();
        if (got !== text) throw new Error(`${when}, ${what} gave "${got}", not "${text}"`);
      };
      // A press on the argument hint must not select a cell behind it. Use its screen position
      // so the test also catches a popup that passes pointer input through to the grid.
      await open('=AVERAGE(');
      const hint = page.locator('.xlsx-formula-menu-signature:visible');
      const box = await hint.boundingBox();
      if (!box) throw new Error(`${when}, the argument hint did not open`);
      await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
      await paint(page);
      await drafted('=AVERAGE(', 'a press on the argument hint');
      await page.keyboard.press('Escape');
      await paint(page);
      if (await hint.isVisible()) throw new Error(`${when}, Escape kept the argument hint open`);
      await drafted('=AVERAGE(', 'Escape in the argument hint');
      await page.keyboard.type('1)');
      await drafted('=AVERAGE(1)', 'typing after the hint closed');

      await refused('=SUM(');
      const [from, to] = [await middleOf(page, a10), await middleOf(page, b10)];
      await page.mouse.move(from.x, from.y);
      await page.mouse.down();
      await paint(page);
      await page.mouse.move(from.x + 6, from.y);
      await paint(page);
      await drafted('=SUM(A10', 'a move of 6 pixels');
      await page.mouse.move(to.x, from.y, { steps: 6 });
      await paint(page);
      await page.mouse.up();
      await drafted('=SUM(A10:B10', 'a drag to the side');
      // Escape removes the range and its hint. The next press in open cancels the edit.
      await page.keyboard.press('Escape');
      await paint(page);
      await drafted('=SUM(', 'Escape after a drag');
      if (await hint.isVisible()) throw new Error(`${when}, Escape restored the hint after a drag`);
      await refused('=SUM(');
      await doubleClick(page, b10);
      await drafted('=SUM(B10', 'a double-click');
      await open('=SUM(B2');
      const b5 = await middleOf(page, { col: 1, row: 5 });
      await page.keyboard.down('Alt');
      await page.mouse.click(b5.x, b5.y);
      await page.keyboard.up('Alt');
      await paint(page);
      const target = await middleOf(page, b10);
      const covered = await page.evaluate(
        ({ x, y }) => !!document.elementFromPoint(x, y)?.closest('.xlsx-formula-menu'),
        target
      );
      if (covered) throw new Error(`${when}, the argument hint covers the next payment`);
      await page.keyboard.down('ControlOrMeta');
      await doubleClick(page, b10);
      await page.keyboard.up('ControlOrMeta');
      await drafted('=SUM(B2,B10', 'a double-click with the modifier');
      // The message of a refused press can cover the cell: the keyboard stays in the formula.
      await open('=ROUND(101');
      await page.keyboard.down('Alt');
      await doubleClick(page, { col: 1, row: 1 });
      await page.keyboard.up('Alt');
      await page.keyboard.type(',0)');
      await drafted('=ROUND(101,0)', 'typing after refused presses');
      await page.keyboard.press('Escape');
    }
  await page.setViewportSize({ width: 1280, height: 800 });
}

/** Taps beside the open cell editor, on a touch screen. */
async function verifyTaps(page: Page): Promise<void> {
  /** Two taps at one place, with a paint after each one. */
  const doubleTap = async ({ x, y }: { x: number; y: number }) => {
    for (let i = 0; i < 2; i += 1) {
      await page.touchscreen.tap(x, y);
      await paint(page);
    }
  };
  for (const width of [600, 390])
    for (const [cell, text] of [
      [{ col: 1, row: 2 }, '20'],
      [{ col: 1, row: 4 }, '40'],
      [{ col: 0, row: 3 }, 'PAY-3'],
      [{ col: 1, row: 10 }, '100'],
    ] as const) {
      const when = `at ${width} px, a double tap on ${refOf(cell)}`;
      await page.setViewportSize({ width, height: 800 });
      await openLedger(page);
      await draft(page, 'B3', '55');
      await doubleTap(await middleOf(page, cell));
      const shown = await editorText(page);
      if (shown !== text) throw new Error(`${when} opened "${shown}", not "${text}"`);
      await page.keyboard.type('9');
      await page.keyboard.press('Enter');
      await holds(page, refOf(cell), `${text}9`, when);
      await holds(page, 'B3', '55', when);
    }
  // Keep the touch target of the hint and the payment row separate on a short screen.
  await page.setViewportSize({ width: 360, height: 520 });
  await openLedger(page);
  await draft(page, 'B3', '=SUM(B2');
  const target = await middleOf(page, { col: 1, row: 10 });
  await page.touchscreen.tap(target.x, target.y);
  await paint(page);
  if ((await editorText(page)) !== '=SUM(B10')
    throw new Error('a tap below the cell did not pick the payment with the hint open');
  await page.keyboard.press('Escape');
  await page.keyboard.press('Escape');
  await page.setViewportSize({ width: 390, height: 800 });
  await openLedger(page);
  // No reference can go after a number in a call, so each tap asks for a commit.
  await draft(page, 'B3', '=ROUND(101');
  for (const cell of [
    { col: 1, row: 2 },
    { col: 1, row: 10 },
  ]) {
    await doubleTap(await middleOf(page, cell));
    await page.keyboard.type('2');
  }
  const kept = await editorText(page);
  if (kept !== '=ROUND(10122') throw new Error(`after refused taps, the draft is "${kept}"`);
  await page.keyboard.press('Escape');
  await paint(page);
  if ((await editorText(page)) !== kept)
    throw new Error('closing the argument hint discarded the draft after the taps');
  await page.keyboard.press('Escape');
  await paint(page);
  if ((await editorText(page)) !== null) throw new Error('the second Escape kept the edit open');
  // After an operator, the taps pick the cell. The first one takes the message of the refusal away.
  await draft(page, 'B3', '=1+');
  await page.keyboard.press('Enter');
  await paint(page);
  await doubleTap(await middleOf(page, { col: 1, row: 10 }));
  const picked = await editorText(page);
  if (picked !== '=1+B10') throw new Error(`after a double tap, the draft is "${picked}"`);
  await page.keyboard.press('Escape');
  await draft(page, 'B3', '77 88');
  const field = (await page.locator('.xlsx-cell-editor').boundingBox())!;
  await doubleTap({ x: field.x + 8, y: field.y + field.height / 2 });
  await page.keyboard.type('5');
  const word = await editorText(page);
  if (word === null || !word.endsWith('88') || !word.startsWith('5'))
    throw new Error(`a double tap in the cell editor gave "${word}"`);
}

async function verifyDemo(page: Page, url: string): Promise<void> {
  await page.goto(url);
  await page.locator('[role=grid][aria-label]').first().waitFor({ timeout: 60_000 });
  await verifyMovedByCommit(page);
  await verifyLastRowKept(page);
  await verifyCoveredByNotice(page);
  await verifyDragsAfterCommit(page);
  await verifyFormulaPresses(page);
  await openWorkbook(page);
  await verifyCells(page);
  await verifySelections(page);
  await verifyHeadings(page);
  await verifyMovedGrid(page);
  await page.getByRole('tab', { name: 'Locked', exact: true }).click();
  if (!(await showsSheet(page, 'Locked'))) throw new Error('the protected sheet did not show');
  await verifyKept(page, { col: 1, row: 5 }, 'on the protected sheet');
  await page.getByRole('tab', { name: 'Invoices', exact: true }).click();
  if (!(await showsSheet(page, 'Invoices'))) throw new Error('the invoices did not show again');
  await page.getByRole('checkbox', { name: 'View only' }).check({ force: true });
  await verifyKept(page, { col: 1, row: 7 }, 'in view only');
}

/**
 * Check both demos. This step serves the second demo. The runner uses `adopt` to take
 * a screenshot on failure and to close the page.
 */
export async function verifyDoubleClick(
  browser: Browser,
  url: string,
  watch: (page: Page) => void,
  adopt: (page: Page, close: () => Promise<void>) => void
): Promise<string> {
  const vue = await createServer({
    configFile: join(VUE_DEMO, 'vite.config.ts'),
    root: VUE_DEMO,
    // Use the next available port after the first demo.
    server: { host: '127.0.0.1', port: Number(new URL(url).port) + 1, strictPort: false },
    logLevel: 'error',
  });
  const context = await browser.newContext({ viewport: { width: 1280, height: 800 } });
  const page = await context.newPage();
  adopt(page, () => context.close());
  const verifyTouch = async (at: string) => {
    const touch = await browser.newContext({ hasTouch: true });
    try {
      const tapped = await touch.newPage();
      watch(tapped);
      tapped.on('dialog', (d) => void d.accept());
      await tapped.goto(at);
      await tapped.locator('[role=grid][aria-label]').first().waitFor({ timeout: 60_000 });
      await verifyTaps(tapped);
    } finally {
      await touch.close();
    }
  };
  try {
    watch(page);
    page.on('dialog', (d) => void d.accept());
    await vue.listen();
    for (const [demo, at] of [
      ['first', url],
      ['second', vue.resolvedUrls!.local[0]!],
    ] as const)
      await verifyDemo(page, at)
        .then(() => verifyTouch(at))
        .catch((cause: Error) => {
          throw new Error(`in the ${demo} demo, ${cause.message}`);
        });
  } finally {
    await vue.close();
  }
  return (
    'in both demos, a double-click across a paint edited the cell under the pointer, also with ' +
    'an open edit whose commit moved the grid or covered the cell, after a scroll, and at another zoom, a drag and a ' +
    'third click after such a commit acted on the pressed cells, a quick drag after a click selected its range with no editor, a heading edge fitted and dragged, a formula picked the pressed cells after a refused commit, and a double tap beside an open edit kept its draft and edited the tapped cell'
  );
}
