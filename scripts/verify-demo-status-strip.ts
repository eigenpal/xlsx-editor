// The status strip step of `verify-demo.ts`, kept apart so the runner stays under the line cap.
// It checks what only a browser engine lays out, in both demos:
//
// - The strip keeps one height directly under the grid: with no message, with a refusal, with a
//   notice, and after each one. Its notices stay mounted as live status nodes. The grid keeps its
//   box, its scroll position, and its selection.
// - In a waste log, a user enters an amount, and then clicks the next cell at the place where it was
//   before the message came. The next amount goes there, at each window size. So it does in the last
//   row that shows whole, where a grid that gets shorter would scroll. A sheet with no formula gives
//   no message, and the same clicks give the same cells there.
// - Enter still scrolls when the next row was out of view before the entry.
// - A text that is too long for the strip is cut, and its button shows all of it over the grid. The
//   grid keeps its box and its scroll, the open cell editor stays in view and keeps the keyboard, and
//   a press on another cell selects that cell. The keyboard alone reaches the button too.
// - A refused edit and the warning about old results show together, at each width of the editor.
//
// The texts and the live roles of the strip are happy-dom tests
// (`packages/react/src/__tests__/adapter.test.tsx` and `packages/vue/test/adapter.test.ts`), and
// `strip-details.test.ts` in `packages/core` holds the rules of the button.

import type { Browser, Page } from '@playwright/test';
import { join } from 'node:path';
import { createServer } from 'vite';
import { buildXlsx, c, row } from './fixtures/builder.ts';
import { goTo, showsSheet, WAIT_MS } from './verify-demo-browser.ts';
import { hiddenMessages, verifyNoticeLayout } from './verify-status-notices.ts';

/** How long a set scroll must hold before the step starts. */
const HOLD_MS = 300;
const VUE_DEMO = join(import.meta.dir, '../examples/vue');
const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
/**
 * A waste log of the rows 5 to 34. A formula (`x:f`, `CT_CellFormula`, 18.3.1.40) gives the wasted
 * amount, so an edit makes it old. With no formula, an edit gives no message.
 */
const log = (formulas: boolean) =>
  row(4, [c('D4', 'Bought'), c('E4', 'Used'), c('F4', 'Wasted')]) +
  Array.from({ length: 30 }, (_, i) => i + 5)
    .map((r) =>
      row(r, [
        c(`D${r}`, 100 + r),
        c(`E${r}`, 50 + r),
        c(`F${r}`, 50, formulas ? { f: `D${r}-E${r}` } : {}),
      ])
    )
    .join('');
const WASTE = Buffer.from(
  buildXlsx({
    sheets: [
      { name: 'Cover', headings: true, rows: row(1, [c('A1', 'Waste log')]) },
      { name: 'Waste', headings: true, rows: log(true) },
      { name: 'Values', headings: true, rows: log(false) },
    ],
  })
);
/** Window sizes: a desk, a laptop, a tablet, and two phones, or a desk at a high zoom. */
const SIZES = [
  [1340, 583],
  [1280, 583],
  [800, 600],
  [390, 571],
  [390, 478],
  [320, 538],
] as const;

/** What the page lays out around the status strip. */
interface StripLayout {
  /** The space from the bottom of the formula bar to the top of the grid scroller. */
  readonly gap: number;
  /** The top borders of the grid scroller and its parts under the strip's parent. */
  readonly borders: number;
  /** The height of the status strip. */
  readonly strip: number;
  /** The space from the bottom of the grid scroller to the strip, and from the strip to the footer. */
  readonly under: number;
  readonly after: number;
  /** The number of mounted status nodes in the strip that the page does not hide. */
  readonly live: number;
  readonly scrollTop: number;
  readonly scrollLeft: number;
}

function stripLayout(page: Page): Promise<StripLayout> {
  return page.evaluate(() => {
    const strip = document.querySelector<HTMLElement>('.xlsx-status-strip');
    const bar = document.querySelector<HTMLElement>('.xlsx-formula-bar');
    const scroller = document.querySelector<HTMLElement>('.xlsx-scroller');
    const footer = document.querySelector<HTMLElement>('.xlsx-footer');
    if (!strip || !bar || !scroller || !footer)
      throw new Error('no status strip, formula bar, grid, or footer');
    const at = strip.getBoundingClientRect();
    let borders = 0;
    for (let el: HTMLElement | null = scroller; el && el !== strip.parentElement;) {
      borders += parseFloat(getComputedStyle(el).borderTopWidth) || 0;
      el = el.parentElement;
    }
    const live = [...strip.querySelectorAll<HTMLElement>('[role="status"]')].filter((n) => {
      const style = getComputedStyle(n);
      return style.display !== 'none' && style.visibility !== 'hidden' && !n.closest('[hidden]');
    }).length;
    return {
      gap: scroller.getBoundingClientRect().top - bar.getBoundingClientRect().bottom,
      borders,
      strip: at.height,
      under: at.top - scroller.getBoundingClientRect().bottom,
      after: footer.getBoundingClientRect().top - at.bottom,
      live,
      scrollTop: scroller.scrollTop,
      scrollLeft: scroller.scrollLeft,
    };
  });
}

/** The top and the middle of the painted heading of a column (0-based) or a row (1-based). */
const headOf = (page: Page, axis: 'col' | 'row', index: number) =>
  page.evaluate(
    ([name, at]) => {
      const box = document
        .querySelector(`.xlsx-head[data-${name}="${at}"]`)!
        .getBoundingClientRect();
      return { top: box.top, x: box.x + box.width / 2, y: box.y + box.height / 2 };
    },
    [axis, axis === 'row' ? index - 1 : index] as const
  );

/** Waits until the paint that a step before it asked for ran. */
const paint = (page: Page) =>
  page.evaluate(async () => {
    for (let i = 0; i < 3; i += 1) await new Promise((done) => requestAnimationFrame(done));
  });

/** The places that no message can change, in window pixels, and the scroll of the grid. */
const shapeOf = (page: Page) =>
  page.evaluate(() => {
    const box = (s: string) => document.querySelector(s)!.getBoundingClientRect();
    const scroller = document.querySelector('.xlsx-scroller')!;
    const row = document.querySelector('.xlsx-row-heads [data-row]') as HTMLElement;
    return {
      'the top of the grid': box('.xlsx-scroller').top,
      'the height of the grid': box('.xlsx-scroller').height,
      'the top of the footer': box('.xlsx-footer').top,
      'the scroll down': scroller.scrollTop,
      'the scroll to the side': scroller.scrollLeft,
      [`the heading of row ${Number(row.dataset.row) + 1}`]: row.getBoundingClientRect().top,
    };
  });
type Shape = Record<string, number>;

/** Fails when a place of `was` is another one now. */
async function keeps(page: Page, was: Shape, when: string): Promise<void> {
  await paint(page);
  const now: Shape = await shapeOf(page);
  for (const [what, at] of Object.entries(was))
    if (now[what] === undefined || Math.abs(now[what] - at) > 0.5)
      throw new Error(`${when}, ${what} went from ${at} to ${now[what]}`);
}

/** Opens the waste log again, at `sheet`. */
async function openLog(page: Page, sheet: string): Promise<void> {
  await page
    .locator('.demo-topbar input[type=file]')
    .first()
    .setInputFiles({ name: 'waste.xlsx', mimeType: MIME, buffer: WASTE });
  if (!(await showsSheet(page, 'Cover'))) throw new Error('the waste log did not open');
  await page.getByRole('tab', { name: sheet, exact: true }).click();
  if (!(await showsSheet(page, sheet))) throw new Error(`the sheet ${sheet} did not show`);
  await paint(page);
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

/** Selects D of a row, with E of the row `next` in view, and gives the middle of that E. */
async function startAt(page: Page, at: number, next: number): Promise<{ x: number; y: number }> {
  await goTo(page, `E${next}`);
  await goTo(page, `D${at}`);
  await page.locator('.xlsx-scroller').first().focus();
  await paint(page);
  return { x: (await headOf(page, 'col', 4)).x, y: (await headOf(page, 'row', next)).y };
}

const messageShows = (page: Page) =>
  page.locator('.xlsx-notice:not(:empty)').first().waitFor({ timeout: WAIT_MS });
const selected = (page: Page) => page.getByRole('textbox', { name: 'Cell reference' }).inputValue();

async function holdsTexts(
  page: Page,
  texts: readonly (readonly [string, string])[],
  when: string
): Promise<void> {
  for (const [ref, text] of texts) {
    const got = await goTo(page, ref);
    if (got !== text) throw new Error(`${when}, ${ref} holds "${got}", not "${text}"`);
  }
}

/** Enters 12.6 in D5, clicks where E5 was before the message came, and enters 9. */
async function verifyNextEntry(page: Page): Promise<void> {
  for (const width of [1280, 600, 390, 320]) {
    const when = `at ${width} px, after the message`;
    await page.setViewportSize({ width, height: 800 });
    await openLog(page, 'Waste');
    const place = await startAt(page, 5, 5);
    const before = await shapeOf(page);
    await page.keyboard.type('12.6');
    await page.keyboard.press('Enter');
    await messageShows(page);
    await keeps(page, before, when);
    const { strip, under } = await stripLayout(page);
    if (strip < 28 || Math.abs(under) > 1)
      throw new Error(`${when}, the strip is ${strip} px high and ${under} px under the grid`);
    await page.mouse.click(place.x, place.y);
    await page.keyboard.type('9');
    await page.keyboard.press('Enter');
    await holdsTexts(
      page,
      [
        ['D5', '12.6'],
        ['E4', 'Used'],
        ['E5', '9'],
        ['E6', '56'],
      ],
      when
    );
  }
}

/**
 * The same entry in the row before the last one that shows whole. The active cell then goes to the
 * last row, so a grid that gets shorter by one pixel scrolls, and the click is on the next record.
 * `Values` has no formula, so it gives no message: the same steps give the same cells there.
 */
async function verifyLastRow(page: Page): Promise<void> {
  for (const [width, height] of SIZES)
    for (const sheet of ['Waste', 'Values']) {
      const when = `at ${width} by ${height} px, in the last row of ${sheet}`;
      await page.setViewportSize({ width, height });
      await openLog(page, sheet);
      // The grid ends where a row ends, so there is no room to spare.
      await page.setViewportSize({
        width,
        height: height - Math.floor((await lastRow(page)).rest),
      });
      await paint(page);
      const { row: last, rest } = await lastRow(page);
      if (last < 7 || last > 32 || rest >= 2)
        throw new Error(`${when}, the last row is ${last}, with ${rest} px under it`);
      const place = await startAt(page, last - 1, last);
      const before = await shapeOf(page);
      if ((await lastRow(page)).row !== last)
        throw new Error(`${when}, the start scrolled the grid`);
      await page.keyboard.type('12.6');
      await page.keyboard.press('Enter');
      if (sheet === 'Waste') await messageShows(page);
      await keeps(page, before, when);
      await page.mouse.click(place.x, place.y);
      await keeps(page, before, `${when}, after the click`);
      const got = await selected(page);
      if (got !== `E${last}`) throw new Error(`${when}, the click selected ${got}, not E${last}`);
      // The next row was out of view before this entry, so Enter scrolls to it.
      await page.keyboard.type('9');
      await page.keyboard.press('Enter');
      await paint(page);
      const { 'the scroll down': scrolled } = await shapeOf(page);
      if (scrolled <= before['the scroll down']! || (await lastRow(page)).row <= last)
        throw new Error(`${when}, Enter did not scroll to the row after it`);
      if (sheet === 'Values' && (await page.locator('.xlsx-notice:not(:empty)').count()) > 0)
        throw new Error(`${when}, an entry gave a message`);
      const texts = [
        [`D${last - 1}`, '12.6'],
        [`E${last - 1}`, String(49 + last)],
        [`E${last}`, '9'],
        [`E${last + 1}`, String(51 + last)],
      ] as const;
      await holdsTexts(page, texts, when);
      if (sheet === 'Values') continue;
      // A sheet with no formula has no message. Its grid is as high as this one.
      const { 'the height of the grid': high, 'the top of the footer': foot } = before;
      const box = { 'the height of the grid': high!, 'the top of the footer': foot! };
      await page.getByRole('tab', { name: 'Values', exact: true }).click();
      if (!(await showsSheet(page, 'Values'))) throw new Error('the sheet Values did not show');
      await page.waitForFunction(
        () => document.querySelector('.xlsx-notice:not(:empty)') === null,
        null,
        { timeout: WAIT_MS }
      );
      await keeps(page, box, `${when}, after the message`);
    }
}

/** What shows of the full texts, and what has the keyboard. */
const detailsOf = (page: Page) =>
  page.evaluate(() => {
    const strip = document.querySelector<HTMLElement>('.xlsx-status-strip')!;
    const box = strip.getBoundingClientRect();
    const field = document.querySelector<HTMLElement>('.xlsx-cell-editor')!;
    const cell = (
      field.hidden ? document.querySelector('.xlsx-active-cell')! : field
    ).getBoundingClientRect();
    const lines = [...strip.querySelectorAll('.xlsx-refusal, .xlsx-notice:not(:empty)')].flatMap(
      (el) => {
        const range = document.createRange();
        range.selectNodeContents(el.querySelector('.xlsx-notice-full') ?? el);
        return [...range.getClientRects()];
      }
    );
    return {
      open: strip.hasAttribute('data-open'),
      // Each line shows, or the texts scroll to it.
      whole:
        strip.scrollHeight > strip.clientHeight + 1
          ? getComputedStyle(strip).overflowY === 'auto'
          : lines.every(
              (l) =>
                l.top >= box.top - 1 &&
                l.bottom <= box.bottom + 1 &&
                l.left >= box.left - 1 &&
                l.right <= box.right + 1
            ),
      covers: cell.bottom > box.top + 1 && cell.top < box.bottom - 1,
      above: document.querySelector('.xlsx-scroller')!.getBoundingClientRect().top - box.top,
      focus: document.activeElement?.classList.item(0) ?? '',
    };
  });

/** A refusal and a notice that are too long for the strip. */
async function verifyLongMessage(page: Page): Promise<void> {
  const more = page.locator('.xlsx-status-more');
  const opens = async (focus: string, when: string) => {
    await paint(page);
    const d = await detailsOf(page);
    if (!d.open || !d.whole || d.covers || d.above > 1 || d.focus !== focus)
      throw new Error(`${when}, the full text is ${JSON.stringify(d)}, not whole with ${focus}`);
  };
  const closes = async (focus: string, when: string) => {
    await paint(page);
    const d = await detailsOf(page);
    if (d.open || d.focus !== focus)
      throw new Error(`${when}, the full text is ${JSON.stringify(d)}, not closed with ${focus}`);
  };
  for (const [width, height] of SIZES.filter(([w]) => w < 600)) {
    const size = `at ${width} by ${height} px`;
    await page.setViewportSize({ width, height });
    await openLog(page, 'Waste');
    const { row: last } = await lastRow(page);
    for (const at of [5, last]) {
      const when = `${size}, with a refused edit in D${at}`;
      await startAt(page, at, at);
      const before = await shapeOf(page);
      await page.keyboard.type('=Missing!A1');
      await page.keyboard.press('Enter');
      await page.locator('.xlsx-refusal').waitFor({ timeout: WAIT_MS });
      await more.waitFor({ timeout: WAIT_MS });
      await keeps(page, before, when);
      await more.click();
      await opens('xlsx-cell-editor', when);
      await keeps(page, before, `${when} and its full text`);
      await page.keyboard.press('Escape');
      await closes('xlsx-cell-editor', `${when}, after Escape`);
      // The keyboard alone: F6, Enter, Escape, and Shift+F6 back to the edit.
      await page.keyboard.press('F6');
      await closes('xlsx-status-more', `${when}, after F6`);
      await page.keyboard.press('Enter');
      await opens('xlsx-status-more', `${when}, after Enter on the button`);
      await page.keyboard.press('Escape');
      await closes('xlsx-status-more', `${when}, after Escape on the button`);
      await page.keyboard.press('Shift+F6');
      await closes('xlsx-cell-editor', `${when}, after Shift+F6`);
      await keeps(page, before, `${when}, after the keys`);
      await page.keyboard.press('Escape');
      await page.locator('.xlsx-refusal').waitFor({ state: 'detached', timeout: WAIT_MS });
      await keeps(page, before, `${when}, after its end`);
      await holdsTexts(page, [[`D${at}`, String(100 + at)]], when);
    }
    // The notice of old results. A press on a cell closes its full text and selects that cell.
    const place = await startAt(page, 5, 6);
    await page.keyboard.type('12.6');
    await page.keyboard.press('Enter');
    await messageShows(page);
    await more.click();
    await opens('xlsx-scroller', `${size}, with a notice`);
    await page.mouse.click(place.x, place.y);
    await closes('xlsx-scroller', `${size}, after a press on E6`);
    const got = await selected(page);
    if (got !== 'E6') throw new Error(`${size}, a press beside the full text selected ${got}`);
  }
}

/**
 * A refused edit while the warning about old results shows. A reader sees the start of the reason
 * and the first sentence of the warning together, the button gives both full texts, and the grid
 * keeps its place. The widths are both sides of the limits of the strip, and 320 pixels is also a
 * window of 1280 pixels at a zoom of 400%.
 */
async function verifyWarnedRefusal(page: Page): Promise<void> {
  const more = page.locator('.xlsx-status-more');
  for (const width of [1280, 899, 600, 390, 320]) {
    const when = `at ${width} px, with a refused edit and a warning`;
    await page.setViewportSize({ width, height: 640 });
    await openLog(page, 'Waste');
    await startAt(page, 5, 6);
    await page.keyboard.type('12.6');
    await page.keyboard.press('Enter');
    await messageShows(page);
    await paint(page);
    const before = await shapeOf(page);
    await page.keyboard.type('=Missing!A1');
    await page.keyboard.press('Enter');
    await page.locator('.xlsx-refusal').waitFor({ timeout: WAIT_MS });
    await more.waitFor({ timeout: WAIT_MS });
    await keeps(page, before, when);
    if ((await page.locator('.xlsx-notice[data-pinned]').count()) !== 1)
      throw new Error(`${when}, the notice of old results is not marked as a warning`);
    const hidden = await hiddenMessages(page);
    if (hidden.length > 0)
      throw new Error(`${when}, a reader does not see "${hidden.join('" and "')}"`);
    await more.click();
    await paint(page);
    const { open, whole, covers, focus } = await detailsOf(page);
    if (!open || !whole || covers || focus !== 'xlsx-cell-editor')
      throw new Error(
        `${when}, the full texts are ${JSON.stringify({ open, whole, covers, focus })}`
      );
    await keeps(page, before, `${when} and the full texts`);
    // The first Escape closes the texts, and the second one ends the edit.
    await page.keyboard.press('Escape');
    await page.keyboard.press('Escape');
    await page.locator('.xlsx-refusal').waitFor({ state: 'detached', timeout: WAIT_MS });
    await keeps(page, before, `${when}, after its end`);
  }
}

/**
 * On a page of its own, with the sample as it opens, so no edit shows a notice: with no message,
 * the grid starts under the formula bar (at most 1 pixel plus the grid's top borders), and the
 * strip has its height directly under the grid and keeps its live status nodes. A refused formula
 * shows in the strip, and Escape clears it. The strip keeps its height, and the grid of
 * `sheets.scrolled` keeps its box, its scroll position, and its selection throughout. The entries of
 * the waste log follow, in each demo: this step serves the second one.
 * `adopt` gives the page to the runner, which takes its screenshot on a failure and closes it.
 */
export async function verifyStatusStrip(
  browser: Browser,
  url: string,
  watch: (page: Page) => void,
  adopt: (page: Page, close: () => Promise<void>) => void,
  sheets: { readonly first: string; readonly scrolled: string }
): Promise<string> {
  const context = await browser.newContext({ viewport: { width: 1280, height: 800 } });
  const page = await context.newPage();
  adopt(page, () => context.close());
  watch(page);
  await verifyNoticeLayout(page);
  await page.setViewportSize({ width: 1280, height: 800 });
  await page.goto(url);
  if (!(await showsSheet(page, sheets.first))) throw new Error('the sample did not open');
  await page.getByRole('tab', { name: sheets.scrolled, exact: true }).click();
  if (!(await showsSheet(page, sheets.scrolled))) throw new Error(`no sheet ${sheets.scrolled}`);
  const scroller = page.locator('.xlsx-scroller').first();
  const nameBox = page.getByRole('textbox', { name: 'Cell reference' });
  const content = page.getByRole('textbox', { name: 'Cell content' });
  // A scrolled grid, and a press on a cell in its middle, so the active cell is in view and no
  // later action scrolls to it. The grid sizes its scroll range and shows the sheet's own view
  // after the sheet shows, so the scroll is set again until it holds for a while.
  const holds = async () => {
    await scroller.evaluate((el) => {
      el.scrollTop = 600;
      el.scrollLeft = 200;
    });
    await page.waitForTimeout(HOLD_MS);
    return scroller.evaluate((el) => el.scrollTop > 0);
  };
  for (let tries = 0; !(await holds()); tries += 1)
    if (tries >= 20) throw new Error(`the grid of ${sheets.scrolled} did not keep a scroll`);
  const box = (await scroller.boundingBox())!;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  const ref = await nameBox.inputValue();
  const text = await content.inputValue();
  const empty = await stripLayout(page);
  if (empty.scrollTop === 0) throw new Error(`a press on ${ref} scrolled the grid to the top`);
  if (empty.strip < 28 || Math.abs(empty.under) > 1 || Math.abs(empty.after) > 1)
    throw new Error(
      `with no message, the strip is ${empty.strip} px high, ${empty.under} px under the grid ` +
        `and ${empty.after} px over the footer`
    );
  if (empty.gap > 1 + empty.borders)
    throw new Error(
      `with no message, the grid starts ${empty.gap} px under the formula bar, ` +
        `not at most ${1 + empty.borders} px`
    );
  if (empty.live === 0) throw new Error('with no message, the strip has no live status node');
  const shape = await shapeOf(page);
  const kept = (state: StripLayout, when: string) => {
    if (state.strip !== empty.strip)
      throw new Error(`${when}, the strip went from ${empty.strip} to ${state.strip} px`);
    if (state.scrollTop !== empty.scrollTop || state.scrollLeft !== empty.scrollLeft)
      throw new Error(
        `${when}, the grid scrolled to ${state.scrollTop}, ${state.scrollLeft}, ` +
          `not ${empty.scrollTop}, ${empty.scrollLeft}`
      );
  };
  await scroller.focus();
  await page.keyboard.type('=SUM(');
  await page.keyboard.press('Enter');
  await page.locator('.xlsx-refusal').waitFor({ timeout: WAIT_MS });
  const shown = await stripLayout(page);
  if (Math.abs(shown.gap - empty.gap) > 0.5)
    throw new Error(`a message moved the grid from ${empty.gap} to ${shown.gap} px under the bar`);
  if (Math.abs(shown.under) > 1 || Math.abs(shown.after) > 1)
    throw new Error(
      `the strip is ${shown.under} px under the grid and ${shown.after} px over the footer`
    );
  kept(shown, 'with a message');
  await keeps(page, shape, 'with a message');
  if ((await nameBox.inputValue()) !== ref)
    throw new Error(`with a message, the selection is ${await nameBox.inputValue()}, not ${ref}`);
  await page.keyboard.press('Escape');
  await page.locator('.xlsx-refusal').waitFor({ state: 'detached', timeout: WAIT_MS });
  const gone = await stripLayout(page);
  kept(gone, 'after the message');
  await keeps(page, shape, 'after the message');
  if ((await nameBox.inputValue()) !== ref || (await content.inputValue()) !== text)
    throw new Error(`after the message, the selection or the text of ${ref} changed`);
  // The page asks before a file replaces unsaved edits.
  page.on('dialog', (d) => void d.accept());
  const verifyLog = async (demo: string) => {
    try {
      await verifyNextEntry(page);
      await verifyLastRow(page);
      await verifyLongMessage(page);
      await verifyWarnedRefusal(page);
    } catch (cause) {
      throw new Error(`in the ${demo} demo, ${(cause as Error).message}`);
    }
  };
  await verifyLog('first');
  const vue = await createServer({
    configFile: join(VUE_DEMO, 'vite.config.ts'),
    root: VUE_DEMO,
    // Use the next available port after the first demo.
    server: { host: '127.0.0.1', port: Number(new URL(url).port) + 1, strictPort: false },
    logLevel: 'error',
  });
  try {
    await vue.listen();
    await page.goto(vue.resolvedUrls!.local[0]!);
    await page.locator('[role=grid][aria-label]').first().waitFor({ timeout: 60_000 });
    await verifyLog('second');
  } finally {
    await vue.close();
  }
  return (
    `the grid started ${empty.gap} px under the formula bar, the strip kept its ${empty.strip} px ` +
    `under the grid with and without a message, the grid kept its place, its scroll ` +
    `(${empty.scrollTop}, ${empty.scrollLeft}) and ${ref} selected, and in both demos an entry ` +
    `after a message went to the cell at the place of the click, also in the last row, and a long ` +
    `message showed in full from its button, and a refused edit showed together with a warning`
  );
}
