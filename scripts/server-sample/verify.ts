// The browser check of the server calculation sample, against a page that runs.
//
//   bun run demo:calculate
//   bun scripts/server-sample/verify.ts [page address]
//
// The address defaults to the local sample. This check starts and stops no server. Each step
// opens the page in a new browser context, acts as a user acts, and prints one result line. A
// console or page error that the step does not expect fails it. A failed step writes a
// screenshot to `screenshots/demo-calculate-<step>.png`.
//
// The delayed, refused and canceled answers come from the browser driver. The other answers come
// from the server. `calculate.test.ts` and `handler.test.ts` check the server with no browser.
//
// Set `DEMO_HEADED=1` to watch the run in a browser window.

import { chromium, expect, type Locator, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import { readXlsx } from '../../packages/core/src/store/index.ts';
import { HEADED, screenshotOf, WAIT_MS } from '../verify-demo-browser.ts';

const address = new URL(process.argv[2] ?? 'http://127.0.0.1:5350/calculate/').href;
const DESKTOP = { width: 1280, height: 800 };
const wait = { timeout: WAIT_MS };

const button = (page: Page, name: 'Stored sheet' | 'Download'): Locator =>
  page.getByRole('button', { name, exact: true });
const choose = (page: Page, quantity: number): Promise<void> =>
  page
    .getByRole('button', { name: 'Calculate with quantity ' + quantity, exact: true })
    .click(wait);
const asks = (quantity: number) => (url: URL) =>
  url.pathname === '/api/calculation' && url.search === `?quantity=${quantity}`;

/** The state line has the B2 of the shown sheet, the state name, and each text of `notes`. */
async function expectState(
  page: Page,
  b2: number,
  tag: 'Stored' | 'Calculating' | 'Calculated' | 'Failed',
  ...notes: string[]
): Promise<void> {
  const line = page.getByRole('status', { name: 'Calculation', exact: true });
  await expect(line.locator('strong')).toHaveText(`B2 = ${b2}`, wait);
  await expect(line.getByText(tag, { exact: true })).toBeVisible(wait);
  for (const note of notes) await expect(line).toContainText(note, wait);
}

/** The grid shows `b2` and the total `d4`. The painted cells have these texts beside them. */
async function expectTotals(page: Page, b2: number, d4: number): Promise<void> {
  const grid = page.getByRole('grid', { name: 'Worksheet Items' });
  await expect(grid.locator('[data-cell="B2"]')).toHaveText(String(b2), wait);
  await expect(grid.locator('[data-cell="D4"]')).toHaveText(String(d4), wait);
}

const nameBox = (page: Page): Locator =>
  page.getByRole('textbox', { name: 'Cell reference', exact: true });

/** D4 is the active cell, and the formula bar shows its formula and takes no text. */
async function expectFormula(page: Page): Promise<void> {
  const content = page.getByRole('textbox', { name: 'Cell content', exact: true });
  await expect(nameBox(page)).toHaveValue('D4', wait);
  await expect(content).toHaveValue('=SUM(D2:D3)', wait);
  await expect(content).toHaveAttribute('readonly', '', wait);
}

/** Records the search text of each request to the calculation route from now on. */
function watchRequests(page: Page): string[] {
  const requests: string[] = [];
  page.on('request', (request) => {
    const url = new URL(request.url());
    if (url.pathname === '/api/calculation') requests.push(url.search);
  });
  return requests;
}

/** The headings of column D and row 4 are in view. */
async function expectD4InView(page: Page) {
  const column = page.locator('.xlsx-column-heads [data-col="3"]');
  const row = page.locator('.xlsx-row-heads [data-row="3"]');
  await expect(column, 'column D is in view').toBeInViewport({ ratio: 0.95, ...wait });
  await expect(row, 'row 4 is in view').toBeInViewport({ ratio: 0.95, ...wait });
  return { column, row };
}

/** Presses D4 in the painted grid, where column D meets row 4. */
async function pressD4(page: Page): Promise<void> {
  const { column, row } = await expectD4InView(page);
  const [across, down] = [await column.boundingBox(), await row.boundingBox()];
  if (!across || !down) throw new Error('D4 has no position in the grid');
  await page.mouse.click(across.x + across.width / 2, down.y + down.height / 2);
  await expectFormula(page);
}

/**
 * Holds the next answer for `quantity` after the server gives it. `asked` settles when the answer
 * is ready. `release` sends it to the page.
 */
async function hold(page: Page, quantity: number) {
  const asked = Promise.withResolvers<void>();
  const gate = Promise.withResolvers<void>();
  const sent = Promise.withResolvers<void>();
  await page.route(
    asks(quantity),
    async (route) => {
      const response = await route.fetch();
      asked.resolve();
      await gate.promise;
      await route.fulfill({ response });
      sent.resolve();
    },
    { times: 1 }
  );
  return {
    asked: asked.promise,
    release: () => {
      gate.resolve();
      return sent.promise;
    },
  };
}

/** Starts a calculation of 4 with a held answer, and returns the hold and the canceled request. */
async function startHeld(page: Page) {
  const held = await hold(page, 4);
  const canceled = page.waitForEvent('requestfailed', {
    predicate: (request) => asks(4)(new URL(request.url())),
    ...wait,
  });
  // A step that fails before it awaits this promise reports its own error.
  canceled.catch(() => {});
  await choose(page, 4);
  await held.asked;
  await expectState(page, 2, 'Calculating', 'B2 = 4', 'earlier totals for B2 = 2');
  return { held, canceled };
}

/**
 * No control of the top bar or the quantity strip is cut or outside the window, and the strip does
 * not cover the sheet. The shell hides what is past its edge, so each bar is checked for overflow.
 */
async function expectFits(page: Page): Promise<void> {
  const problems = await page.evaluate(() => {
    const found: string[] = [];
    const width = document.documentElement.clientWidth;
    const strip = document.querySelector<HTMLElement>('.sample-strip')!;
    const bars = [document.querySelector<HTMLElement>('.demo-topbar')!, strip];
    const controls = bars.flatMap((bar) => [...bar.querySelectorAll<HTMLElement>('button')]);
    for (const node of [...bars, ...controls, strip.querySelector<HTMLElement>('[role=status]')!]) {
      const box = node.getBoundingClientRect();
      // The shell removes the theme control on a phone.
      if (box.width === 0) continue;
      const cut = node.scrollWidth > node.clientWidth + 1;
      if (cut || box.left < 0 || box.right > width + 0.5)
        found.push(`"${node.getAttribute('aria-label') ?? node.textContent.trim()}" is cut`);
    }
    const label = document.querySelector<HTMLElement>('.demo-file__name')!;
    const ext = document.querySelector('.demo-file__ext')!.getBoundingClientRect();
    if (ext.width && label.scrollWidth > label.clientWidth + 1)
      found.push('the file name runs into its extension');
    const sheet = document.querySelector('.demo-canvas')!.getBoundingClientRect();
    if (strip.getBoundingClientRect().bottom > sheet.top + 0.5)
      found.push('the strip covers the sheet');
    return found;
  });
  expect(problems, 'the layout').toEqual([]);
}

/** Wait for the menu bar to move the extra menus before measuring the resized page. */
async function narrowWindow(page: Page): Promise<void> {
  await page.setViewportSize({ width: 320, height: 480 });
  await expect(page.getByRole('menuitem', { name: 'More menus' })).toBeVisible(wait);
  await expectFits(page);
}

interface Step {
  readonly name: string;
  readonly touch?: boolean;
  readonly viewport?: { readonly width: number; readonly height: number };
  /** The one console error that the step causes. */
  readonly expected?: RegExp;
  readonly run: (page: Page) => Promise<void>;
}

const STEPS: readonly Step[] = [
  {
    name: 'focus and arrow keys request nothing and a held Enter sends one command',
    run: async (page) => {
      const requests = watchRequests(page);
      const four = page.getByRole('button', { name: 'Calculate with quantity 4' });
      await four.focus();
      await page.keyboard.press('ArrowRight');
      await expect(four).toBeFocused(wait);
      expect(requests).toEqual([]);
      await page.keyboard.down('Enter');
      await expectState(page, 4, 'Calculated');
      await page.keyboard.down('Enter');
      await page.keyboard.up('Enter');
      await expectTotals(page, 4, 41);
      await expect(four).toBeFocused(wait);
      expect(requests).toEqual(['?quantity=4']);
    },
  },
  {
    name: 'calculate, download and return to the stored sheet',
    run: async (page) => {
      const downloads: string[] = [];
      page.on('download', (file) => downloads.push(file.suggestedFilename()));
      // The driver waits for an enabled button, so a press on a disabled one needs `force`.
      const refuseDownload = async () => {
        await expect(button(page, 'Download')).toBeDisabled(wait);
        await button(page, 'Download').click({ force: true, ...wait });
      };
      await refuseDownload();
      await pressD4(page);

      const held = await hold(page, 4);
      await choose(page, 4);
      await held.asked;
      await expectState(page, 2, 'Calculating', 'B2 = 4', 'earlier totals for B2 = 2');
      await expectTotals(page, 2, 31);
      await refuseDownload();
      await held.release();
      await expectState(page, 4, 'Calculated');
      await expectTotals(page, 4, 41);
      await expectFormula(page);

      await expect(button(page, 'Download')).toBeEnabled(wait);
      const [file] = await Promise.all([
        page.waitForEvent('download', wait),
        button(page, 'Download').click(wait),
      ]);
      // The one name also proves that no press on the disabled button started a download.
      expect(downloads, 'the downloads').toEqual(['Items-B2-4.xlsx']);
      checkCopy(new Uint8Array(readFileSync(await file.path())));

      await button(page, 'Stored sheet').click(wait);
      await expectState(page, 2, 'Stored');
      await expectTotals(page, 2, 31);
      await expectFormula(page);
      await expect(page.getByRole('button', { name: 'Calculate with quantity 2' })).toHaveAttribute(
        'aria-pressed',
        'true',
        wait
      );
      await expect(button(page, 'Download')).toBeDisabled(wait);
    },
  },
  {
    name: 'an unexpected page leaves the earlier sheet visible and disables download',
    run: async (page) => {
      await page.route(
        asks(4),
        (route) => route.fulfill({ status: 200, contentType: 'text/html', body: 'Sign in' }),
        { times: 1 }
      );
      await choose(page, 4);
      await expectState(
        page,
        2,
        'Failed',
        'did not return a workbook',
        'earlier totals for B2 = 2'
      );
      await expectTotals(page, 2, 31);
      await expect(button(page, 'Download')).toBeDisabled(wait);
    },
  },
  {
    name: 'try again after a busy server',
    expected: /status of 503/,
    run: async (page) => {
      await page.route(asks(4), (route) => route.fulfill({ status: 503 }), { times: 1 });
      await choose(page, 4);
      await expectState(page, 2, 'Failed', 'busy', 'earlier totals for B2 = 2');
      await expectTotals(page, 2, 31);
      await expect(button(page, 'Download')).toBeDisabled(wait);
      await choose(page, 4);
      await expectState(page, 4, 'Calculated');
      await expectTotals(page, 4, 41);
      await expect(button(page, 'Download')).toBeEnabled(wait);
    },
  },
  {
    name: 'a new choice cancels the earlier calculation',
    run: async (page) => {
      const { held, canceled } = await startHeld(page);
      await choose(page, 10);
      await canceled;
      await expectState(page, 10, 'Calculated');
      await held.release();
      await expectState(page, 10, 'Calculated');
      await expectTotals(page, 10, 71);
    },
  },
  {
    name: 'the stored sheet cancels the calculation',
    run: async (page) => {
      const { held, canceled } = await startHeld(page);
      await button(page, 'Stored sheet').click(wait);
      await canceled;
      await expectState(page, 2, 'Stored');
      await held.release();
      await expectState(page, 2, 'Stored');
      await expectTotals(page, 2, 31);
    },
  },
  {
    name: 'a small window, then a narrow one',
    viewport: { width: 568, height: 320 },
    run: async (page) => {
      await expectFits(page);
      await choose(page, 4);
      await expectState(page, 4, 'Calculated');
      await expectTotals(page, 4, 41);
      await pressD4(page);

      await narrowWindow(page);
      await expectState(page, 4, 'Calculated');
      // The resize must keep the total in view, because the state line names D4.
      await pressD4(page);
      await expectTotals(page, 4, 41);
      await button(page, 'Stored sheet').click(wait);
      await expectState(page, 2, 'Stored');
      await expectFits(page);
      await pressD4(page);
      await expectTotals(page, 2, 31);
    },
  },
  {
    name: 'a refused edit leaves the total and the sheet controls in view on a touch screen',
    viewport: { width: 481, height: 320 },
    touch: true,
    run: async (page) => {
      await choose(page, 4);
      await expectState(page, 4, 'Calculated');
      for (const size of [
        { width: 481, height: 320 },
        { width: 640, height: 370 },
        { width: 481, height: 421 },
        { width: 320, height: 421 },
      ]) {
        await page.setViewportSize(size);
        if (size.width === 320)
          await expect(page.getByRole('menuitem', { name: 'More menus' })).toBeVisible(wait);
        await expectFits(page);
        await pressD4(page);
        const row = page.locator('.xlsx-row-heads [data-row="3"]');
        const tab = page.getByRole('tab', { name: 'Items' });
        const initial = await row.boundingBox();
        await page.keyboard.type('9');
        const refusal = page.locator('.xlsx-refusal');
        await expect(refusal).toBeVisible(wait);
        await expect(tab).toBeInViewport({ ratio: 0.95, ...wait });
        await expectFormula(page);
        await expectTotals(page, 4, 41);
        const bottom = await row.boundingBox();
        const message = await refusal.boundingBox();
        if (!initial || !bottom || !message) throw new Error('Missing row or message.');
        expect(Math.abs(initial.y - bottom.y), 'row 4 stays in place').toBeLessThan(1);
        expect(bottom.y + bottom.height, 'row 4 is above the message').toBeLessThanOrEqual(
          message.y + 0.5
        );
        await expect
          .poll(() => refusal.evaluate((el) => el.scrollHeight - el.clientHeight), wait)
          .toBeLessThanOrEqual(1);
        await page.keyboard.press('ArrowLeft');
        await expect(nameBox(page)).toHaveValue('C4', wait);
        await expect(refusal).toHaveCount(0, wait);

        // A range adds three amounts to the footer. It must not push the tab or the message away.
        await nameBox(page).fill('D2:D4');
        await nameBox(page).press('Enter');
        await expect(page.getByRole('status', { name: 'Selection totals' })).toContainText(
          'Sum 82',
          wait
        );
        await expect(tab).toBeInViewport({ ratio: 0.95, ...wait });
        await page.keyboard.type('9');
        await expect(nameBox(page)).toHaveValue('D2:D4', wait);
        await expect(refusal).toBeInViewport({ ratio: 0.95, ...wait });
        await expect(tab).toBeInViewport({ ratio: 0.95, ...wait });
        await expectD4InView(page);
        await expectTotals(page, 4, 41);
        await page.keyboard.press('ArrowLeft');
        await expect(refusal).toHaveCount(0, wait);
      }
    },
  },
  {
    name: 'a resize with B2 active keeps the total in view',
    viewport: { width: 568, height: 320 },
    run: async (page) => {
      await expect(nameBox(page)).toHaveValue('B2', wait);
      await expectD4InView(page);
      await narrowWindow(page);
      await expectD4InView(page);
      await page.setViewportSize(DESKTOP);
      await expect(page.getByRole('menuitem', { name: 'Data', exact: true })).toBeVisible(wait);
      await expectFits(page);
      await expect(nameBox(page)).toHaveValue('B2', wait);
    },
  },
  {
    name: 'the sheet controls work and keep their state after a calculation',
    viewport: { width: 1280, height: 720 },
    run: async (page) => {
      await expectFits(page);
      await expectD4InView(page);
      await expect(page.getByRole('tab', { name: 'Items' })).toHaveAttribute(
        'aria-selected',
        'true',
        wait
      );
      const zoom = page.locator('.xlsx-zoom-level');
      await expect(zoom).toHaveText('100%', wait);
      await page.getByRole('button', { name: 'Zoom in', exact: true }).click(wait);
      await expect(zoom).toHaveText('110%', wait);
      await nameBox(page).fill('D2:D3');
      await nameBox(page).press('Enter');
      const totals = page.getByRole('status', { name: 'Selection totals' });
      await expect(totals).toContainText('Sum 31', wait);

      await choose(page, 4);
      await expectState(page, 4, 'Calculated');
      await expect(nameBox(page)).toHaveValue('D2:D3', wait);
      await expect(totals).toContainText('Sum 41', wait);
      await expect(zoom).toHaveText('110%', wait);

      // F6 goes from the footer to the quantities, then to the menu bar, and Shift+F6 goes back.
      const four = page.getByRole('button', { name: 'Calculate with quantity 4' });
      await page.getByRole('tab', { name: 'Items' }).focus();
      await page.keyboard.press('F6');
      await expect(four).toBeFocused(wait);
      await page.keyboard.press('F6');
      await expect(page.getByRole('menuitem', { name: 'File', exact: true })).toBeFocused(wait);
      await page.keyboard.press('Shift+F6');
      await expect(four).toBeFocused(wait);
    },
  },
  {
    name: 'no menu, toolbar or key edits, opens or saves a sheet',
    run: async (page) => {
      const requests = watchRequests(page);
      const downloads: string[] = [];
      page.on('download', (file) => downloads.push(file.suggestedFilename()));
      const file = page.getByRole('menuitem', { name: 'File', exact: true });
      const copy = page.getByRole('menuitem', { name: 'Download the calculated copy' });

      const toolbar = page.getByRole('toolbar', { name: 'Formatting controls' });
      await expect(toolbar.getByRole('button', { name: 'Bold' })).toBeDisabled(wait);
      await pressD4(page);
      await page.keyboard.type('9');
      await page.keyboard.press('Delete');
      await page.keyboard.press('Control+s');
      await expectFormula(page);
      await expectTotals(page, 2, 31);

      await file.click(wait);
      const rows = page.getByRole('menu', { name: 'File' }).getByRole('menuitem');
      await expect(rows).toHaveText(
        ['Show the stored sheet', 'Download the calculated copy'].map((text) => new RegExp(text)),
        wait
      );
      await expect(page.locator('[data-slot="file.save"], [data-slot="file.open"]')).toHaveCount(0);
      await expect(page.locator('input[type="file"]')).toHaveCount(0);
      await expect(copy).toBeDisabled(wait);
      await copy.click({ force: true, ...wait });
      expect(downloads, 'the downloads').toEqual([]);
      expect(requests, 'the requests').toEqual([]);
      await page.keyboard.press('Escape');

      // The menu row and the button have the same guard, and each gives the server's file.
      await choose(page, 4);
      await expectState(page, 4, 'Calculated');
      await file.click(wait);
      const [saved] = await Promise.all([page.waitForEvent('download', wait), copy.click(wait)]);
      expect(downloads, 'the downloads').toEqual(['Items-B2-4.xlsx']);
      checkCopy(new Uint8Array(readFileSync(await saved.path())));
    },
  },
  {
    name: 'a theme change keeps the sheet, requests nothing and stays after a reload',
    run: async (page) => {
      const shell = page.locator('.demo-root');
      const dark = page.getByRole('radio', { name: 'Dark', exact: true });
      await choose(page, 4);
      await expectState(page, 4, 'Calculated');
      await expect(shell).not.toHaveClass(/\bdark\b/, wait);
      const requests = watchRequests(page);
      const light = await shell.evaluate((node) => getComputedStyle(node).backgroundColor);
      await dark.click(wait);
      await expect(shell).toHaveClass(/\bdark\b/, wait);
      await expect(shell).not.toHaveCSS('background-color', light, wait);
      await expectState(page, 4, 'Calculated');
      await expectTotals(page, 4, 41);
      expect(requests, 'the requests').toEqual([]);
      await page.reload(wait);
      await expect(dark).toBeChecked(wait);
      await expectState(page, 2, 'Stored');
    },
  },
];

/**
 * The downloaded copy opens and holds the new quantity and totals. Each formula stays in `x:f`
 * (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) with its result in `x:v` (18.3.1.96). The copy
 * keeps manual calculation and asks for none on load (`x:calcPr`, `CT_CalcPr`, 18.2.2).
 */
function checkCopy(bytes: Uint8Array): void {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(`the downloaded copy does not open (${read.error.reason})`);
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('the downloaded copy is not a package');
  const part = (name: string) => new TextDecoder().decode(zip.entries.get(name));
  const sheet = part('/xl/worksheets/sheet1.xml');
  expect(sheet).toContain('<c r="B2"><v>4</v></c>');
  expect(sheet).toContain('<c r="D2"><f>B2*C2</f><v>20</v></c>');
  expect(sheet).toContain('<c r="D3"><f>B3*C3</f><v>21</v></c>');
  expect(sheet).toContain('<c r="D4"><f>SUM(D2:D3)</f><v>41</v></c>');
  const workbook = part('/xl/workbook.xml');
  expect(workbook).toContain('calcMode="manual"');
  expect(workbook).not.toContain('fullCalcOnLoad');
}

const browser = await chromium.launch({ headless: !HEADED });
let failed = 0;
try {
  for (const step of STEPS) {
    const context = await browser.newContext({
      acceptDownloads: true,
      viewport: step.viewport ?? DESKTOP,
      hasTouch: step.touch ?? false,
    });
    const page = await context.newPage();
    const errors: string[] = [];
    page.on('console', (message) => {
      if (message.type() === 'error') errors.push(message.text());
    });
    page.on('pageerror', (error) => errors.push(error.message));
    try {
      await page.goto(address, wait).catch((cause: unknown) => {
        throw new Error(`no page at ${address}. Start it with: bun run demo:calculate`, { cause });
      });
      await expectState(page, 2, 'Stored');
      await expectTotals(page, 2, 31);
      await step.run(page);
      const at = step.expected ? errors.findIndex((text) => step.expected!.test(text)) : -1;
      if (step.expected && at < 0) throw new Error('the expected console error did not occur');
      if (at >= 0) errors.splice(at, 1);
      if (errors.length) throw new Error(`console: ${errors.join(' | ')}`);
      console.log(`${step.name}: ok`);
    } catch (cause) {
      failed++;
      const why = Bun.stripANSI(cause instanceof Error ? cause.message : String(cause));
      console.log(`${step.name}: FAILED, ${why}`);
      await screenshotOf(page, `calculate-${step.name}`);
    } finally {
      await context.close();
    }
  }
} finally {
  await browser.close();
}
console.log(failed ? `${failed} of ${STEPS.length} steps FAILED` : `${STEPS.length} steps passed`);
process.exit(failed ? 1 : 0);
