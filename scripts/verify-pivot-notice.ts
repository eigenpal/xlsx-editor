// The browser check of the pivot table notice (change `workbook-pivot-tables`, task 1.4)
// in both demos.
//
//   bun scripts/verify-pivot-notice.ts                     both demos
//   bun scripts/verify-pivot-notice.ts --demo vue          one demo (repeat the option for more)
//   bun scripts/verify-pivot-notice.ts --reopen            also save, reopen, and check the copy
//
// It starts the dev server of each demo, opens the small synthetic worked case of
// `scripts/fixtures/pivot-report-cases.ts` from the demo's file input, and checks what only a
// browser engine lays out, one result line for each demo. After each step, the stored output of
// both reports is checked: `Report!D7` (the grand total of `Sales`) shows 60 and `Report!F4`
// (the total of `Filtered`) shows 30, so the editor refreshed nothing.
//
// - Open: the source sheet `Data` shows no pivot notice. `Report` shows the stored-output notice
//   as a live status node; its full text is visible and not cut, the strip covers no cell of the
//   grid, and the text never says that the output is current.
// - Edit: a value typed into the source cell `Data!C2` shows the stale notice on `Data` and on
//   `Report`.
// - Undo with the keyboard: `Data!C2` shows 10 again, `Data` shows no pivot notice, and `Report`
//   shows the stored-output notice.
// - Redo with the keyboard: `Data!C2` shows 25, and both sheets show the stale notice again.
// - Save and reopen, with `--reopen` only: the demo's Save downloads the copy. The copy's cache
//   definition states `invalid="1"` (`CT_PivotCacheDefinition`, ECMA-376 Part 1, 18.10.1.67),
//   and the reopened copy shows the stale notice for that flag on `Report`, with `Data!C2` 25 and
//   the stored totals. This needs the typed invalidation of a save. Without `--reopen`, the line
//   says that the step did not run.
//
// The texts, the states, and the work counts are happy-dom tests
// (`packages/core/src/editor/__tests__/pivot-feedback.test.ts`,
// `packages/react/src/__tests__/pivot-notice.test.tsx`, `packages/vue/test/pivot-notice.test.ts`).
// Any console error or page error fails the demo. A failure writes a screenshot to
// `screenshots/pivot-<demo>.png`. Set `DEMO_HEADED=1` to watch the run.

import type { Page } from '@playwright/test';
import { chromium } from '@playwright/test';
import { mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createServer } from 'vite';
import { readZip } from '@eigenpal/ooxml-core';
import { buildPivotWorkbook } from './fixtures/pivot-report-cases.ts';
import { HEADED, showsSheet, WAIT_MS } from './verify-demo-browser.ts';

const ROOT = join(import.meta.dir, '..');
const DEMOS = { react: 'examples/vite', vue: 'examples/vue' } as const;
type Demo = keyof typeof DEMOS;
const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';

const STORED = 'shows stored values.';
const STALE = 'may be out of date. An edit may have changed its source cells.';
const INVALID = 'may be out of date. The file marks its data for refresh.';
const CURRENT = /\b(is|are) current\b/;

interface Options {
  readonly demos: Demo[];
  readonly reopen: boolean;
}

function optionsOf(args: readonly string[]): Options {
  const demos: Demo[] = [];
  let reopen = false;
  for (let i = 0; i < args.length; i += 1) {
    if (args[i] === '--reopen') {
      reopen = true;
      continue;
    }
    const value = args[i] === '--demo' ? args[(i += 1)] : undefined;
    if (value !== 'react' && value !== 'vue') {
      console.error('usage: bun scripts/verify-pivot-notice.ts [--demo react|vue]... [--reopen]');
      process.exit(2);
    }
    if (!demos.includes(value)) demos.push(value);
  }
  return { demos: demos.length ? demos : ['react', 'vue'], reopen };
}

/** The full text of the notice that names a pivot table, or null for none. */
function pivotNotice(page: Page): Promise<string | null> {
  return page.evaluate(() => {
    const nodes = [...document.querySelectorAll('.xlsx-status-strip .xlsx-notice-full')];
    return nodes.map((n) => n.textContent ?? '').find((t) => t.includes('pivot table')) ?? null;
  });
}

/** Waits until the pivot notice holds `text`, or until no notice names a pivot table. */
async function waitForNotice(page: Page, text: string | null, when: string): Promise<void> {
  await page
    .waitForFunction(
      (want) => {
        const nodes = [...document.querySelectorAll('.xlsx-status-strip .xlsx-notice-full')];
        const got = nodes.map((n) => n.textContent ?? '').find((t) => t.includes('pivot table'));
        return want === null ? got === undefined : (got ?? '').includes(want);
      },
      text,
      { timeout: WAIT_MS }
    )
    .catch(async () => {
      throw new Error(`${when}, the pivot notice is "${await pivotNotice(page)}", not "${text}"`);
    });
}

/** What the page lays out for the pivot notice. */
function noticeLayout(page: Page) {
  return page.evaluate(() => {
    const full = [...document.querySelectorAll<HTMLElement>('.xlsx-notice-full')].find((n) =>
      n.textContent?.includes('pivot table')
    );
    const node = full?.closest<HTMLElement>('.xlsx-notice');
    const strip = document.querySelector<HTMLElement>('.xlsx-status-strip');
    const scroller = document.querySelector<HTMLElement>('.xlsx-scroller');
    if (!full || !node || !strip || !scroller) throw new Error('no pivot notice, strip, or grid');
    const style = getComputedStyle(full);
    return {
      role: node.getAttribute('role'),
      shown: style.display !== 'none' && style.visibility !== 'hidden' && full.offsetHeight > 0,
      cut: full.scrollWidth > full.clientWidth + 1 || full.scrollHeight > full.clientHeight + 1,
      stripTop: strip.getBoundingClientRect().top,
      gridBottom: scroller.getBoundingClientRect().bottom,
    };
  });
}

/** Selects `ref` from the name box, and returns the text of the cell content field. */
async function goTo(page: Page, ref: string): Promise<string> {
  const nameBox = page.getByRole('textbox', { name: 'Cell reference' });
  await nameBox.fill(ref);
  await nameBox.press('Enter');
  return page.getByRole('textbox', { name: 'Cell content' }).inputValue();
}

async function showSheet(page: Page, name: string): Promise<void> {
  await page.getByRole('tab', { name, exact: true }).click();
  if (!(await showsSheet(page, name))) throw new Error(`no sheet ${name}`);
}

/**
 * Checks one state: `Data!C2`, the pivot notice of `Data` and of `Report`, and the stored totals
 * of both reports. Ends on `Report`.
 */
async function checkState(
  page: Page,
  when: string,
  want: { readonly c2: string; readonly data: string | null; readonly report: string }
): Promise<void> {
  await showSheet(page, 'Data');
  const c2 = await goTo(page, 'C2');
  if (c2 !== want.c2) throw new Error(`${when}, Data!C2 shows "${c2}", not ${want.c2}`);
  await waitForNotice(page, want.data, `${when}, on Data`);
  await showSheet(page, 'Report');
  await waitForNotice(page, want.report, `${when}, on Report`);
  const said = (await pivotNotice(page)) ?? '';
  if (CURRENT.test(said)) throw new Error(`${when}, the notice says that the output is current`);
  for (const [ref, value] of [
    ['D7', '60'],
    ['F4', '30'],
  ] as const) {
    const shown = await goTo(page, ref);
    if (shown !== value)
      throw new Error(`${when}, the stored Report!${ref} shows "${shown}", not ${value}`);
  }
}

/** Saves with the demo's Save as a download, and returns the bytes. */
async function saveCopy(page: Page): Promise<Uint8Array> {
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: WAIT_MS }),
    page.locator('.demo-topbar').getByRole('button', { name: 'Save', exact: true }).click(),
  ]);
  const failure = await download.failure();
  if (failure) throw new Error(`the download failed: ${failure}`);
  return new Uint8Array(readFileSync(await download.path()));
}

/** Whether the cache definition of `bytes` states `invalid` as true (18.10.1.67). */
function statesInvalid(bytes: Uint8Array): boolean {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(`the saved copy does not read (${zip.reason})`);
  const part = zip.entries.get(CACHE);
  if (!part) throw new Error('the saved copy has no cache definition part');
  return /<(?:\w+:)?pivotCacheDefinition\b[^>]*\binvalid="(?:1|true)"/.test(
    new TextDecoder().decode(part)
  );
}

async function runDemo(demo: Demo, reopen: boolean): Promise<boolean> {
  const root = join(ROOT, DEMOS[demo]);
  const server = await createServer({
    configFile: join(root, 'vite.config.ts'),
    root,
    server: { host: '127.0.0.1', port: 5310, strictPort: false },
    logLevel: 'error',
  });
  await server.listen();
  const url = server.resolvedUrls?.local[0] ?? 'http://127.0.0.1:5310/';
  const browser = await chromium.launch({ headless: !HEADED });
  const page = await browser.newPage({
    viewport: { width: 1280, height: 800 },
    acceptDownloads: true,
  });
  // Both demos download a save when the browser has no file save picker.
  await page.addInitScript(() => {
    delete (window as unknown as { showSaveFilePicker?: unknown }).showSaveFilePicker;
  });
  const errors: string[] = [];
  page.on('console', (m) => void (m.type() === 'error' && errors.push(m.text())));
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('dialog', (d) => void d.accept());
  const fileInput = page.locator('.demo-topbar input[type=file]').first();
  try {
    await page.goto(url);
    await page.locator('[role=grid]').first().waitFor({ timeout: 60_000 });
    await fileInput.setInputFiles({
      name: 'pivot-report.xlsx',
      mimeType: MIME,
      buffer: Buffer.from(buildPivotWorkbook()),
    });
    if (!(await showsSheet(page, 'Data'))) throw new Error('the pivot workbook did not open');
    await checkState(page, 'at open', { c2: '10', data: null, report: STORED });
    const layout = await noticeLayout(page);
    if (layout.role !== 'status') throw new Error(`the notice role is ${layout.role}`);
    if (!layout.shown) throw new Error('the stored-output notice is not visible');
    if (layout.cut) throw new Error('the stored-output notice is cut');
    if (layout.stripTop < layout.gridBottom - 1)
      throw new Error(`the strip covers the grid (${layout.stripTop} < ${layout.gridBottom})`);
    await showSheet(page, 'Data');
    await goTo(page, 'C2');
    await page.locator('.xlsx-scroller').first().focus();
    await page.keyboard.type('25');
    await page.keyboard.press('Enter');
    await checkState(page, 'after the edit', { c2: '25', data: STALE, report: STALE });
    await page.locator('.xlsx-scroller').first().focus();
    await page.keyboard.press('ControlOrMeta+z');
    await checkState(page, 'after undo', { c2: '10', data: null, report: STORED });
    await page.locator('.xlsx-scroller').first().focus();
    await page.keyboard.press('ControlOrMeta+y');
    await checkState(page, 'after redo', { c2: '25', data: STALE, report: STALE });
    let reopened = 'reopen: not checked; pass --reopen once a save writes the typed invalidation';
    if (reopen) {
      const bytes = await saveCopy(page);
      if (!statesInvalid(bytes))
        throw new Error('the saved copy of an edited source does not state invalid="1"');
      await fileInput.setInputFiles({
        name: 'pivot-report-saved.xlsx',
        mimeType: MIME,
        buffer: Buffer.from(bytes),
      });
      await page.waitForFunction(
        () =>
          document.querySelector<HTMLInputElement>('.demo-topbar .demo-file__name')?.value ===
          'pivot-report-saved',
        null,
        { timeout: WAIT_MS }
      );
      await checkState(page, 'after save and reopen', { c2: '25', data: null, report: INVALID });
      reopened = 'the saved copy states invalid="1" and opens with the stale notice';
    }
    if (errors.length) throw new Error(`page errors: ${errors.join(' | ')}`);
    console.log(
      `${demo}: passed, the stored totals stayed 60 and 30 at open, after the edit, undo, and ` +
        `redo, the notices followed each step, and the strip covered no cell; ${reopened}`
    );
    return true;
  } catch (cause) {
    const shots = join(ROOT, 'screenshots');
    mkdirSync(shots, { recursive: true });
    await page.screenshot({ path: join(shots, `pivot-${demo}.png`) }).catch(() => {});
    console.log(`${demo}: FAILED, ${(cause as Error).message}`);
    return false;
  } finally {
    await browser.close();
    await server.close();
  }
}

const options = optionsOf(process.argv.slice(2));
let passed = true;
for (const demo of options.demos) passed = (await runDemo(demo, options.reopen)) && passed;
process.exit(passed ? 0 : 1);
