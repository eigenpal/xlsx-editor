// The browser run of the number format dialog checks, in its own process (`index.ts` starts it):
//
//   bun scripts/bench/action-owners/format-dialog/run.ts --adapter react|vue
//
// It starts the route suite's page server of one adapter (`scripts/bench/action-routes/server.ts`,
// a local Vite server on a loopback port) and one headless browser, and runs every case of
// `cases.ts` in a new browser context. The page is the route suite's page: the real `XlsxEditor`
// component with its toolbar, and the probe `window.__routes`, which only opens the generated
// workbook, reads state, counts listener work, saves, and switches the mode through the instance
// API. Every press of a route or an opener is a real pointer input of the browser.
//
// stdout: one JSON line, `{ schema, adapter, rows }`. Each row holds the check, the state, the
// input digest and the observation, or a fixed error code. It holds no workbook text beyond the
// fixed codes of `cases.ts`, no path and no stack. stderr: one fixed line for each case.
// The exit status is 0 when every case ran, 1 when one failed to run, 2 when the run cannot start.

import { chromium, type Browser, type Page } from '@playwright/test';
import { killTree, watchBrowser } from '../../../hang/watchdog.ts';
import { withRelease } from '../../action-routes/release.ts';
import { startPageServer } from '../../action-routes/server.ts';
import type { RoutesPage, StateView, WorkView } from '../../action-routes/page/probe.ts';
import {
  ADAPTERS,
  ALL_CASES,
  dialogWorkbook,
  inputDigest,
  inputOf,
  type DialogAdapter,
  type DialogCase,
  type Observation,
} from './cases.ts';
import { observe, ObserveFailure } from './observe.ts';

/** The version of the output shape. */
export const RUN_SCHEMA = 1;
const STEP_MS = 30_000;
const BROWSER_MS = 600_000;
const SETTLE_MS = 300;

const DIALOG = '.xlsx-dialog';
const APPLY = `${DIALOG} [data-slot="number.custom"]`;
const OPTIONS = `${DIALOG} select.xlsx-dialog__list option`;
const FIELD = `${DIALOG} input.xlsx-dialog__input`;
const FORMAT_LIST = '.xlsx-editor [data-slot="number.format"]';
const MORE = '[data-list-more][data-slot="number.custom"]';

/** A run failure with a fixed code. */
class CaseFailure extends Error {
  constructor(readonly code: string) {
    super(code);
  }
}

export interface RunRow {
  readonly check: string;
  readonly state: string;
  readonly inputDigest: string;
  readonly observation: Observation | null;
  readonly error: string | null;
}

function call<K extends keyof RoutesPage>(
  page: Page,
  name: K,
  ...args: Parameters<RoutesPage[K]>
): Promise<Awaited<ReturnType<RoutesPage[K]>>> {
  return page.evaluate(
    ([n, a]) =>
      (
        (window as unknown as { __routes: Record<string, (...x: unknown[]) => unknown> }).__routes[
          n as string
        ] as (...x: unknown[]) => unknown
      )(...(a as unknown[])),
    [name, args] as const
  ) as never;
}

async function settle(page: Page): Promise<void> {
  await page.evaluate(
    () => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())))
  );
  await page.waitForTimeout(SETTLE_MS);
}

/** A press at the center of the one visible element of `selector`. False when there is none. */
async function press(page: Page, selector: string, nth = 0, clicks = 1): Promise<boolean> {
  const all = page.locator(selector);
  if ((await all.count()) <= nth) return false;
  const el = all.nth(nth);
  if (!(await el.isVisible())) return false;
  await el.scrollIntoViewIfNeeded();
  const box = await el.boundingBox();
  if (!box) return false;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2, { clickCount: clicks });
  return true;
}

/**
 * Whether the "More number formats" opener can open the dialog: the number format list opens
 * from a real press, and holds the opener with no `aria-disabled`. The list closes after the read.
 */
async function openerEnabled(page: Page): Promise<boolean> {
  if (!(await press(page, FORMAT_LIST))) return false;
  await settle(page);
  const more = page.locator(MORE);
  const enabled =
    (await more.count()) === 1 &&
    (await more.first().isVisible()) &&
    (await more.first().getAttribute('aria-disabled')) !== 'true';
  await page.keyboard.press('Escape');
  await settle(page);
  return enabled;
}

/** Opens the dialog through the real list and opener. Fails the case when it does not open. */
async function openDialog(page: Page): Promise<void> {
  if (!(await press(page, FORMAT_LIST))) throw new CaseFailure('no-format-list');
  await settle(page);
  if (!(await press(page, MORE))) throw new CaseFailure('no-opener');
  await settle(page);
  if ((await page.locator(DIALOG).count()) !== 1) throw new CaseFailure('dialog-not-open');
}

/** Installs the fault of a control row in the page. It never changes the editor source. */
async function inject(page: Page, k: DialogCase): Promise<void> {
  if (k.control === 'absent-consumer')
    await page.evaluate((apply) => {
      window.addEventListener(
        'click',
        (e) => {
          if ((e.target as Element | null)?.closest?.(apply)) e.stopImmediatePropagation();
        },
        true
      );
    }, APPLY);
  else if (k.control === 'wrong-outcome')
    await page.evaluate(() => {
      // The double click reaches another consumer: bold on A1, through the instance API.
      const routes = (window as unknown as { __routes: RoutesPage }).__routes;
      window.addEventListener(
        'dblclick',
        (e) => {
          if (!(e.target as Element | null)?.closest?.('select.xlsx-dialog__list')) return;
          e.stopImmediatePropagation();
          const a1 = { ref: 'A1', row: 0, col: 0 } as const;
          routes.setup({
            id: 'bold-a1',
            kind: 'toggle-bold',
            target: a1,
            value: null,
            returnTo: a1,
          });
        },
        true
      );
    });
}

function save(page: Page): Promise<{ bytes: number[]; revision: number } | null> {
  return call(page, 'save');
}

async function runCase(browser: Browser, url: string, k: DialogCase): Promise<Observation> {
  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    locale: 'en-US',
    timezoneId: 'UTC',
    deviceScaleFactor: 1,
    serviceWorkers: 'block',
  });
  const errors: string[] = [];
  return withRelease(
    async () => {
      // Every request off the origin of the page server is refused: no check may fetch.
      const origin = new URL(url).origin;
      await context.route('**/*', (route) => {
        let allowed = false;
        try {
          allowed = new URL(route.request().url()).origin === origin;
        } catch {
          allowed = false;
        }
        return allowed ? route.continue() : route.abort('blockedbyclient');
      });
      const page = await context.newPage();
      page.setDefaultTimeout(STEP_MS);
      page.on('pageerror', () => errors.push('pageerror'));
      page.on('console', (m) => {
        if (m.type() === 'error') errors.push('console-error');
      });
      page.on('dialog', (d) => void d.dismiss());
      await page.goto(url);
      await page.waitForFunction(() => '__routes' in window, undefined, { timeout: STEP_MS });
      const input = inputOf(k);
      const bytes = dialogWorkbook();
      await call(page, 'open', { bytes: Array.from(bytes), mode: 'edit' });
      if (!(await call(page, 'select', 0, 0))) throw new CaseFailure('select-refused');
      // The baseline: the bytes, the revision and the listener work before the dialog opens,
      // so the opening, the input, a switch to view mode and the press all count.
      const before = await save(page);
      if (!before) throw new CaseFailure('no-bytes');
      const stateBefore: StateView = await call(page, 'state');
      await call(page, 'resetWork');

      await openDialog(page);
      if (input.typed !== null) await page.locator(FIELD).fill(input.typed);
      if (input.toView) {
        if (!(await call(page, 'setMode', 'view'))) throw new CaseFailure('view-refused');
        await settle(page);
      }
      await inject(page, k);
      // The route: a real press of the Apply button, or a real double click on the listed code.
      // In the read-only state the dialog has closed, so there is no control to press.
      const dispatched =
        input.option === null
          ? await press(page, APPLY)
          : await press(page, OPTIONS, input.option, 2);
      await settle(page);
      const work: WorkView = await call(page, 'work');
      const stateAfter: StateView = await call(page, 'state');
      const dialogOpen = (await page.locator(DIALOG).count()) > 0;
      const after = await save(page);
      if (!after) throw new CaseFailure('no-bytes');
      const opener = dialogOpen ? null : await openerEnabled(page);
      if (errors.length > 0) throw new CaseFailure('page-errors');
      try {
        return observe(k, bytes, {
          before: new Uint8Array(before.bytes),
          after: new Uint8Array(after.bytes),
          revisionBefore: stateBefore.revision,
          revisionAfter: stateAfter.revision,
          changeEvents: work.changeEvents,
          rejectionEvents: work.rejectionEvents,
          dispatched,
          dialogOpen,
          openerEnabled: opener,
          refusal: stateAfter.refusal,
        });
      } catch (error) {
        throw new CaseFailure(error instanceof ObserveFailure ? error.code : 'observe-failed');
      }
    },
    () => [() => context.close()]
  );
}

/** Runs every case of one adapter in its own page server and browser, and releases both. */
export async function runAdapter(adapter: DialogAdapter): Promise<RunRow[]> {
  const { url, server } = await startPageServer(adapter);
  let pid: number | undefined;
  let browserServer: Awaited<ReturnType<typeof chromium.launchServer>> | undefined;
  let browser: Browser | undefined;
  const watch = { stop: () => undefined as void, tripped: () => null as string | null };
  return withRelease(
    async () => {
      browserServer = await chromium
        .launchServer({ channel: 'chrome', headless: true })
        .catch(() => chromium.launchServer({ headless: true }));
      pid = browserServer.process().pid;
      if (pid !== undefined) Object.assign(watch, watchBrowser(pid, BROWSER_MS));
      browser = await chromium.connect(browserServer.wsEndpoint());
      const rows: RunRow[] = [];
      for (const k of ALL_CASES) {
        const digest = inputDigest(adapter, k);
        try {
          const observation = await runCase(browser, url, k);
          rows.push({
            check: k.check,
            state: k.state,
            inputDigest: digest,
            observation,
            error: null,
          });
          process.stderr.write(`${adapter} ${k.check}: ${observation.code}\n`);
        } catch (error) {
          const code = error instanceof CaseFailure ? error.code : 'case-error';
          rows.push({
            check: k.check,
            state: k.state,
            inputDigest: digest,
            observation: null,
            error: code,
          });
          process.stderr.write(`${adapter} ${k.check}: error ${code}\n`);
          if (watch.tripped()) break;
        }
      }
      return rows;
    },
    () => [
      () => watch.stop(),
      () => browser?.close(),
      () => browserServer?.close(),
      async () => {
        const child = browserServer?.process();
        if (pid !== undefined && child?.exitCode === null && child.signalCode === null)
          await killTree(pid);
      },
      () => server.close(),
    ]
  );
}

if (import.meta.main) {
  const argv = process.argv.slice(2);
  const adapter = argv[0] === '--adapter' ? argv[1] : undefined;
  if (argv.length !== 2 || !ADAPTERS.includes(adapter as DialogAdapter)) {
    process.stderr.write('format-dialog: bad arguments\n');
    process.exit(2);
  }
  runAdapter(adapter as DialogAdapter).then(
    (rows) => {
      process.stdout.write(`${JSON.stringify({ schema: RUN_SCHEMA, adapter, rows })}\n`);
      process.exit(rows.some((r) => r.error !== null) ? 1 : 0);
    },
    () => {
      process.stderr.write('format-dialog: the run did not start\n');
      process.exit(2);
    }
  );
}
