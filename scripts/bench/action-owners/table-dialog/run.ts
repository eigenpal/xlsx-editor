// The browser run of the table dialog checks, in its own process (`index.ts` starts it):
//
//   bun scripts/bench/action-owners/table-dialog/run.ts --adapter react|vue
//
// It starts the page server of one adapter (`scripts/bench/action-routes/server.ts`) on a port of
// its own and one headless browser, and runs every row of `browser-cases.ts` in a new browser
// context. The page is the route suite's page with the menu bar and the context menu: the real
// `XlsxEditor` component and the probe `window.__routes`, which only opens the generated workbook,
// selects a cell, reads state, saves, and changes the mode. Every press is a real input of the
// browser. A press goes to the control also while it is off: it must then do nothing.
//
// stdout: one JSON line, `{ schema, adapter, rows }`. A row holds the case, the fault, and the
// observation or null. stderr: one fixed line for each row. The exit status is 0 when every row
// ran, 1 when one did not, and 2 when the run cannot start.

import { chromium, type Browser, type Locator, type Page } from '@playwright/test';
import en from '../../../../packages/i18n/en.json' with { type: 'json' };
import { killTree, watchBrowser } from '../../../hang/watchdog.ts';
import type { RoutesPage } from '../../action-routes/page/probe.ts';
import { withRelease } from '../../action-routes/release.ts';
import { startPageServer } from '../../action-routes/server.ts';
import { book, readTable } from './book.ts';
import {
  PAGE_ADAPTERS,
  RUNS,
  type BrowserCase,
  type Fault,
  type Observation,
  type PageAdapter,
  type Step,
} from './browser-cases.ts';

export const RUN_SCHEMA = 1;
/** The port of each adapter's page. No other check of the repository uses them. */
const PORTS: Readonly<Record<PageAdapter, number>> = { react: 5643, vue: 5644 };
const STEP_MS = 30_000;
const BROWSER_MS = 900_000;
const SETTLE_MS = 200;

const DIALOG = '.xlsx-dialog';
const SLOT = '[data-slot="table.filter"]';
const FORMAT_LIST = '.xlsx-toolbar [data-slot="number.format"]';
const MORE_FORMATS = '[data-list-more][data-slot="number.custom"]';

export interface RunRow {
  readonly name: string;
  readonly fault: Fault | null;
  readonly observation: Observation | null;
}

const call = <K extends keyof RoutesPage>(
  page: Page,
  name: K,
  ...args: Parameters<RoutesPage[K]>
): Promise<Awaited<ReturnType<RoutesPage[K]>>> =>
  page.evaluate(
    ([n, a]) =>
      (window as unknown as { __routes: Record<string, (...x: unknown[]) => unknown> }).__routes[
        n as string
      ]!(...(a as unknown[])),
    [name, args] as const
  ) as never;

async function settle(page: Page): Promise<void> {
  await page.evaluate(
    () => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())))
  );
  await page.waitForTimeout(SETTLE_MS);
}

/** A real press at the center of the one visible element of `at`. False when there is none. */
async function press(page: Page, at: Locator, which: 'left' | 'right' = 'left'): Promise<boolean> {
  if ((await at.count()) !== 1 || !(await at.isVisible())) return false;
  await at.scrollIntoViewIfNeeded();
  const box = await at.boundingBox();
  if (!box) return false;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2, { button: which });
  await settle(page);
  return true;
}

/** Change to view mode, unless the fault `mode-kept` keeps the mode. */
async function toView(page: Page, fault: Fault | null): Promise<boolean> {
  const done = fault === 'mode-kept' || (await call(page, 'setMode', 'view'));
  await settle(page);
  return done;
}

async function run(page: Page, k: BrowserCase, step: Step, fault: Fault | null): Promise<boolean> {
  const dialog = page.locator(DIALOG);
  const box = (text: string) =>
    dialog.locator('.xlsx-dialog__choices label').filter({ hasText: text }).locator('input');
  switch (step.do) {
    case 'toolbar':
      return press(page, page.locator(`.xlsx-toolbar ${SLOT}`));
    case 'menu':
      return (
        (await press(page, page.locator('[data-menu="data"] > [role="menuitem"]'))) &&
        press(page, page.locator(`[role="menu"] ${SLOT}`))
      );
    case 'context':
      // The outline of the active cell gives the point of the secondary press.
      return (
        (await press(page, page.locator('.xlsx-active-cell'), 'right')) &&
        press(page, page.locator(`.xlsx-context-menu ${SLOT}`))
      );
    case 'contextKey':
      await call(page, 'focusGrid');
      await page.keyboard.press('Shift+F10');
      await settle(page);
      return press(page, page.locator(`.xlsx-context-menu ${SLOT}`));
    case 'formats':
      return (
        (await press(page, page.locator(FORMAT_LIST))) && press(page, page.locator(MORE_FORMATS))
      );
    case 'formatsInView':
      return (
        (await press(page, page.locator(FORMAT_LIST))) &&
        (await toView(page, fault)) &&
        press(page, page.locator(MORE_FORMATS))
      );
    case 'type':
      await call(page, 'focusGrid');
      await page.keyboard.type(step.text);
      await settle(page);
      return true;
    case 'choice':
      return press(page, box(step.text));
    case 'all':
      return press(page, dialog.locator('fieldset > label.xlsx-dialog__choice input'));
    case 'button': {
      const name = step.key
        .split('.')
        .reduce<unknown>((at, key) => (at as Record<string, unknown>)[key], en.dialogs.table);
      if (typeof name !== 'string') throw new Error('no such button');
      return press(
        page,
        dialog.locator('.xlsx-dialog__body').getByRole('button', { name, exact: true })
      );
    }
    case 'apply':
      return press(page, dialog.locator(`.xlsx-dialog__footer ${SLOT}`));
    case 'close':
      return press(page, dialog.locator('.xlsx-dialog__footer button').first());
    case 'enter':
      await page.keyboard.press('Enter');
      await settle(page);
      return true;
    case 'scrollEnd':
      return dialog
        .locator('.xlsx-dialog__choices')
        .evaluate((el) => (el.scrollTop = el.scrollHeight) > 0 && el.scrollTop > 0);
    case 'view':
      return toView(page, fault);
  }
}

/** Installs the fault of a row in the page. It never changes the editor source. */
async function inject(page: Page, fault: Fault | null): Promise<void> {
  if (fault === null || fault === 'mode-kept') return;
  await page.evaluate(
    ([apply, wrong]) => {
      const { __routes } = window as unknown as { __routes: RoutesPage };
      window.addEventListener(
        'click',
        (e) => {
          if (!(e.target as Element | null)?.closest?.(apply as string)) return;
          e.stopImmediatePropagation();
          // The wrong consumer writes the workbook, so a revision alone proves no filter.
          const target = { ref: 'A1', row: 0, col: 0 } as const;
          if (wrong)
            __routes.setup({
              id: 'bold-a1',
              kind: 'toggle-bold',
              target,
              value: null,
              returnTo: target,
            });
        },
        true
      );
    },
    [`.xlsx-dialog__footer ${SLOT}`, fault === 'wrong-outcome'] as const
  );
}

/** What the page shows of the dialog and of the focus. */
const readPage = (page: Page) =>
  page.evaluate(() => {
    const dialog = document.querySelector('.xlsx-dialog');
    const table = dialog?.getAttribute('data-xlsx-dialog') === 'table' ? dialog : null;
    const active = document.activeElement;
    const question = table?.querySelector('.xlsx-dialog__question') ?? null;
    const all = table?.querySelector<HTMLInputElement>('fieldset > label input') ?? null;
    const list = table?.querySelector('.xlsx-dialog__choices') ?? null;
    const choices = [...(list?.querySelectorAll('label') ?? [])].slice(0, 6).map((label) => {
      const input = label.querySelector('input')!;
      const text = label.querySelector('.xlsx-dialog__choice-text')!.textContent;
      const locked = input.getAttribute('aria-disabled') === 'true' ? '!' : '';
      return `${text}${locked}${input.checked ? '+' : '-'}`;
    });
    return {
      dialog: (dialog?.getAttribute('data-xlsx-dialog') ?? null) as Observation['dialog'],
      view: question ? ('question' as const) : list ? ('list' as const) : null,
      choices: choices.join(' '),
      all: !all
        ? null
        : all.indeterminate
          ? ('mixed' as const)
          : all.checked
            ? ('checked' as const)
            : ('unchecked' as const),
      error: !!table?.querySelector('[role="alert"]')?.textContent,
      focus:
        active && active === question
          ? ('question' as const)
          : table && active?.tagName === 'SELECT'
            ? ('column' as const)
            : active && dialog?.contains(active)
              ? ('dialog' as const)
              : active?.closest('.xlsx-context-menu')
                ? ('menu' as const)
                : active?.closest('.xlsx-scroller')
                  ? ('grid' as const)
                  : ('other' as const),
      scroll: Math.round(list?.scrollTop ?? 0),
    };
  });

async function runCase(
  browser: Browser,
  url: string,
  k: BrowserCase,
  fault: Fault | null
): Promise<Observation> {
  const context = await browser.newContext({
    viewport: { width: 1920, height: 1000 },
    locale: 'en-US',
    timezoneId: 'UTC',
    deviceScaleFactor: 1,
    serviceWorkers: 'block',
  });
  let errors = 0;
  return withRelease(
    async () => {
      // Only the page server answers: no check may fetch from another host.
      const { origin } = new URL(url);
      await context.route(
        (u) => u.origin !== origin && u.protocol !== 'data:',
        (route) => route.abort('blockedbyclient')
      );
      const page = await context.newPage();
      page.setDefaultTimeout(STEP_MS);
      page.on('pageerror', () => (errors += 1));
      page.on('console', (m) => {
        if (m.type() === 'error') errors += 1;
      });
      await page.goto(url);
      await page.waitForFunction(() => '__routes' in window);
      await call(page, 'open', { bytes: [...book(k.book)], mode: 'edit' });
      if (!(await call(page, 'select', ...k.at)) || !(await call(page, 'focusGrid')))
        throw new Error('no selection');
      const before = await call(page, 'save');
      const start = await call(page, 'state');
      await call(page, 'resetWork');
      await inject(page, fault);
      let pressed = true;
      for (const step of k.steps) pressed = (await run(page, k, step, fault)) && pressed;
      const shown = await readPage(page);
      const { rejectionEvents } = await call(page, 'work');
      const { revision, editing } = await call(page, 'state');
      // A save commits an open edit first, and gives nothing for a refused one: discard it.
      if (editing) await page.keyboard.press('Escape');
      const after = await call(page, 'save');
      const saved = after && readTable(new Uint8Array(after.bytes));
      if (!before || !after || !saved || errors > 0) throw new Error('no result');
      return {
        pressed,
        ...shown,
        revisions: revision - start.revision,
        rejections: rejectionEvents,
        editing,
        same: Buffer.from(before.bytes).equals(Buffer.from(after.bytes)),
        ...saved,
      };
    },
    () => [() => context.close()]
  );
}

/** Runs the rows of one adapter in its own page server and browser, and releases both. */
export async function runAdapter(adapter: PageAdapter, rows = RUNS): Promise<RunRow[]> {
  const { url, server } = await startPageServer(adapter, PORTS[adapter]);
  let browserServer: Awaited<ReturnType<typeof chromium.launchServer>> | undefined;
  let browser: Browser | undefined;
  let pid: number | undefined;
  const watch = { stop: () => undefined as void, tripped: () => null as string | null };
  return withRelease(
    async () => {
      browserServer = await chromium
        .launchServer({ channel: 'chrome', headless: true })
        .catch(() => chromium.launchServer({ headless: true }));
      pid = browserServer.process().pid;
      if (pid !== undefined) Object.assign(watch, watchBrowser(pid, BROWSER_MS));
      browser = await chromium.connect(browserServer.wsEndpoint());
      const out: RunRow[] = [];
      for (const { case: k, fault } of rows) {
        let observation: Observation | null = null;
        if (!watch.tripped())
          observation = await runCase(browser, `${url}?chrome=full`, k, fault).catch(() => null);
        out.push({ name: k.name, fault, observation });
        const result = observation ? 'ran' : 'did not run';
        process.stderr.write(`${adapter} ${k.name} ${fault ?? ''} ${result}\n`);
      }
      return out;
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
  const adapter = PAGE_ADAPTERS.find((a) => a === process.argv[3]);
  if (process.argv.length !== 4 || process.argv[2] !== '--adapter' || !adapter) process.exit(2);
  runAdapter(adapter).then(
    (rows) => {
      process.stdout.write(`${JSON.stringify({ schema: RUN_SCHEMA, adapter, rows })}\n`, () =>
        process.exit(rows.some((r) => r.observation === null) ? 1 : 0)
      );
    },
    () => {
      process.stderr.write('table-dialog: the run did not start\n');
      process.exit(2);
    }
  );
}
