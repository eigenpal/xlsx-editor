// The browser run of the notice close button checks, in its own process (`index.ts` starts it):
//
//   bun scripts/bench/action-owners/notice-close/run.ts --adapter react|vue [--port N]
//
// It follows `../grid-double-click/run.ts`: the page server of one adapter, on its shared loopback
// port or on `--port`, one headless browser, and a new browser context for each case. The page
// holds the real `XlsxEditor` component. The probe `window.__routes` opens the generated workbook,
// reads state, counts listener work, saves, and switches the mode. Every press and key is real
// browser input, and it also makes the notices: a refused row insert, and an amount typed below
// the filter.
//
// stdout: one JSON line, `{ schema, adapter, rows }`. stderr: one fixed line for each case. The exit
// status is 0 when every case ran, 1 when one failed to run, 2 when the run cannot start.

import { chromium, type Browser, type Page } from '@playwright/test';
import { killTree, watchBrowser } from '../../../hang/watchdog.ts';
import { withRelease } from '../../action-routes/release.ts';
import { startPageServer } from '../../action-routes/server.ts';
import type { RoutesPage } from '../../action-routes/page/probe.ts';
import { readStyles } from '../format-dialog/read.ts';
import {
  ALL_CASES,
  ADAPTERS,
  NOTICES,
  flowOf,
  inputDigest,
  noticeWorkbook,
  noticeText,
  toView,
  type Fault,
  type Holder,
  type NoticeAdapter,
  type NoticeName,
  type Observation,
  type PageCase,
} from './cases.ts';

const STEP_MS = 30_000;
const BROWSER_MS = 600_000;
const BUTTON = '.xlsx-notice-close';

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

/** Waits for the paint that the last input asked for: the grid paints in the next frame. */
const paint = (page: Page) =>
  page.evaluate(
    () => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())))
  );

/**
 * The visible notices with a close button. A notice counts only when its full text and the name
 * of its button are exactly those of `NOTICES` in the mode of the page, and a pointer at the middle of
 * the button hits it.
 */
async function noticesOf(page: Page, viewing: boolean): Promise<string> {
  const found = await page.evaluate((button) => {
    const all = [...document.querySelectorAll<HTMLElement>(button)];
    return all.map((el) => {
      const box = el.getBoundingClientRect();
      const hit = document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2);
      return {
        text: el.closest('.xlsx-notice')?.querySelector('.xlsx-notice-full')?.textContent,
        label: el.getAttribute('aria-label'),
        visible: box.width > 0 && box.height > 0 && !!hit && el.contains(hit),
      };
    });
  }, BUTTON);
  return found
    .map(({ text, label, visible }) => {
      const known = (Object.keys(NOTICES) as NoticeName[]).find(
        (name) => noticeText(name, viewing) === text && NOTICES[name].label === label
      );
      return visible && known ? known : 'other';
    })
    .join(',');
}

const holderOf = (page: Page): Promise<Holder> =>
  page.evaluate(() => {
    const at = document.activeElement;
    if (at?.matches('.xlsx-cell-editor')) return 'editor';
    if (at?.matches('.xlsx-scroller')) return 'grid';
    if (at?.matches('.xlsx-cell-content')) return 'field';
    if (at?.matches('.xlsx-status-more')) return 'more';
    return at?.matches('.xlsx-notice-close') ? 'close' : 'other';
  });

const selectionOf = (page: Page) =>
  page.getByRole('textbox', { name: 'Cell reference' }).inputValue();

/** Presses the middle of a painted cell, or of the heading of its row. */
async function pressCell(page: Page, row: number, col: number | 'heading'): Promise<void> {
  const point = await page.evaluate(
    ([r, c]) => {
      const down = document.querySelector(`.xlsx-head[data-row="${r}"]`)?.getBoundingClientRect();
      const across =
        c === 'heading'
          ? down
          : document.querySelector(`.xlsx-head[data-col="${c}"]`)?.getBoundingClientRect();
      return down && across
        ? { x: across.x + across.width / 2, y: down.y + down.height / 2 }
        : null;
    },
    [row, col] as const
  );
  if (!point) throw new CaseFailure('no-target');
  await page.mouse.click(point.x, point.y);
  await paint(page);
}

async function press(page: Page, keys: readonly string[]): Promise<void> {
  for (const key of keys) await page.keyboard.press(key);
  await paint(page);
}

/** What `watchPage` keeps: the pointer events that the browser sent to a close button. */
interface Watched {
  readonly downs: Event[];
  readonly clicks: Event[];
}

/** Records the events of the close buttons before any other listener can stop them. */
const watchPage = (page: Page) =>
  page.evaluate((button) => {
    const seen: Watched = { downs: [], clicks: [] };
    (window as unknown as { __close: Watched }).__close = seen;
    const on = (type: string, list: Event[]) =>
      window.addEventListener(
        type,
        (e) => void ((e.target as Element | null)?.closest?.(button) && list.push(e)),
        true
      );
    on('mousedown', seen.downs);
    on('click', seen.clicks);
  }, BUTTON);

const watched = (page: Page) =>
  page.evaluate(() => {
    const { downs, clicks } = (window as unknown as { __close: Watched }).__close;
    return {
      mousedowns: downs.length,
      clicks: clicks.length,
      prevented: downs.length > 0 ? downs.every((e) => e.defaultPrevented) : null,
    };
  });

/** Installs the fault of a control row in the page. It never changes the editor source. */
const inject = (page: Page, fault: Fault) =>
  page.evaluate(
    ([name, button]) => {
      if (name === 'mode-kept') return;
      const { step } = (window as unknown as { __routes: RoutesPage }).__routes;
      let passes = false;
      window.addEventListener(
        name === 'no-press' ? 'mousedown' : 'click',
        (e) => {
          const at = (e.target as Element | null)?.closest?.(button);
          if (!at || passes) return;
          // In the `no-press` control, Enter still sends a click: only the press is broken.
          e.stopImmediatePropagation();
          if (name === 'undo') step('undo');
          if (name !== 'other-notice') return;
          passes = true;
          [...document.querySelectorAll<HTMLElement>(button)].find((el) => el !== at)?.click();
          passes = false;
        },
        true
      );
    },
    [fault, BUTTON] as const
  );

/** The content of each cell of the first sheet, from a reader that is not the engine's. */
function contents(bytes: Uint8Array): ReadonlyMap<string, string> {
  const read = readStyles(bytes);
  if (!read.ok) throw new CaseFailure('package-unreadable');
  return new Map([...read.facts.cells].map(([ref, { content }]) => [ref, content]));
}

/** The cells that differ, as `ref=number`, or `ref=` for no content and `ref=?` for any other. */
export function cellChanges(before: Uint8Array, after: Uint8Array): string {
  const [a, b] = [contents(before), contents(after)];
  const textOf = (content: string | undefined) => {
    const [type, kind, text] = JSON.parse(content ?? '["n","other",""]') as [
      string,
      string,
      string,
    ];
    return type === 'n' && (kind === 'value' || text === '') ? text : '?';
  };
  return [...new Set([...a.keys(), ...b.keys()])]
    .filter((ref) => a.get(ref) !== b.get(ref))
    .sort()
    .map((ref) => `${ref}=${textOf(b.get(ref))}`)
    .join(' ');
}

async function save(page: Page): Promise<Uint8Array> {
  const saved = await call(page, 'save');
  if (!saved) throw new CaseFailure('no-bytes');
  return new Uint8Array(saved.bytes);
}

/** Makes the notices of the flow with real input, and puts the keyboard where the flow starts. */
async function setUp(page: Page, k: PageCase): Promise<Uint8Array> {
  const flow = flowOf(k);
  if (flow.shown.includes('steps')) {
    await pressCell(page, 3, 'heading');
    await press(page, ['Control+Shift+Equal']);
    if ((await call(page, 'state')).refusal !== 'filter-record-chain')
      throw new CaseFailure('no-refusal');
  }
  await pressCell(page, 5, 2);
  await press(page, ['5', '0', '0', 'Enter']);
  await pressCell(page, ...flow.cell);
  const before = await save(page);
  if (cellChanges(noticeWorkbook(), before) !== 'C6=500') throw new CaseFailure('baseline-differs');
  if (toView(k) && !(await call(page, 'setMode', 'view'))) throw new CaseFailure('view-refused');
  await paint(page);
  if (flow.from === 'editor') await press(page, ['4']);
  if (flow.from === 'field') await page.locator('.xlsx-cell-content').click();
  if (flow.gesture === 'enter') await press(page, ['Escape', 'Tab']);
  const holder = await holderOf(page);
  if (holder !== (flow.gesture === 'enter' ? 'close' : flow.from))
    throw new CaseFailure('no-keyboard');
  return before;
}

/** Sends the gesture, and gives the keyboard while the mouse button is down. */
async function gesture(page: Page, k: PageCase): Promise<Holder | null> {
  const flow = flowOf(k);
  if (flow.gesture === 'enter') {
    await press(page, ['Enter']);
    return null;
  }
  const box = await page.getByRole('button', { name: NOTICES[flow.target].label }).boundingBox();
  if (!box) throw new CaseFailure('no-button');
  const y = box.y + box.height / 2;
  await page.mouse.move(box.x + box.width / 2, y);
  await page.mouse.down();
  await paint(page);
  const held = await holderOf(page);
  // The button is at the end of its notice: this far before it is the text.
  if (flow.gesture === 'hold') await page.mouse.move(box.x - box.width, y);
  await page.mouse.up();
  await paint(page);
  return held;
}

async function runCase(browser: Browser, url: string, k: PageCase): Promise<Observation> {
  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    locale: 'en-US',
    timezoneId: 'UTC',
    deviceScaleFactor: 1,
    serviceWorkers: 'block',
  });
  let failed = false;
  return withRelease(
    async () => {
      // Every request off the origin of the page server is refused: no check may fetch.
      const origin = new URL(url).origin;
      await context.route('**/*', (route) =>
        new URL(route.request().url()).origin === origin
          ? route.continue()
          : route.abort('blockedbyclient')
      );
      const page = await context.newPage();
      page.setDefaultTimeout(STEP_MS);
      page.on('pageerror', () => void (failed = true));
      page.on('console', (m) => {
        if (m.type() === 'error') failed = true;
      });
      await page.goto(url);
      await page.waitForFunction(() => '__routes' in window, undefined, { timeout: STEP_MS });
      await call(page, 'open', { bytes: Array.from(noticeWorkbook()), mode: 'edit' });
      await page.locator('.xlsx-head[data-row="6"]').waitFor();

      const before = await setUp(page, k);
      const shown = await noticesOf(page, toView(k));
      if (shown !== flowOf(k).shown.join()) throw new CaseFailure('no-notice');
      const start = await call(page, 'state');
      await watchPage(page);
      if (k.control) await inject(page, k.control);
      await call(page, 'resetWork');

      const held = await gesture(page, k);
      const events = await watched(page);
      const work = await call(page, 'work');
      const middle = await call(page, 'state');
      const gestureFocus = await holderOf(page);
      const gestureLeft = await noticesOf(page, toView(k));
      const gestureSelection = await selectionOf(page);

      await press(page, flowOf(k).keys[k.state]!);
      const total = await call(page, 'work');
      const end = await call(page, 'state');
      const focus = await holderOf(page);
      const left = await noticesOf(page, toView(k));
      const selection = await selectionOf(page);
      // Last: a save commits an open cell edit.
      const after = await save(page);
      if (failed) throw new CaseFailure('page-errors');
      return {
        shown,
        ...events,
        held,
        gestureFocus,
        gestureLeft,
        gestureSelection,
        gestureNotifications: work.subscribeCalls,
        gestureChanges: work.changeEvents,
        gestureSelections: work.selectionEvents,
        gestureRejections: work.rejectionEvents,
        gestureRevision: middle.revision - start.revision,
        focus,
        left,
        selection,
        changes: total.changeEvents,
        rejections: total.rejectionEvents,
        revision: end.revision - start.revision,
        cells: cellChanges(before, after),
        bytesSame: Buffer.from(before).equals(after),
      };
    },
    () => [() => context.close()]
  );
}

/** Runs every case of one adapter in its own page server and browser, and releases both. */
export async function runAdapter(adapter: NoticeAdapter, port?: number): Promise<RunRow[]> {
  const { url, server } = await startPageServer(adapter, port);
  let pid: number | undefined;
  let browserServer: Awaited<ReturnType<typeof chromium.launchServer>> | undefined;
  let browser: Browser | undefined;
  let watch: ReturnType<typeof watchBrowser> | undefined;
  return withRelease(
    async () => {
      browserServer = await chromium.launchServer({ headless: true });
      pid = browserServer.process().pid;
      if (pid !== undefined) watch = watchBrowser(pid, BROWSER_MS);
      browser = await chromium.connect(browserServer.wsEndpoint());
      const rows: RunRow[] = [];
      for (const k of ALL_CASES) {
        const row = { check: k.check, state: k.state, inputDigest: inputDigest(adapter, k) };
        try {
          rows.push({ ...row, observation: await runCase(browser, url, k), error: null });
          process.stderr.write(`${adapter} ${k.check}: observed\n`);
        } catch (error) {
          const code = error instanceof CaseFailure ? error.code : 'case-error';
          rows.push({ ...row, observation: null, error: code });
          process.stderr.write(`${adapter} ${k.check}: error ${code}\n`);
          if (watch?.tripped()) break;
        }
      }
      return rows;
    },
    () => [
      () => watch?.stop(),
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

/** The adapter and the port of a command line, or null for any other form. */
export function argumentsOf(
  argv: readonly string[]
): { adapter: NoticeAdapter; port?: number } | null {
  const adapter = ADAPTERS.find((name) => name === argv[1]);
  if (argv[0] !== '--adapter' || !adapter) return null;
  if (argv.length === 2) return { adapter };
  const port = /^\d{4,5}$/.test(argv[3] ?? '') ? Number(argv[3]) : 0;
  if (argv.length !== 4 || argv[2] !== '--port' || port < 1024 || port > 65535) return null;
  return { adapter, port };
}

if (import.meta.main) {
  const parsed = argumentsOf(process.argv.slice(2));
  if (!parsed) {
    process.stderr.write('notice-close: bad arguments\n');
    process.exit(2);
  }
  runAdapter(parsed.adapter, parsed.port).then(
    (rows) => {
      process.stdout.write(`${JSON.stringify({ schema: 1, adapter: parsed.adapter, rows })}\n`);
      process.exit(rows.some((r) => r.error !== null) ? 1 : 0);
    },
    () => {
      process.stderr.write('notice-close: the run did not start\n');
      process.exit(2);
    }
  );
}
