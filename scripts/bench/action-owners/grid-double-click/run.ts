// The browser run of the grid double-click checks, in its own process (`index.ts` starts it):
//
//   bun scripts/bench/action-owners/grid-double-click/run.ts --adapter react|vue [--port N]
//
// It starts the page server of one adapter (`scripts/bench/action-routes/server.ts`), on its
// shared loopback port or on `--port`, and one headless browser, and runs every case of
// `cases.ts` in a new browser context. The page holds the real `XlsxEditor` component, and the
// probe `window.__routes` only opens the generated workbook, reads state, counts listener work,
// saves, and switches the mode. Every press and key is real browser input. Each press waits for
// the frames of its paint, never for a fixed time.
//
// stdout: one JSON line, `{ schema, adapter, rows }`. Each row holds the check, the state, the
// input digest and the observation, or a fixed error code. stderr: one fixed line for each case.
// The exit status is 0 when every case ran, 1 when one failed to run, 2 when the run cannot start.

import { chromium, type Browser, type Page } from '@playwright/test';
import { killTree, watchBrowser } from '../../../hang/watchdog.ts';
import { withRelease } from '../../action-routes/release.ts';
import { startPageServer } from '../../action-routes/server.ts';
import type { RoutesPage } from '../../action-routes/page/probe.ts';
import { readStyles } from '../format-dialog/read.ts';
import {
  ADAPTERS,
  ALL_CASES,
  GESTURES,
  REFS,
  cellsText,
  clickWorkbook,
  inputDigest,
  toView,
  type ClickAdapter,
  type ClickCase,
  type Fault,
  type Observation,
  type Target,
} from './cases.ts';

/** The version of the output shape. */
export const RUN_SCHEMA = 1;
const STEP_MS = 30_000;
const BROWSER_MS = 600_000;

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

/** What `watchPage` counts in the page. */
interface Watched {
  doubleClicks: number;
  canvasRemoved: boolean;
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

/** Counts the `dblclick` events of the browser, and watches the canvas of the grid. */
const watchPage = (page: Page) =>
  page.evaluate(() => {
    const seen: Watched = { doubleClicks: 0, canvasRemoved: false };
    (window as unknown as { __click: Watched }).__click = seen;
    window.addEventListener('dblclick', () => void (seen.doubleClicks += 1), true);
    new MutationObserver((records) => {
      if (records.some((r) => [...r.removedNodes].some((n) => n.nodeName === 'CANVAS')))
        seen.canvasRemoved = true;
    }).observe(document.querySelector('.xlsx-grid')!, { childList: true });
  });

/** The one event that the fault of a control row stops before the editor hears it. */
const STOPS: Partial<Record<Fault, readonly [type: string, on: string, from: number]>> = {
  'absent-consumer': ['dblclick', '*', 0],
  'drag-opens': ['dblclick', '*', 0],
  'moved-unanswered': ['dblclick', '*', 0],
  'tap-unanswered': ['pointerdown', '.xlsx-cell-editor', 0],
  'covered-unanswered': ['dblclick', '.xlsx-status-strip', 0],
  'covered-third-unanswered': ['click', '.xlsx-status-strip', 3],
  'focus-lost': ['mousedown', '.xlsx-status-strip', 0],
  'series-kept': ['pointerdown', '.xlsx-status-strip', 0],
  'moved-third-unanswered': ['click', '.xlsx-stage', 3],
  'capture-ignored': ['lostpointercapture', '.xlsx-stage', 0],
};

/** Installs the fault of a control row in the page. It never changes the editor source. */
const inject = (page: Page, fault: Fault) =>
  page.evaluate(
    ([name, stop]) => {
      if (name === 'canvas-removed') {
        const grid = document.querySelector('.xlsx-grid')!;
        const observer = new MutationObserver(() => {
          // Each paint writes new accessible rows: take the canvas out and put it back then.
          grid.prepend(grid.querySelector('canvas')!);
          observer.takeRecords();
        });
        observer.observe(grid, { childList: true });
      }
      if (!stop) return;
      const [type, on, from] = stop;
      window.addEventListener(
        type,
        (e) => {
          if ((e as UIEvent).detail < from || !(e.target as Element).closest?.(on)) return;
          e.stopImmediatePropagation();
          if (name === 'drag-opens')
            document
              .querySelector('.xlsx-scroller')!
              .dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
        },
        true
      );
    },
    [fault, STOPS[fault] ?? null] as const
  );

/** The page point of a target, from the painted headings of its cell. */
async function pointOf(page: Page, t: Target): Promise<{ x: number; y: number }> {
  const point = await page.evaluate(({ row, col, at }) => {
    const across = document.querySelector(`.xlsx-head[data-col="${col}"]`);
    const down = document.querySelector(`.xlsx-head[data-row="${row}"]`);
    if (!across || !down) return null;
    const [a, d] = [across.getBoundingClientRect(), down.getBoundingClientRect()];
    const beside = at === 'after-border' ? 1 : at === 'before-border' ? -1 : null;
    const x = beside === null ? a.x + a.width / 2 : a.right + beside;
    return { x, y: at === 'above-border' ? d.bottom - 3 : d.y + d.height / 2 };
  }, t);
  if (!point) throw new CaseFailure('no-target');
  return point;
}

/** The page takes the height of one row above the grid, as a message bar of the host does. */
const moveGrid = (page: Page) =>
  page.evaluate(() => {
    const { height } = document.querySelector('.xlsx-head[data-row="1"]')!.getBoundingClientRect();
    const block = document.createElement('div');
    block.style.height = `${height}px`;
    document.body.prepend(block);
  });

/** A message comes in the status strip, and covers the point of a press. */
async function coverGrid(page: Page, at: { x: number; y: number }): Promise<void> {
  const covered = await page.evaluate(({ x, y }) => {
    const strip = document.querySelector('.xlsx-status-strip')!;
    const message = document.createElement('div');
    message.className = 'xlsx-notice';
    message.textContent = 'Message';
    // Directly after the grid, the strip keeps its height, and a message covers no cell. In a layout
    // of a host with the strip above the grid, a message grows down to the point.
    document.querySelector('.xlsx-canvas')!.before(strip);
    message.style.height = `${y - strip.getBoundingClientRect().bottom + 40}px`;
    strip.append(message);
    return strip.contains(document.elementFromPoint(x, y));
  }, at);
  if (!covered) throw new CaseFailure('not-covered');
}

/** The page takes the capture of the mouse pointer from the grid, as a dialog of it does. */
async function releaseCapture(page: Page): Promise<void> {
  const held = await page.evaluate(() => {
    const stage = document.querySelector('.xlsx-stage')!;
    // The mouse has this pointer ID.
    const captured = stage.hasPointerCapture(1);
    if (captured) stage.releasePointerCapture(1);
    return captured;
  });
  if (!held) throw new CaseFailure('no-capture');
}

/** The draft of a case in B3, from a click and typed characters. */
async function typeDraft(page: Page, text: string): Promise<void> {
  const { x, y } = await pointOf(page, { row: 2, col: 1, at: 'middle' });
  await page.mouse.click(x, y);
  await page.keyboard.type(text);
  await paint(page);
}

/** The presses of a case, each held until the grid painted it. */
async function gesture(page: Page, k: ClickCase): Promise<void> {
  const { presses, shift, moves, covers, apart, touch, draft, releases } = GESTURES[k.flow];
  if (draft !== undefined) await typeDraft(page, draft);
  if (shift) await page.keyboard.down('Shift');
  let at = { x: 0, y: 0 };
  for (const [i, path] of presses.entries()) {
    const clickCount = apart ? 1 : i + 1;
    for (const [step, target] of path.entries()) {
      // After the grid moved, or a message covers it, the later presses are where the pointer is.
      if (!(moves || covers || touch) || i === 0) {
        at = await pointOf(page, target);
        if (!touch) await page.mouse.move(at.x, at.y, { steps: step === 0 ? 1 : 4 });
      }
      if (touch) await page.touchscreen.tap(at.x, at.y);
      else if (step === 0) await page.mouse.down({ clickCount });
      await paint(page);
      if (releases && step === 0) await releaseCapture(page);
    }
    if (!touch) await page.mouse.up({ clickCount });
    if (i === 0 && (moves || covers)) {
      if (moves) await moveGrid(page);
      else await coverGrid(page, at);
      await paint(page);
    }
  }
  if (shift) await page.keyboard.up('Shift');
  await paint(page);
}

/** The saved cells of `bytes` as `cellsText` gives them, read without the engine's reader. */
export function savedCells(bytes: Uint8Array): string {
  const read = readStyles(bytes);
  if (!read.ok) throw new CaseFailure('package-unreadable');
  const { cells } = read.facts;
  if ([...cells.keys()].some((ref) => !REFS.includes(ref))) throw new CaseFailure('other-cell');
  const texts = REFS.map((ref) => {
    const [type, kind, text] = JSON.parse(cells.get(ref)?.content ?? '["n","other",""]') as [
      string,
      string,
      string,
    ];
    // A cleared cell is absent or has no child. Any other form is no number of this workbook.
    if (type !== 'n' || (kind !== 'value' && text !== '')) throw new CaseFailure('cell-content');
    return [ref, text];
  });
  return cellsText(Object.fromEntries(texts));
}

async function save(page: Page): Promise<Uint8Array> {
  const saved = await call(page, 'save');
  if (!saved) throw new CaseFailure('no-bytes');
  return new Uint8Array(saved.bytes);
}

async function runCase(browser: Browser, url: string, k: ClickCase): Promise<Observation> {
  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    locale: 'en-US',
    timezoneId: 'UTC',
    deviceScaleFactor: 1,
    serviceWorkers: 'block',
    hasTouch: GESTURES[k.flow].touch === true,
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
      await call(page, 'open', { bytes: Array.from(clickWorkbook()), mode: 'edit' });
      if (!(await call(page, 'select', 0, 0))) throw new CaseFailure('select-refused');
      if (toView(k) && !(await call(page, 'setMode', 'view')))
        throw new CaseFailure('view-refused');
      const before = await save(page);
      if (savedCells(before) !== cellsText()) throw new CaseFailure('baseline-differs');
      await page.locator('.xlsx-head[data-row="3"]').waitFor();
      await paint(page);
      const start = await call(page, 'state');
      await watchPage(page);
      if (k.control) await inject(page, k.control);
      await call(page, 'resetWork');

      await gesture(page, k);
      const opened = await page.evaluate(() => {
        const input = document.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor');
        return input && !input.hidden ? input.value : null;
      });
      const selection = await page.getByRole('textbox', { name: 'Cell reference' }).inputValue();
      const { refusal } = await call(page, 'state');
      for (const key of GESTURES[k.flow].keys) await page.keyboard.press(key);
      await paint(page);

      const work = await call(page, 'work');
      const end = await call(page, 'state');
      const seen = await page.evaluate(() => (window as unknown as { __click: Watched }).__click);
      const after = await save(page);
      if (failed) throw new CaseFailure('page-errors');
      return {
        doubleClicks: seen.doubleClicks,
        canvasRemoved: seen.canvasRemoved,
        opened,
        selection,
        refusal,
        revisionDelta: end.revision - start.revision,
        changeEvents: work.changeEvents,
        rejectionEvents: work.rejectionEvents,
        cells: savedCells(after),
        bytesSame: Buffer.from(before).equals(after),
      };
    },
    () => [() => context.close()]
  );
}

/** Runs every case of one adapter in its own page server and browser, and releases both. */
export async function runAdapter(adapter: ClickAdapter, port?: number): Promise<RunRow[]> {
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
): { adapter: ClickAdapter; port?: number } | null {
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
    process.stderr.write('grid-double-click: bad arguments\n');
    process.exit(2);
  }
  runAdapter(parsed.adapter, parsed.port).then(
    (rows) => {
      const { adapter } = parsed;
      process.stdout.write(`${JSON.stringify({ schema: RUN_SCHEMA, adapter, rows })}\n`);
      process.exit(rows.some((r) => r.error !== null) ? 1 : 0);
    },
    () => {
      process.stderr.write('grid-double-click: the run did not start\n');
      process.exit(2);
    }
  );
}
