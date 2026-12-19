// The route checks of change `workbook-action-performance` (tasks 1.3 and 5.3): real toolbar
// and key routes of both adapters, in each editor state, with deliberate fault controls.
//
//   bun scripts/bench/action-routes/run.ts --json [--adapter react|vue] [--state <state>]
//                                                 [--no-controls]
//
// Each adapter gets its own page server (`server.ts`, ports 5330 and 5331) and its own headless
// browser. Each case gets a new browser context, so no state crosses cases. The suite reads no
// example app, no running server and no private input: each input is a generated workbook
// (`workbooks.ts`). Vite's cache goes to `local/triage/action-routes/vite/`.
//
// stdout, with `--json`: one `RouteRun`. stderr: progress and diagnostics. The exit status is 1
// when a required check fails, a control goes undetected, a page error occurs, or the
// arguments are not valid; 2 when the suite cannot start.

import { chromium, type Browser, type BrowserContext, type Page } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { killTree, watchBrowser } from '../../hang/watchdog.ts';
import {
  CONTROL_CASES,
  ROUTE_CASES,
  ROUTE_GAPS,
  ROUTE_STATES,
  detectedOutcome,
  expectedOutcome,
  type RouteCase,
} from './cases.ts';
import { rowFaults } from './consistency.ts';
import { ROUTE_CELLS } from './inputs.ts';
import { readAllCells, readCells, type CellFacts } from './inspect.ts';
import type { RoutesPage, StateView, WorkView } from './page/probe.ts';
import { caseLine, failureCode, RouteFailure, token } from './failure.ts';
import { settleAll, withRelease } from './release.ts';
import { startPageServer } from './server.ts';
import {
  ROUTE_SCHEMA,
  type RouteAdapter,
  type RouteCheckResult,
  type RouteRun,
  type RouteState,
} from './types.ts';
import {
  changedCells,
  outcomeOf,
  restoreFault,
  setupFault,
  type SheetCells,
  type SlotView,
} from './verdict.ts';
import { inputDigest, routeInput, routeWorkbook } from './workbooks.ts';

const ROOT = join(import.meta.dir, '../../..');
const ADAPTERS: readonly RouteAdapter[] = ['react', 'vue'];
/** The longest time of one step in a page. */
const STEP_MS = 30_000;
/** The longest time of one adapter's browser. */
const BROWSER_MS = 900_000;
/** The time after a dispatch before the outcome is read, when nothing signals the end. */
const SETTLE_MS = 300;

interface Options {
  readonly json: boolean;
  readonly adapters: readonly RouteAdapter[];
  readonly states: readonly RouteState[];
  readonly controls: boolean;
}

/** Parses the arguments. Rejects an unknown flag, a repeated flag and an unknown value. */
export function parseOptions(argv: readonly string[]): Options {
  let json = false;
  let controls = true;
  let adapters: RouteAdapter[] | null = null;
  let states: RouteState[] | null = null;
  const seen = new Set<string>();
  for (let i = 0; i < argv.length; i += 1) {
    const flag = argv[i]!;
    if (seen.has(flag)) throw new RouteFailure('repeated-flag', 'repeated flag');
    seen.add(flag);
    if (flag === '--json') json = true;
    else if (flag === '--no-controls') controls = false;
    else if (flag === '--adapter') {
      const v = argv[++i];
      if (!ADAPTERS.includes(v as RouteAdapter))
        throw new RouteFailure('bad-adapter', '--adapter takes react or vue');
      adapters = [v as RouteAdapter];
    } else if (flag === '--state') {
      const v = argv[++i];
      if (!ROUTE_STATES.includes(v as RouteState))
        throw new RouteFailure('bad-state', `--state takes one of ${ROUTE_STATES.join(', ')}`);
      states = [v as RouteState];
    } else throw new RouteFailure('unknown-argument', 'unknown argument');
  }
  return { json, controls, adapters: adapters ?? ADAPTERS, states: states ?? ROUTE_STATES };
}

const log = (line: string): void => void process.stderr.write(`${line}\n`);

function sourceRevision(): string {
  try {
    const head = execFileSync('git', ['rev-parse', '--short=12', 'HEAD'], { cwd: ROOT })
      .toString()
      .trim();
    const dirty = execFileSync('git', ['status', '--porcelain', '--untracked-files=no'], {
      cwd: ROOT,
    }).length;
    return dirty > 0 ? `${head}+dirty` : head;
  } catch {
    return 'unknown';
  }
}

/** Calls one page function of `window.__routes` with plain arguments. */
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

const isLoopback = (url: string): boolean => {
  try {
    const u = new URL(url);
    return u.hostname === '127.0.0.1' || u.protocol === 'data:';
  } catch {
    return false;
  }
};

/** Reads one cell of saved bytes, or fails the case. */
function cellsOf(bytes: readonly number[] | Uint8Array): SheetCells {
  const facts = readAllCells(
    bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes),
    ROUTE_CELLS
  );
  if (!facts.ok)
    throw new RouteFailure(
      'package-unreadable',
      `the saved package does not read: ${facts.reason}`
    );
  return facts.cells;
}

function cellOf(bytes: readonly number[] | Uint8Array, ref: string): CellFacts {
  const facts = readCells(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), [ref]);
  if (!facts.ok)
    throw new RouteFailure(
      'package-unreadable',
      `the saved package does not read: ${facts.reason}`
    );
  return facts.cells.get(ref)!;
}

async function slotView(page: Page, id: string): Promise<SlotView & { pressed: boolean | null }> {
  const all = page.locator(`.xlsx-editor [data-slot="${id}"]`);
  const count = await all.count();
  if (count !== 1) return { count, visible: false, enabled: false, pressed: null };
  const el = all.first();
  const pressed = await el.getAttribute('aria-pressed');
  return {
    count,
    visible: await el.isVisible(),
    enabled: (await el.getAttribute('aria-disabled')) !== 'true',
    pressed: pressed === null ? null : pressed === 'true',
  };
}

/** Waits two frames and a short time, so the snapshot and the slots show the dispatch. */
async function settle(page: Page): Promise<void> {
  await page.evaluate(
    () => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())))
  );
  await page.waitForTimeout(SETTLE_MS);
}

/** Runs one case in a new context. Page errors fail the case. */
async function runCase(
  browser: Browser,
  url: string,
  adapter: RouteAdapter,
  state: RouteState,
  c: RouteCase
): Promise<RouteCheckResult> {
  const context: BrowserContext = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    locale: 'en-US',
    timezoneId: 'UTC',
    deviceScaleFactor: 1,
    serviceWorkers: 'block',
  });
  const offline = state === 'disconnected';
  const errors: string[] = [];
  let requests = 0;
  let counting = false;
  let proving = false;
  // A failed close of the context fails the case, beside any error of the case itself.
  return withRelease(
    async () => {
      // Every request off the loopback page server is refused in every state: no check may fetch.
      await context.route('**/*', (route) =>
        isLoopback(route.request().url()) ? route.continue() : route.abort('blockedbyclient')
      );
      const page = await context.newPage();
      page.setDefaultTimeout(STEP_MS);
      page.on('pageerror', (e) => errors.push(`pageerror:${e.name}`));
      page.on('console', (m) => {
        // The offline proof's own failed request logs one error, and only that window skips it.
        if (m.type() === 'error' && !proving) errors.push('console-error');
      });
      page.on('request', () => {
        if (counting) requests += 1;
      });
      page.on('dialog', (d) => void d.dismiss());
      await page.goto(url);
      await page.waitForFunction(() => '__routes' in window, undefined, { timeout: STEP_MS });

      // The bytes, the setup, the open mode and the pressed chord all come from one place, and
      // the digest covers each of them.
      const input = routeInput(state, c);
      const bytes = routeWorkbook(input.variant);
      const { setup, target, openMode } = input;
      await call(page, 'open', { bytes: Array.from(bytes), mode: openMode });
      if (offline) {
        await context.setOffline(true);
        // Prove the state before relying on it: a request to the page server must fail now.
        proving = true;
        const reached = await page.evaluate(() =>
          fetch('/react.html', { cache: 'no-store' }).then(
            () => true,
            () => false
          )
        );
        // Let the console event of the failed request arrive inside the window.
        await page.waitForTimeout(100);
        proving = false;
        if (reached)
          throw new RouteFailure(
            'offline-not-proved',
            'the disconnected state still reaches the page server'
          );
      }

      let reference: CellFacts | null = null;
      if (setup) {
        // The setup must change exactly its target, as its object says, in one revision, and
        // return the selection. The redo setup's undo must then bring back every cell.
        const pre = await call(page, 'save');
        if (!pre) throw new RouteFailure('setup-no-bytes', 'no bytes before the setup edit');
        const preCells = cellsOf(pre.bytes);
        const done = await call(page, 'setup', setup);
        if (!done.ok) throw new RouteFailure('setup-refused', `setup refused: ${done.refusal}`);
        const post = await call(page, 'save');
        if (!post) throw new RouteFailure('setup-no-bytes', 'no bytes after the setup edit');
        const postCells = cellsOf(post.bytes);
        const fault = setupFault(
          setup,
          { cells: preCells, revision: pre.revision },
          { cells: postCells, revision: post.revision }
        );
        if (fault) throw new RouteFailure('setup-fault', `setup: ${fault}`);
        if ((await call(page, 'state')).active !== setup.returnTo.ref)
          throw new RouteFailure('setup-selection', 'the selection did not return');
        if (c.intent === 'undo') reference = preCells.get(target)!;
        else {
          reference = postCells.get(target)!;
          const back = await call(page, 'step', 'undo');
          if (!back.ok)
            throw new RouteFailure('setup-undo-refused', `setup undo refused: ${back.refusal}`);
          const undone = await call(page, 'save');
          if (!undone) throw new RouteFailure('setup-no-bytes', 'no bytes after the setup undo');
          const restored = restoreFault(preCells, cellsOf(undone.bytes));
          if (restored) throw new RouteFailure('setup-fault', `setup: ${restored}`);
        }
        if (state === 'read-only' && !(await call(page, 'setMode', 'view')))
          throw new RouteFailure('setup-view-refused', 'view mode refused');
      } else await call(page, 'select', 0, 0);
      if (c.fault) await call(page, 'inject', c.fault);

      const before = await call(page, 'save');
      if (!before) throw new RouteFailure('no-bytes', 'no bytes before the dispatch');
      const stateBefore: StateView = await call(page, 'state');
      const slotBefore = c.source === 'toolbar' ? await slotView(page, c.binding) : null;
      const deliveredBefore = (await call(page, 'delivered')).count;
      let gridFocused: boolean | null = null;
      if (c.source === 'key') gridFocused = await call(page, 'focusGrid');

      await call(page, 'resetWork');
      counting = true;
      const start = performance.now();
      if (c.source === 'toolbar') {
        // A real pointer press at the slot's center, only on a slot that a user could see. The
        // press also goes to a slot with `aria-disabled`, which stays pressable by design
        // (`packages/react/src/toolbar/parts.tsx`, `slotAttributes`): its handler must do nothing.
        if (slotBefore && slotBefore.count === 1 && slotBefore.visible) {
          const el = page.locator(`.xlsx-editor [data-slot="${c.binding}"]`);
          await el.scrollIntoViewIfNeeded();
          const box = await el.boundingBox();
          if (!box) throw new RouteFailure('slot-no-box', 'the slot has no box');
          await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
        }
      } else await page.keyboard.press(input.press!);
      if (c.intent === 'save')
        await page
          .waitForFunction(
            (n) => (window as unknown as { __routes: RoutesPage }).__routes.delivered().count > n,
            deliveredBefore,
            { timeout: 3_000 }
          )
          .catch(() => undefined);
      await settle(page);
      const settleMs = Math.round(performance.now() - start);
      counting = false;
      const work: WorkView = await call(page, 'work');
      const stateAfter: StateView = await call(page, 'state');
      const slotAfter = c.source === 'toolbar' ? await slotView(page, c.binding) : null;

      // The assertion's evidence: bytes saved now, or, for the stale control, the bytes from
      // before the dispatch.
      const now = c.control === 'stale-assertion' ? before : await call(page, 'save');
      if (!now) throw new RouteFailure('no-bytes', 'no bytes after the dispatch');
      const delivered = await call(page, 'delivered');
      const deliveredNew =
        delivered.count > deliveredBefore && delivered.bytes
          ? { cell: cellOf(delivered.bytes, target), revision: delivered.revision }
          : null;

      const beforeCells = cellsOf(before.bytes);
      const afterCells = cellsOf(now.bytes);
      const actual = outcomeOf({
        intent: c.intent,
        slot: slotBefore,
        revisionBefore: stateBefore.revision,
        revisionAfter: stateAfter.revision,
        refusal: stateAfter.refusal,
        editing: stateAfter.editing,
        requests,
        offline,
        before: beforeCells.get(target)!,
        after: afterCells.get(target)!,
        untouched: changedCells(beforeCells, afterCells).every((ref) => ref === target),
        afterRevision: now.revision,
        reference,
        delivered: deliveredNew,
      });
      if (errors.length > 0)
        throw new RouteFailure('page-errors', `page errors: ${[...new Set(errors)].join(',')}`);
      return {
        adapter,
        state,
        check: c.check,
        action: c.action,
        source: c.source,
        binding: c.binding,
        expected: expectedOutcome(state, c),
        actual,
        inputDigest: inputDigest(bytes, input.tokens),
        control: c.control,
        caller: {
          mode: stateBefore.mode,
          protectedSheet: stateBefore.protectedSheet,
          slotEnabled: slotBefore && slotBefore.count === 1 ? slotBefore.enabled : null,
          slotPressedBefore: slotBefore?.pressed ?? null,
          slotPressedAfter: slotAfter?.pressed ?? null,
          revisionBefore: stateBefore.revision,
          revisionAfter: stateAfter.revision,
          canUndoBefore: stateBefore.canUndo,
          canRedoBefore: stateBefore.canRedo,
          canUndoAfter: stateAfter.canUndo,
          canRedoAfter: stateAfter.canRedo,
          refusal: stateAfter.refusal,
          gridFocused,
        },
        work: { ...work, requests, settleMs },
      };
    },
    () => [() => context.close()]
  );
}

/**
 * Runs every case of one adapter in its own browser and page server. Every owner is released
 * in every path: the watch, the browser connection, the browser server, its process tree and
 * the page server. A failed release fails the adapter, after the later releases ran.
 */
async function runAdapter(
  adapter: RouteAdapter,
  options: Options,
  failures: string[]
): Promise<{ results: RouteCheckResult[]; browser: string }> {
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
      const results: RouteCheckResult[] = [];
      for (const state of options.states) {
        const cases = [
          ...ROUTE_CASES,
          ...(options.controls && state === 'editable' ? CONTROL_CASES : []),
        ];
        for (const c of cases) {
          try {
            const r = await runCase(browser, url, adapter, state, c);
            results.push(r);
            log(
              `${adapter} ${state} ${token(c.check)}: ${token(r.actual)}${r.actual === r.expected ? '' : ` (expected ${token(r.expected)})`}`
            );
          } catch (error) {
            // Only the adapter, the state, the case ID and a fixed code reach stderr.
            const why = watch.tripped();
            failures.push(`${adapter}/${state}/${token(c.check)}:error`);
            log(caseLine(adapter, state, c.check, why ? 'watchdog' : failureCode(error)));
            if (why) throw new RouteFailure('watchdog', 'the watchdog stopped the browser');
          }
        }
      }
      return { results, browser: browser.version() };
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

export async function main(argv: readonly string[]): Promise<number> {
  let options: Options;
  try {
    options = parseOptions(argv);
  } catch (error) {
    log(`action-routes: ${failureCode(error)}`);
    return 1;
  }
  const failures: string[] = [];
  // Every adapter settles before the run ends or fails, so no adapter still runs, or still
  // holds a browser or a port, after a rejection of another one.
  const runs = await settleAll(options.adapters.map((a) => runAdapter(a, options, failures)));
  const results = runs.flatMap((r) => r.results);
  const byCheck = new Map([...ROUTE_CASES, ...CONTROL_CASES].map((c) => [c.check, c]));
  const undetected: string[] = [];
  for (const r of results) {
    const c = byCheck.get(r.check)!;
    if (r.control) {
      // A control detects its fault only with the exact code of that fault.
      if (r.actual !== detectedOutcome(c)) undetected.push(`${r.adapter}/${token(r.check)}`);
    } else if (r.actual !== r.expected) failures.push(`${r.adapter}/${r.state}/${token(r.check)}`);
    // The caller state and the listener work must agree with the case and the outcome.
    const faults = rowFaults(r.state, c, r.actual, r.caller, r.work);
    if (faults.length > 0) {
      failures.push(`${r.adapter}/${r.state}/${token(r.check)}:inconsistent`);
      log(`${r.adapter} ${r.state} ${token(r.check)}: inconsistent ${faults.map(token).join(',')}`);
    }
  }
  const run: RouteRun = {
    schema: ROUTE_SCHEMA,
    revision: sourceRevision(),
    browser: runs[0]?.browser ?? 'unknown',
    results,
    failures: [...failures].sort(),
    undetectedControls: undetected,
    gaps: ROUTE_GAPS,
  };
  if (options.json) process.stdout.write(`${JSON.stringify(run, null, 2)}\n`);
  log(
    `action-routes: ${results.length} results, ${run.failures.length} failures, ${undetected.length} undetected controls`
  );
  return run.failures.length > 0 || undetected.length > 0 ? 1 : 0;
}

if (import.meta.main) {
  main(process.argv.slice(2)).then(
    (code) => process.exit(code),
    (error: unknown) => {
      log(`action-routes: ${failureCode(error)}`);
      process.exit(2);
    }
  );
}
