// The browser side of the cache calibration runner: a Vite server for the calibration page, one
// isolated headless browser for each session, and a memory reading after garbage collection.
//
// It reuses the bench modules of `scripts/bench/`: the page probe (`memory-probe.ts`), the heap
// summary for a separate diagnostic run (`heap-summary.ts`), and the watchdog with its 3 GiB cap
// (`scripts/hang/watchdog.ts`). `readingAfterGc` and the session lifecycle follow
// `scripts/bench/browser-bench.ts` (`readingAfterGc`, `inBrowser`), which exports neither.
// Differences, each for a reason:
// - A reading keeps the used heap and the array buffer storage apart, as the diagnostic contract
//   asks (`openspec/changes/workbook-action-performance/diagnostics.md`, "Calibrate browser
//   memory"). The two do not overlap, so their sum is also given.
// - Each session starts its own browser process with one new context and one page, so no two
//   sessions share a renderer heap.
// - The page is the calibration page, not the demo, and it loads only packaged open faces.

import {
  chromium,
  type Browser,
  type BrowserServer,
  type CDPSession,
  type Page,
} from '@playwright/test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { createServer, type Plugin, type ViteDevServer } from 'vite';
import { killTree, watchBrowser, type Watch } from '../../hang/watchdog.ts';
import { heapSummary, summaryDiff, type Summary } from '../heap-summary.ts';
import { installProbe, type Resources } from '../memory-probe.ts';
import type { CalibrationPage } from './page/harness.ts';

const ROOT = join(import.meta.dir, '../../..');
const PAGE = join(import.meta.dir, 'page');

// The failure codes, the stopped-run error and the cleanup error live in the pure module, so the
// report validator reads them without a browser. They stay exported here for the runner.
export {
  CalibrationError,
  CleanupError,
  FAILURE_CODES,
  failureCode,
  type FailureCode,
} from './calibration.ts';
import { CalibrationError, withCleanup } from './calibration.ts';

/** The longest time of one step of a session. */
export const STEP_MS = 120_000;

/** The longest time of one session: its browser stops after it. */
export const SESSION_MS = 600_000;

/** The only files that the font route serves: packaged open faces. */
const FONT_FILES = ['LiberationSans-Regular.ttf', 'LiberationMono-Regular.ttf'] as const;
const FONT_ROUTE = '/__calibration-fonts/';

/** The folder of the packaged open faces, resolved from the core package. */
export function fontFolder(): string {
  const manifest = Bun.resolveSync(
    '@docx-editor.dev/fonts/package.json',
    join(ROOT, 'packages/core')
  );
  return join(dirname(manifest), 'assets');
}

/** The bytes of one packaged face, by its file name. */
export function fontBytes(file: (typeof FONT_FILES)[number]): Uint8Array {
  return new Uint8Array(readFileSync(join(fontFolder(), file)));
}

/** Serves the allowlisted face files and nothing else under `FONT_ROUTE`. */
function fontRoute(): Plugin {
  const files = new Map<string, Uint8Array>(FONT_FILES.map((f) => [f, fontBytes(f)]));
  return {
    name: 'calibration-fonts',
    configureServer(server) {
      server.middlewares.use((req, res, next) => {
        if (!req.url?.startsWith(FONT_ROUTE)) return next();
        const bytes = files.get(req.url.slice(FONT_ROUTE.length));
        if (!bytes) {
          res.statusCode = 404;
          res.end();
          return;
        }
        res.setHeader('content-type', 'font/ttf');
        res.end(Buffer.from(bytes));
      });
    },
  };
}

/** The Vite server of the calibration page, on a loopback port. */
export async function startPageServer(): Promise<{ base: string; server: ViteDevServer }> {
  const server = await createServer({
    configFile: false,
    root: PAGE,
    plugins: [fontRoute()],
    // The HarfBuzz runtime finds its binary with `new URL(file, import.meta.url)`, which
    // dependency pre-bundling would break (`examples/vite/vite.config.ts`).
    optimizeDeps: { exclude: ['harfbuzzjs'], noDiscovery: true },
    // No hot update and no file watching: a change to a source file during a run must never
    // reload the page, which would drop the owners that a session holds. With no watcher, the
    // server has no change to announce. The socket stays, as the page client logs an error
    // without it. `inSession` still stops a session whose page reloads (`page-reloaded`).
    server: {
      host: '127.0.0.1',
      port: 5310,
      strictPort: false,
      fs: { allow: [ROOT] },
      hmr: false,
      watch: null,
    },
    logLevel: 'error',
    clearScreen: false,
  });
  return listenForCalibration(server);
}

interface PageServer {
  listen(): Promise<unknown>;
  close(): Promise<void>;
  readonly resolvedUrls: { readonly local: readonly string[] } | null;
}

/** Transfer the running server to the caller only after it has a local address. */
export async function listenForCalibration<T extends PageServer>(
  server: T
): Promise<{ base: string; server: T }> {
  // From here on the server exists: a failed start closes it, and a failed close keeps the start
  // failure as its prior failure (`withCleanup`).
  try {
    await server.listen();
    const base = server.resolvedUrls?.local[0];
    if (!base) throw new CalibrationError('page-unavailable');
    return { base, server };
  } catch (error) {
    const failure =
      error instanceof CalibrationError ? error : new CalibrationError('page-unavailable');
    return withCleanup<never>(() => Promise.reject(failure), [() => server.close()]);
  }
}

/**
 * A memory reading after garbage collection. The used heap and the array buffer storage stay
 * apart; `totalBytes` is their sum. The DOM counters come from the browser's metrics, and the
 * listener and observer counts from the page probe.
 */
export interface MemoryReading extends Resources {
  usedHeapBytes: number;
  backingStorageBytes: number;
  totalBytes: number;
  nodes: number;
  listeners: number;
  documents: number;
}

/** As `readingAfterGc` in `browser-bench.ts`: idle work first, then three collections. */
export async function readingAfterGc(page: Page): Promise<MemoryReading> {
  const cdp = await page.context().newCDPSession(page);
  try {
    await cdp.send('Performance.enable');
    await page.waitForTimeout(300);
    for (let i = 0; i < 3; i += 1) {
      await cdp.send('HeapProfiler.collectGarbage');
      await page.waitForTimeout(100);
    }
    const usage = (await cdp.send('Runtime.getHeapUsage')) as {
      usedSize: number;
      backingStorageSize?: number;
    };
    if (usage.backingStorageSize === undefined) throw new CalibrationError('browser-unavailable');
    const { metrics } = (await cdp.send('Performance.getMetrics')) as {
      metrics: { name: string; value: number }[];
    };
    const metric = (name: string): number => {
      const value = metrics.find((m) => m.name === name)?.value;
      if (value === undefined) throw new CalibrationError('browser-unavailable');
      return value;
    };
    const resources = await page.evaluate(() =>
      (window as unknown as { __memProbe: () => Resources }).__memProbe()
    );
    return {
      ...resources,
      usedHeapBytes: usage.usedSize,
      backingStorageBytes: usage.backingStorageSize,
      totalBytes: usage.usedSize + usage.backingStorageSize,
      nodes: metric('Nodes'),
      listeners: metric('JSEventListeners'),
      documents: metric('Documents'),
    };
  } finally {
    await cdp.detach();
  }
}

/** The handle that a session step gets: the page API, a reading, and a heap summary. */
export interface Session {
  /** Calls one page function with plain arguments and returns its plain result. */
  call<K extends keyof CalibrationPage>(
    name: K,
    ...args: Parameters<CalibrationPage[K]>
  ): Promise<Awaited<ReturnType<CalibrationPage[K]>>>;
  reading(): Promise<MemoryReading>;
  /** A heap summary by constructor, for the separate diagnostic run only. */
  heapSummary(): Promise<Summary>;
  readonly faceId: string;
  readonly browserVersion: string;
  /** Reloads the page: only for the control of the reload guard (`page-reloaded`). */
  reloadPage(): Promise<void>;
}

/** One isolated browser with one page on the calibration page, stopped in every path. */
export async function inSession<T>(
  base: string,
  limit: number,
  work: (session: Session) => Promise<T>
): Promise<{ value: T; peakBytes: number }> {
  let server: BrowserServer | undefined;
  let browser: Browser | undefined;
  let watch: Watch | undefined;
  let pid: number | undefined;
  let cdp: CDPSession | undefined;
  // Each cleanup runs in every path. A cleanup that fails throws a `CleanupError` that keeps the
  // code of the work's own failure (`withCleanup`), so a session never closes silently.
  return withCleanup(async () => {
    try {
      server = await chromium.launchServer({ headless: true });
    } catch {
      throw new CalibrationError('browser-unavailable');
    }
    pid = server.process().pid;
    if (pid === undefined) throw new CalibrationError('browser-unavailable');
    watch = watchBrowser(pid, SESSION_MS);
    browser = await chromium.connect(server.wsEndpoint());
    const context = await browser.newContext({ viewport: { width: 800, height: 600 } });
    const page = await context.newPage();
    page.setDefaultTimeout(STEP_MS);
    // The messages stay in the session: a page message can hold a served path.
    let pageErrors = 0;
    page.on('pageerror', () => void (pageErrors += 1));
    page.on('console', (m) => {
      if (m.type() === 'error') pageErrors += 1;
    });
    let loaded = false;
    let reloaded = false;
    page.on('framenavigated', (frame) => {
      if (loaded && frame === page.mainFrame()) reloaded = true;
    });
    await page.addInitScript(installProbe);
    try {
      await page.goto(base);
      await page.waitForFunction(() => '__calibration' in window, undefined, { timeout: STEP_MS });
    } catch {
      throw new CalibrationError('page-unavailable');
    }
    loaded = true;
    const call: Session['call'] = async (name, ...args) => {
      if (reloaded) throw new CalibrationError('page-reloaded');
      try {
        return (await page.evaluate(
          ([n, a]) =>
            (
              (window as unknown as { __calibration: Record<string, (...x: unknown[]) => unknown> })
                .__calibration[n as string] as (...x: unknown[]) => unknown
            )(...(a as unknown[])),
          [name, args] as const
        )) as never;
      } catch (error) {
        throw reloaded ? new CalibrationError('page-reloaded') : error;
      }
    };
    const { faceId } = await call('init', { limit });
    const session: Session = {
      call,
      reading: async () => {
        if (reloaded) throw new CalibrationError('page-reloaded');
        return readingAfterGc(page);
      },
      heapSummary: async () => {
        cdp ??= await page.context().newCDPSession(page);
        return heapSummary(cdp);
      },
      faceId,
      browserVersion: browser.version(),
      reloadPage: async () => {
        await page.reload();
        await page.waitForFunction(() => '__calibration' in window);
      },
    };
    let value: T;
    try {
      value = await work(session);
    } catch (error) {
      if (watch.tripped()) throw new CalibrationError('watchdog-stopped');
      if (reloaded) throw new CalibrationError('page-reloaded');
      throw error;
    }
    if (watch.tripped()) throw new CalibrationError('watchdog-stopped');
    if (reloaded) throw new CalibrationError('page-reloaded');
    if (pageErrors > 0) throw new CalibrationError('page-error');
    return { value, peakBytes: watch.peakBytes() };
  }, [
    () => cdp?.detach(),
    () => watch?.stop(),
    () => browser?.close(),
    () => server?.close(),
    async () => {
      const child = server?.process();
      if (pid !== undefined && child?.exitCode === null && child.signalCode === null)
        await killTree(pid);
    },
  ]);
}

export { summaryDiff };
