// The browser runner of the command checks: the site cases (`cases.ts`) and the route cases
// (`route-cases.ts`) in a real mounted React and Vue editor, in a headless browser, with the real
// keyboard and pointer. The setup follows the route checks (`scripts/bench/action-routes/run.ts`
// and `server.ts`): a Vite page server over the workspace sources on loopback, one browser under
// a watchdog, and a new browser context for each case, so no state crosses cases. The two adapters
// run side by side in that browser (`lanes.ts`), each with its cases in order. Differences:
// the page folder of these checks, the read counters of the command module (`instrument.ts`), and
// a dedicated port for each adapter, which the run checks is free before it starts a server. A
// busy port stops the run with an error: the run never takes another port.
//
// Only a page error count, fixed tokens, numbers and booleans leave the page. A case that
// fails to run observes nothing, so its record says `incomplete`.

import react from '@vitejs/plugin-react';
import { chromium, type Browser, type Page } from '@playwright/test';
import { Buffer } from 'node:buffer';
import { createServer as netServer } from 'node:net';
import { join } from 'node:path';
import { createServer, type UserConfig, type ViteDevServer } from 'vite';
import type { Adapter } from '../../action-inventory/index.ts';
import { killTree, watchBrowser } from '../../../hang/watchdog.ts';
import { listenOrClose, withRelease } from '../../action-routes/release.ts';
import { COMMAND_CASES, type CommandCase } from './cases.ts';
import { CELL_EDITOR_CASES } from './cell-editor-cases.ts';
import { CLIPBOARD_CASES } from './clipboard-cases.ts';
import { DESTROY_CASES } from './destroy-cases.ts';
import { KEY_CASES } from './key-cases.ts';
import { GRID_CASES, type RouteCase } from './route-cases.ts';
import { SLOT_CASES } from './slot-cases.ts';
import { BOOKS, type CaseSpec, type Observation } from './evidence.ts';
import { commandReads, sourceErrors } from './instrument.ts';
import { subjectsOf, type PageAdapter } from './subjects.ts';
import { runLanes } from './lanes.ts';
import type { CommandsPage, ReadFault, Step } from './page/probe.ts';
import type {
  RouteChrome,
  RouteSlot,
  RoutesPage,
  Step as RoutePageStep,
} from './page/routes-probe.ts';

/** Every route case, in a fixed order. */
export const ROUTE_CASES: readonly RouteCase[] = [
  ...CLIPBOARD_CASES,
  ...SLOT_CASES,
  ...CELL_EDITOR_CASES,
  ...DESTROY_CASES,
  ...KEY_CASES,
  ...GRID_CASES,
];

const ROOT = join(import.meta.dir, '../../../..');
const PAGE = join(import.meta.dir, 'page');
const pkg = (path: string): string => join(ROOT, 'packages', path);

/** The dedicated port of each adapter's page. No other check of the repository uses them. */
export const PORTS: Readonly<Record<PageAdapter, number>> = { react: 5641, vue: 5642 };
/** The longest time of one step in a page. */
const STEP_MS = 20_000;
/** The longest time of the browser for both adapters. */
const BROWSER_MS = 600_000;
export const PAGE_ADAPTERS: readonly PageAdapter[] = ['react', 'vue'];

function config(adapter: PageAdapter): UserConfig {
  const virtual = [
    { find: /^virtual:action-owners-commands\/vue-adapter$/, replacement: pkg('vue/src/index.ts') },
    {
      find: /^virtual:action-owners-commands\/vue-styles$/,
      replacement: pkg('vue/src/styles/editor.css'),
    },
    {
      find: /^virtual:action-owners-commands\/react-styles$/,
      replacement: pkg('react/src/styles/editor.css'),
    },
  ];
  return {
    configFile: false,
    root: PAGE,
    publicDir: false,
    // The shipped guard: the pages run the adapters as a package build runs them.
    define: { __XLSX_SHIPPING__: 'true' },
    plugins: [commandReads(), ...(adapter === 'react' ? [react()] : [])],
    resolve: {
      alias: [
        {
          find: /^@xlsx-editor\.dev\/core\/styles\/editor\.css$/,
          replacement: pkg('core/src/styles/editor.css'),
        },
        { find: /^@xlsx-editor\.dev\/core\/(\w+)$/, replacement: pkg('core/src/$1/index.ts') },
        { find: /^@xlsx-editor\.dev\/core$/, replacement: pkg('core/src/index.ts') },
        { find: /^@xlsx-editor\.dev\/react$/, replacement: pkg('react/src/index.ts') },
        ...virtual,
        { find: /^@xlsx-editor\.dev\/i18n\/([\w-]+)$/, replacement: pkg('i18n/src/$1.ts') },
        { find: /^@xlsx-editor\.dev\/i18n$/, replacement: pkg('i18n/src/index.ts') },
      ],
    },
    cacheDir: join(ROOT, 'local/triage/action-owners-commands/vite', adapter),
    optimizeDeps: {
      noDiscovery: true,
      include:
        adapter === 'react'
          ? ['react', 'react-dom/client', 'react/jsx-runtime', 'react/jsx-dev-runtime']
          : ['vue'],
      exclude: ['harfbuzzjs', '@docx-editor.dev/fonts'],
    },
    ...(adapter === 'vue' ? { oxc: { jsx: { runtime: 'automatic', importSource: 'vue' } } } : {}),
    server: {
      host: '127.0.0.1',
      port: PORTS[adapter],
      strictPort: true,
      fs: { allow: [ROOT] },
      hmr: false,
      watch: null,
    },
    logLevel: 'error',
    clearScreen: false,
  } as UserConfig;
}

/** True when nothing listens on the loopback `port`: a probe listens on it and closes. */
export function portFree(port: number): Promise<boolean> {
  return new Promise((resolve) => {
    const probe = netServer();
    probe.once('error', () => resolve(false));
    probe.listen({ host: '127.0.0.1', port, exclusive: true }, () =>
      probe.close(() => resolve(true))
    );
  });
}

async function startServer(adapter: PageAdapter): Promise<{ url: string; server: ViteDevServer }> {
  const server = await listenOrClose(await createServer(config(adapter)));
  const address = server.httpServer?.address();
  if (!address || typeof address === 'string' || address.port !== PORTS[adapter]) {
    await server.close();
    throw new Error('page-server');
  }
  return { url: `http://127.0.0.1:${address.port}/`, server };
}

/** The case specs of one case in one adapter: one for each subject that it verifies. */
export function caseSpecs(c: CommandCase, adapter: PageAdapter): CaseSpec[] {
  return subjectsOf(adapter, c.site, c.readers).map((subject) => ({
    check: `commands.${adapter}.${c.name}`,
    subject,
    adapter: adapter as Adapter,
    state: c.state,
    role: c.role,
    expected: c.expected,
    books: [c.book],
    input: { site: c.site, mode: c.mode, save: c.save, steps: c.steps },
    want: { mounted: true, pageErrors: 0, ...c.want },
  }));
}

/** The case spec of one route case in one adapter. */
export function routeSpec(c: RouteCase, adapter: PageAdapter): CaseSpec {
  return {
    check: `commands.${adapter}.${c.name}`,
    subject: c.subjects[adapter]!,
    adapter: adapter as Adapter,
    state: c.state,
    role: c.role,
    expected: c.expected,
    books: [c.book ?? 'first'],
    input: {
      mode: c.mode,
      ...(c.chrome ? { chrome: c.chrome } : {}),
      ...(c.paintWhileOpening ? { paintWhileOpening: true } : {}),
      steps: c.steps,
    },
    want: { mounted: true, pageErrors: 0, ...c.want },
  };
}

const timed = <T>(work: Promise<T>): Promise<T> =>
  Promise.race([
    work,
    new Promise<T>((_, reject) => setTimeout(() => reject(new Error('step-timeout')), STEP_MS)),
  ]);

/** Call `name` of the page object `api` (`__commands` or `__routes`) with `arg`. */
function call<P, K extends keyof P & string>(
  page: Page,
  api: '__commands' | '__routes',
  name: K,
  arg: P[K] extends (x: infer A) => unknown ? A : never
): Promise<P[K] extends (x: never) => Promise<infer R> ? R : never> {
  return timed(
    page.evaluate(
      ([o, n, a]) =>
        (
          (window as unknown as Record<string, Record<string, (x: unknown) => unknown>>)[o]![n] as (
            x: unknown
          ) => unknown
        )(a),
      [api, name, arg] as const
    ) as never
  );
}

/** A new context and page that reach only the loopback page server. */
async function openPage(browser: Browser, url: string, api: '__commands' | '__routes') {
  const context = await browser.newContext({ viewport: { width: 1200, height: 800 } });
  try {
    const page = await context.newPage();
    const errors = { count: 0 };
    page.on('pageerror', () => void (errors.count += 1));
    // Only the loopback page server answers: no request leaves the host.
    await page.route(
      (u) => !(u.hostname === '127.0.0.1' || u.protocol === 'data:'),
      (route) => route.abort()
    );
    await timed(page.goto(url));
    await timed(page.waitForFunction((name) => name in window, api));
    return { context, page, errors };
  } catch (error) {
    // The caller gets no context to close: a page that did not open must not run on.
    await context.close().catch(() => undefined);
    throw error;
  }
}

/** Run one case in a new context. Null when it could not run to its read. */
export async function runCommandCase(
  browser: Browser,
  url: string,
  c: CommandCase,
  fault: ReadFault = 'none'
): Promise<Observation | null> {
  let context: Awaited<ReturnType<typeof openPage>>['context'] | undefined;
  try {
    const opened = await openPage(browser, url, '__commands');
    context = opened.context;
    const { page } = opened;
    const mounted = await call<CommandsPage, 'mount'>(page, '__commands', 'mount', {
      bytes: [...BOOKS[c.book]()],
      mode: c.mode,
      site: c.site,
      save: c.save,
      fault,
    });
    const seen: Record<string, Observation[string]> = { mounted };
    for (const step of c.steps) {
      const { as, ...plain } = step;
      let result: string;
      if (plain.k === 'press') {
        await timed(page.keyboard.press(plain.key));
        result = 'pressed';
      } else if (plain.k === 'type') {
        await timed(page.keyboard.type(plain.text));
        result = 'typed';
      } else result = await call<CommandsPage, 'act'>(page, '__commands', 'act', plain as Step);
      if (as) seen[as] = result;
    }
    Object.assign(seen, await call<CommandsPage, 'read'>(page, '__commands', 'read', null));
    seen.pageErrors = opened.errors.count;
    return seen;
  } catch {
    return null;
  } finally {
    await context?.close().catch(() => undefined);
  }
}

/** The menu of the menu bar that holds each slot that a case presses. */
const MENU_OF: Readonly<Record<RouteSlot, string>> = {
  'edit.copy': 'edit',
  'edit.cut': 'edit',
  'edit.paste': 'edit',
  'edit.selectAll': 'edit',
  'file.open': 'file',
  'merge.merge': 'format',
  'merge.mergeCenter': 'format',
  'merge.unmerge': 'format',
  'sheet.add': 'insert',
  'view.headings': 'view',
  'view.zoomIn': 'view',
  'view.zoomOut': 'view',
  'view.zoomReset': 'view',
};

/** How long a press of Open waits for the file chooser of the page. */
const CHOOSER_MS = 3_000;

/**
 * Press `slot` in `target` with the real pointer, and the real keyboard for the context menu.
 * The press goes to the row even while it is disabled: a disabled row must do nothing. A press
 * of Open picks a generated workbook in the file chooser, if one opens.
 */
async function pressSlot(
  page: Page,
  target: RouteChrome,
  slot: RouteSlot,
  pick: 'second' | 'broken' = 'second',
  paintWhileOpening = false
): Promise<string> {
  if (target === 'menubar')
    await page.locator(`[data-menu="${MENU_OF[slot]}"] > [role="menuitem"]`).click();
  // The grid context menu opens at the active cell on Shift+F10.
  if (target === 'context') await page.keyboard.press('Shift+F10');
  const scope = {
    menubar: '[role="menu"]',
    context: '.xlsx-context-menu',
    toolbar: '.xlsx-toolbar',
  } as const;
  const row = page.locator(`${scope[target]} [data-slot="${slot}"]`);
  await row.waitFor({ state: 'visible' });
  if (slot !== 'file.open') {
    await row.click({ force: true });
    return 'clicked';
  }
  const chooser = page.waitForEvent('filechooser', { timeout: CHOOSER_MS }).catch(() => null);
  await row.click({ force: true });
  const picked = await chooser;
  if (!picked) return 'no-chooser';
  // Install the delay in the page. The chooser handle can use a separate
  // script context whose File object the editor never sees. Wait for the
  // delayed read before starting the normal observations of the result.
  const opening = paintWhileOpening
    ? await page.evaluateHandle(
        (input) => ({
          ready: new Promise<void>((resolve, reject) => {
            input.addEventListener(
              'change',
              () => {
                const file = (input as HTMLInputElement).files?.[0];
                if (!file) return reject(new Error('No picked file'));
                const read = file.arrayBuffer.bind(file);
                file.arrayBuffer = async () => {
                  const bytes = await read();
                  await new Promise<void>((painted) =>
                    requestAnimationFrame(() => requestAnimationFrame(() => painted()))
                  );
                  resolve();
                  return bytes;
                };
              },
              { capture: true, once: true }
            );
          }),
        }),
        picked.element()
      )
    : undefined;
  const buffer = Buffer.from(BOOKS[pick]());
  await picked.setFiles({ name: 'second.xlsx', mimeType: 'application/octet-stream', buffer });
  if (opening) await opening.evaluate(({ ready }) => ready);
  return 'chooser';
}

/**
 * An input method of the browser composes `text` where the keyboard is (`start`), or commits
 * it (`commit`): the browser fires the composition events, as for a real input method.
 */
async function compose(page: Page, op: 'start' | 'commit', text: string): Promise<string> {
  const cdp = await page.context().newCDPSession(page);
  try {
    if (op === 'start')
      await cdp.send('Input.imeSetComposition', {
        text,
        selectionStart: text.length,
        selectionEnd: text.length,
      });
    else await cdp.send('Input.insertText', { text });
  } finally {
    await cdp.detach().catch(() => undefined);
  }
  return 'composed';
}

/** Run one route case in a new context. Null when it could not run to its read. */
export async function runRouteCase(
  browser: Browser,
  url: string,
  c: RouteCase
): Promise<Observation | null> {
  let context: Awaited<ReturnType<typeof openPage>>['context'] | undefined;
  try {
    const opened = await openPage(browser, url, '__routes');
    context = opened.context;
    const { page } = opened;
    const mounted = await call<RoutesPage, 'mount'>(page, '__routes', 'mount', {
      bytes: [...BOOKS[c.book ?? 'first']()],
      mode: c.mode,
      ...(c.chrome ? { chrome: c.chrome } : {}),
    });
    const seen: Record<string, Observation[string]> = { mounted };
    for (const step of c.steps) {
      const { as, ...plain } = step;
      let result: string;
      if (plain.k === 'press') {
        await timed(page.keyboard.press(plain.key));
        result = 'pressed';
      } else if (plain.k === 'compose') {
        result = await timed(compose(page, plain.op, plain.text));
      } else if (plain.k === 'click') {
        result = await timed(
          pressSlot(page, plain.target, plain.slot ?? 'edit.paste', plain.pick, c.paintWhileOpening)
        );
      } else
        result = await call<RoutesPage, 'act'>(page, '__routes', 'act', plain as RoutePageStep);
      if (as) {
        seen[as] = result;
        seen[`${as}.ok`] = result === 'ok';
      }
    }
    Object.assign(seen, await call<RoutesPage, 'read'>(page, '__routes', 'read', null));
    seen.pageErrors = opened.errors.count;
    return seen;
  } catch {
    return null;
  } finally {
    await context?.close().catch(() => undefined);
  }
}

export type CommandRun = { spec: CaseSpec; seen: Observation | null };

/** What one adapter runs: the site cases with their read fault, then the route cases. */
export interface CaseList {
  readonly cases: readonly CommandCase[];
  readonly fault: ReadFault;
  readonly routes: readonly RouteCase[];
}

/**
 * Run the cases of one adapter in order, one context at a time, from its page server at `url`.
 * Each run goes to `runs` when it ends. After the watchdog tripped, a case observes nothing.
 */
export async function runAdapterCases(
  browser: Browser,
  url: string,
  adapter: PageAdapter,
  { cases, fault, routes }: CaseList,
  tripped: () => string | null,
  runs: CommandRun[]
): Promise<void> {
  for (const c of cases) {
    const specs = caseSpecs(c, adapter);
    if (specs.length === 0) continue;
    const seen = tripped()
      ? null
      : await runCommandCase(browser, `${url}${adapter}.html`, c, fault);
    for (const spec of specs) runs.push({ spec, seen });
  }
  for (const c of routes) {
    if (!c.subjects[adapter]) continue;
    const seen = tripped() ? null : await runRouteCase(browser, `${url}routes-${adapter}.html`, c);
    runs.push({ spec: routeSpec(c, adapter), seen });
  }
}

/**
 * Run every site case and route case in both adapters side by side, each adapter with its own
 * page server on its own port. The runs are in the order of `adapters`, then of the cases,
 * whichever adapter ends first. The browser closes after both adapters ended. `fault` stubs one
 * read in every site page: only the fault tests pass one.
 */
export async function runCommandCases(
  cases: readonly CommandCase[] = COMMAND_CASES,
  adapters: readonly PageAdapter[] = PAGE_ADAPTERS,
  fault: ReadFault = 'none',
  routes: readonly RouteCase[] = ROUTE_CASES
): Promise<{ runs: CommandRun[]; errors: string[] }> {
  const errors = sourceErrors();
  if (errors.length > 0) return { runs: [], errors };
  for (const adapter of adapters)
    if (!(await portFree(PORTS[adapter]))) errors.push(`commands: port-busy-${adapter}`);
  if (errors.length > 0) return { runs: [], errors };
  // The runs of each entry of `adapters`. An adapter that fails keeps the runs before the failure.
  const runs = adapters.map((): CommandRun[] => []);
  let pid: number | undefined;
  let server: Awaited<ReturnType<typeof chromium.launchServer>> | undefined;
  let browser: Browser | undefined;
  const watch = { stop: () => undefined as void, tripped: () => null as string | null };
  try {
    await withRelease(
      async () => {
        server = await chromium
          .launchServer({ channel: 'chrome', headless: true })
          .catch(() => chromium.launchServer({ headless: true }));
        pid = server.process().pid;
        if (pid !== undefined) Object.assign(watch, watchBrowser(pid, BROWSER_MS));
        const shared = (browser = await chromium.connect(server.wsEndpoint()));
        await runLanes(adapters, async (adapter, index) => {
          const page = await startServer(adapter);
          try {
            const list = { cases, fault, routes };
            await runAdapterCases(shared, page.url, adapter, list, watch.tripped, runs[index]!);
          } finally {
            await page.server.close();
          }
        });
      },
      () => [
        () => watch.stop(),
        () => browser?.close(),
        () => server?.close(),
        async () => {
          const child = server?.process();
          if (pid !== undefined && child?.exitCode === null && child.signalCode === null)
            await killTree(pid);
        },
      ]
    );
  } catch {
    errors.push('commands: browser-unavailable');
  }
  if (watch.tripped()) errors.push('commands: browser-watchdog');
  return { runs: runs.flat(), errors };
}
