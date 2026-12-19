// The browser side of the response observer: an isolated headless Chromium under the hang
// watchdog, one fresh context for each page, inputs through the DevTools input pipeline, and the
// painted frames through the DevTools screencast. The runner process schedules each input and
// receives each frame on its own monotonic clock (`performance.now()` of the runner), so the page's
// event loop never decides when an input is due.
//
// The input commands resolve when the browser has handled the input, so the acknowledgement time
// includes any wait behind a busy page. The screencast sends a frame each time the page paints a
// change. The runner acknowledges each frame as it arrives, before it decodes it, so decoding
// never holds the next frame back in the browser.
//
// No ECMA-376 subclause applies: this file drives the browser.

import {
  chromium,
  type Browser,
  type BrowserContext,
  type BrowserServer,
  type CDPSession,
  type Page,
} from '@playwright/test';
import { killTree, watchBrowser, type Watch } from '../../hang/watchdog.ts';
import { NAMED_KEYS, type Step } from './cases.ts';
import { RESPONSE_SHEET } from './fixture.ts';
import {
  installFaults,
  installRetainer,
  installTracer,
  type FaultConfig,
  type TraceConfig,
} from './page.ts';
import { VIEWPORT } from './names.ts';
import type { Rect } from './pixels.ts';
import { RELEASE_STEP_MS, type ReleaseFailure, type Resources } from './resources.ts';

export { VIEWPORT } from './names.ts';

/**
 * The time one unit of work may take in a browser: one fresh view or one case run. The runner
 * restarts the watch before each unit (`Watch.restart`), so a long selection of short runs never
 * trips it, and one hung run does.
 */
export const BROWSER_MS = 5 * 60_000;

/** The time a page may take to show the response workbook. */
const OPEN_MS = 30_000;

/** A launched browser under the watchdog. */
export interface BrowserHandle {
  readonly browser: Browser;
  readonly watch: Watch;
  readonly version: string;
  /** The process id of the browser, for the cleanup checks. */
  readonly pid: number;
  /** Records a page context that failed to close, in the resource scope of the browser. */
  readonly recordFailure: (failure: ReleaseFailure) => void;
}

/** Keep the fallback separate so that a stalled close cannot prevent it from running. */
export function registerBrowserProcess(
  resources: Resources,
  server: {
    process(): Pick<ReturnType<BrowserServer['process']>, 'exitCode' | 'signalCode' | 'pid'>;
    close(): Promise<void>;
  },
  terminate = killTree
): number {
  const child = server.process();
  const { pid } = child;
  // Two owners, released newest first: the close, then the fallback. A close that fails is
  // counted, and a close that hangs times out (`RELEASE_STEP_MS`); in both cases the fallback
  // still kills a process tree that has not exited.
  resources.add('browser-process-fallback', async () => {
    if (pid !== undefined && child.exitCode === null && child.signalCode === null)
      await terminate(pid);
  });
  resources.add('browser-process', () => server.close());
  if (pid === undefined) throw new Error('the browser has no process id');
  return pid;
}

/** Launches an isolated headless Chromium, and registers its release in `resources`. */
export async function launch(resources: Resources): Promise<BrowserHandle> {
  const server = await chromium.launchServer({ headless: true });
  const pid = registerBrowserProcess(resources, server);
  const watch = watchBrowser(pid, BROWSER_MS);
  resources.add('browser-watch', () => watch.stop());
  const browser = await chromium.connect(server.wsEndpoint());
  resources.add('browser-connection', () => browser.close());
  return {
    browser,
    watch,
    version: browser.version(),
    pid,
    recordFailure: (failure) => resources.record(failure),
  };
}

/** One page on the demo, with its DevTools session. */
export interface Session {
  readonly context: BrowserContext;
  readonly page: Page;
  readonly cdp: CDPSession;
  /** Page errors and console errors, counted: their text may hold page data. */
  readonly errors: () => number;
  /** Closes the page context. Rejects when the close fails or passes `RELEASE_STEP_MS`. */
  readonly close: () => Promise<void>;
}

/** Closes `session` after its unit of work, and records a failed close: never hidden. */
export async function closeSession(handle: BrowserHandle, session: Session): Promise<void> {
  await session
    .close()
    .catch(() => handle.recordFailure({ owner: 'page-context', reason: 'threw' }));
}

export interface SessionOptions {
  readonly url: string;
  readonly workbook: Uint8Array;
  readonly faults?: FaultConfig;
  readonly tracer?: TraceConfig;
  /** The time the page may take to show the workbook. */
  readonly openMs?: number;
  /** The cleanup check's negative control: bytes that the page keeps after each large open. */
  readonly retainBytes?: number;
}

/** Opens the demo in a new context with `workbook` in place of its sample, and waits for the grid. */
export async function openSession(
  handle: BrowserHandle,
  options: SessionOptions
): Promise<Session> {
  const context = await handle.browser.newContext({
    viewport: VIEWPORT,
    deviceScaleFactor: 1,
    locale: 'en-US',
    timezoneId: 'UTC',
    reducedMotion: 'reduce',
  });
  let errors = 0;
  const close = async () => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      await Promise.race([
        context.close(),
        new Promise((_, reject) => {
          timer = setTimeout(
            () => reject(new Error('the page context did not close')),
            RELEASE_STEP_MS
          );
        }),
      ]);
    } finally {
      clearTimeout(timer);
    }
  };
  try {
    const body = Buffer.from(options.workbook);
    await context.route('**/sample.xlsx', (route) =>
      route.fulfill({
        body,
        contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      })
    );
    // No other origin: a check never fetches anything outside the served build.
    await context.route(/^(?!http:\/\/127\.0\.0\.1:)/, (route) => route.abort());
    if (options.faults) await context.addInitScript(installFaults, options.faults);
    if (options.tracer) await context.addInitScript(installTracer, options.tracer);
    if (options.retainBytes) await context.addInitScript(installRetainer, options.retainBytes);
    const page = await context.newPage();
    page.on('pageerror', () => (errors += 1));
    page.on('console', (m) => {
      if (m.type() === 'error') errors += 1;
    });
    page.on('dialog', (d) => void d.dismiss().catch(() => undefined));
    await page.goto(options.url);
    await page.waitForFunction(
      (name) =>
        document.querySelector('[role=grid]')?.getAttribute('aria-label') === `Worksheet ${name}`,
      RESPONSE_SHEET,
      { timeout: options.openMs ?? OPEN_MS }
    );
    await page.evaluate(() => document.fonts.ready.then(() => undefined));
    const cdp = await context.newCDPSession(page);
    await cdp.send('Emulation.setFocusEmulationEnabled', { enabled: true });
    return { context, page, cdp, errors: () => errors, close };
  } catch (error) {
    // The first failure stops the step; a failed close is still recorded.
    await close().catch(() => handle.recordFailure({ owner: 'page-context', reason: 'threw' }));
    throw error;
  }
}

/** The times of one sent input on the runner's clock. */
export interface Sent {
  readonly dispatchedAt: number;
  /** Resolves with the acknowledgement time, or null when the command failed. */
  readonly acked: Promise<number | null>;
}

/** The center of the grid stage, where the pointer rests and a zoom step points. */
export async function stageCenter(session: Session): Promise<{ x: number; y: number }> {
  return session.page.evaluate(() => {
    const r = document.querySelector('.xlsx-scroller')!.getBoundingClientRect();
    return { x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2) };
  });
}

const keyOf = (char: string) => {
  if (/^[a-z]$/i.test(char))
    return { code: `Key${char.toUpperCase()}`, vk: char.toUpperCase().charCodeAt(0) };
  if (/^[0-9]$/.test(char)) return { code: `Digit${char}`, vk: char.charCodeAt(0) };
  if (char === '.') return { code: 'Period', vk: 190 };
  throw new Error('a case sends only letters, digits and periods as keys');
};

/**
 * Sends `step` through the DevTools input pipeline and returns at once. A key sends its keydown,
 * whose acknowledgement comes after the page handled it, then its keyup; a failure of either is
 * a failed acknowledgement. The next input may go before this one is acknowledged: the browser
 * keeps their order.
 */
export function send(session: Session, step: Step, pointer: { x: number; y: number }): Sent {
  const cdp = session.cdp;
  const dispatchedAt = performance.now();
  const ack = (p: Promise<unknown>) => p.then(() => performance.now()).catch(() => null);
  // A key counts as taken only when the browser took its keydown and its keyup. The time is the
  // keydown's: the page handled the key then.
  const ackKey = (down: Promise<unknown>, up: Promise<unknown>) => {
    const downAt = down.then(() => performance.now());
    return Promise.all([downAt, up])
      .then(([at]) => at)
      .catch(() => null);
  };
  switch (step.kind) {
    case 'key': {
      const { code, vk } = NAMED_KEYS[step.key];
      const modifiers = step.shift ? 8 : 0;
      const text = step.key === 'Enter' ? '\r' : undefined;
      const down = cdp.send('Input.dispatchKeyEvent', {
        type: text ? 'keyDown' : 'rawKeyDown',
        key: step.key,
        code,
        windowsVirtualKeyCode: vk,
        modifiers,
        ...(text ? { text, unmodifiedText: text } : {}),
      });
      const up = cdp.send('Input.dispatchKeyEvent', {
        type: 'keyUp',
        key: step.key,
        code,
        windowsVirtualKeyCode: vk,
        modifiers,
      });
      return { dispatchedAt, acked: ackKey(down, up) };
    }
    case 'char': {
      const { code, vk } = keyOf(step.char);
      const down = cdp.send('Input.dispatchKeyEvent', {
        type: 'keyDown',
        key: step.char,
        code,
        windowsVirtualKeyCode: vk,
        text: step.char,
        unmodifiedText: step.char,
      });
      const up = cdp.send('Input.dispatchKeyEvent', {
        type: 'keyUp',
        key: step.char,
        code,
        windowsVirtualKeyCode: vk,
      });
      return { dispatchedAt, acked: ackKey(down, up) };
    }
    case 'text':
      return { dispatchedAt, acked: ack(cdp.send('Input.insertText', { text: step.text })) };
    case 'compose':
      return {
        dispatchedAt,
        acked: ack(
          cdp.send('Input.imeSetComposition', {
            text: step.text,
            selectionStart: step.text.length,
            selectionEnd: step.text.length,
          })
        ),
      };
    case 'zoom':
      return {
        dispatchedAt,
        acked: ack(
          cdp.send('Input.dispatchMouseEvent', {
            type: 'mouseWheel',
            x: pointer.x,
            y: pointer.y,
            deltaX: 0,
            deltaY: step.direction > 0 ? -100 : 100,
            modifiers: 2,
          })
        ),
      };
  }
}

/** Sends `step` and waits for its acknowledgement and two frames: an untimed setup input. */
export async function sendAndSettle(
  session: Session,
  step: Step,
  pointer: { x: number; y: number }
): Promise<void> {
  const acked = await send(session, step, pointer).acked;
  if (acked === null) throw new Error(`the browser refused a ${step.kind} input`);
  await session.page.evaluate(
    () =>
      new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve()))
      )
  );
}

/** Selects `ref` with the name box, then rests the pointer on the stage and focuses the grid. */
export async function goTo(session: Session, ref: string): Promise<{ x: number; y: number }> {
  const box = session.page.getByRole('textbox', { name: 'Cell reference' });
  await box.click();
  await box.fill(ref);
  await session.page.keyboard.press('Enter');
  const at = await box.inputValue();
  if (at !== ref) throw new Error(`the name box went to another cell`);
  const pointer = await stageCenter(session);
  await session.cdp.send('Input.dispatchMouseEvent', {
    type: 'mouseMoved',
    x: pointer.x,
    y: pointer.y,
  });
  return pointer;
}

/**
 * The text that the grid shows in `ref`, as the grid's live region says it after the name box
 * selects the cell: `{ref}, {content}` or `{ref}, empty` (`packages/i18n/en.json`, `grid`). The
 * live region takes its text from the same `shownText` that layout paints with, so a number
 * shows with its number format applied. Null when the live region never names the cell.
 */
export async function readShown(session: Session, ref: string): Promise<string | null> {
  await goTo(session, ref);
  try {
    const handle = await session.page.waitForFunction(
      (r) => {
        const said = document.querySelector('.xlsx-live')?.textContent ?? '';
        return said.startsWith(`${r}, `) ? said : null;
      },
      ref,
      { timeout: 2000, polling: 20 }
    );
    const content = ((await handle.jsonValue()) as string).slice(ref.length + 2);
    return content === 'empty' ? '' : content;
  } catch {
    return null;
  }
}

/** One frame as it arrived. */
export interface RawFrame {
  readonly receivedAt: number;
  readonly png: Uint8Array;
}

/** The screencast of one session: frames as they arrive, bounded. */
export class FrameStream {
  readonly #session: Session;
  #sink: ((frame: RawFrame) => void) | null = null;
  #started = false;
  constructor(session: Session) {
    this.#session = session;
    session.cdp.on('Page.screencastFrame', (event: { data: string; sessionId: number }) => {
      const receivedAt = performance.now();
      void session.cdp
        .send('Page.screencastFrameAck', { sessionId: event.sessionId })
        .catch(() => undefined);
      this.#sink?.({ receivedAt, png: new Uint8Array(Buffer.from(event.data, 'base64')) });
    });
  }

  /** Starts the screencast, at the viewport size, every frame. */
  async start(): Promise<void> {
    if (this.#started) return;
    this.#started = true;
    await this.#session.cdp.send('Page.startScreencast', {
      format: 'png',
      everyNthFrame: 1,
      maxWidth: VIEWPORT.width,
      maxHeight: VIEWPORT.height,
    });
  }

  /** Sends each frame from now on to `sink`, or stops with null. */
  listen(sink: ((frame: RawFrame) => void) | null): void {
    this.#sink = sink;
  }

  async stop(): Promise<void> {
    this.#sink = null;
    if (!this.#started) return;
    this.#started = false;
    await this.#session.cdp.send('Page.stopScreencast').catch(() => undefined);
  }
}

/** A captured frame of the whole viewport, as PNG. */
export async function captureFrame(session: Session): Promise<Uint8Array> {
  const { data } = (await session.cdp.send('Page.captureScreenshot', { format: 'png' })) as {
    data: string;
  };
  return new Uint8Array(Buffer.from(data, 'base64'));
}

/** The DOM facts of the open editor and the chrome that a fresh view measures. */
export interface DomFacts {
  readonly editor: {
    readonly rect: Rect;
    readonly stage: Rect;
    readonly borderWidth: number;
    readonly border: string;
    readonly background: string;
    readonly caretX: number | null;
    readonly lineTop: number;
    readonly lineBottom: number;
    readonly value: string;
    readonly selection: readonly [number, number];
  } | null;
  readonly grid: Rect;
  readonly formulaBar: Rect | null;
  readonly nameBox: Rect | null;
  readonly nameValue: string | null;
  readonly formulaValue: string | null;
  readonly gridFocused: boolean;
  readonly zoomLabel: string | null;
}

/**
 * Reads the DOM facts of the page. The caret column comes from the editor's font metrics through
 * a canvas, not from the editor: the left edge of the text plus the advance of the text before
 * the caret, composition included.
 */
export function readFacts(session: Session): Promise<DomFacts> {
  return session.page.evaluate(() => {
    const rectOf = (el: Element | null) => {
      if (!el) return null;
      const r = el.getBoundingClientRect();
      const x = Math.max(0, Math.round(r.left));
      const y = Math.max(0, Math.round(r.top));
      const right = Math.min(innerWidth, Math.round(r.right));
      const bottom = Math.min(innerHeight, Math.round(r.bottom));
      return right > x && bottom > y ? { x, y, width: right - x, height: bottom - y } : null;
    };
    const ta = document.querySelector<HTMLTextAreaElement>('textarea.xlsx-cell-editor');
    let editor = null;
    if (ta && !ta.hidden) {
      const s = getComputedStyle(ta);
      const r = ta.getBoundingClientRect();
      const start = ta.selectionStart ?? 0;
      const end = ta.selectionEnd ?? start;
      const canvas = document.createElement('canvas').getContext('2d')!;
      canvas.font = s.font;
      const left =
        r.left + parseFloat(s.borderLeftWidth) + parseFloat(s.paddingLeft) - ta.scrollLeft;
      const lineTop = r.top + parseFloat(s.borderTopWidth) + parseFloat(s.paddingTop);
      const lineHeight = parseFloat(s.lineHeight) || parseFloat(s.fontSize) * 1.2;
      editor = {
        rect: rectOf(ta)!,
        stage: rectOf(ta.offsetParent ?? ta.parentElement)!,
        borderWidth: Math.round(parseFloat(s.borderTopWidth)),
        border: s.borderTopColor,
        background: s.backgroundColor,
        caretX:
          start === end
            ? Math.floor(left + canvas.measureText(ta.value.slice(0, start)).width)
            : null,
        lineTop: Math.round(lineTop),
        lineBottom: Math.round(lineTop + lineHeight),
        value: ta.value,
        selection: [start, end] as [number, number],
      };
    }
    const formula = document.querySelector('[aria-label="Cell content"]');
    const name = document.querySelector<HTMLInputElement>('[aria-label="Cell reference"]');
    const zoom = document.querySelector('[aria-label^="Reset the zoom"]');
    return {
      editor,
      grid: rectOf(document.querySelector('.xlsx-scroller'))!,
      formulaBar: rectOf(formula),
      nameBox: rectOf(name),
      nameValue: name?.value ?? null,
      formulaValue: (formula as HTMLTextAreaElement | HTMLInputElement | null)?.value ?? null,
      gridFocused: !!document.activeElement?.closest('[role=grid], .xlsx-scroller'),
      zoomLabel: zoom?.textContent?.trim() ?? null,
    };
  });
}
