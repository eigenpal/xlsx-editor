// A separate fresh browser context per adapter. Only the test build can call the bridge.
import { strict as assert } from 'node:assert';
import { join } from 'node:path';
import type { Browser } from '@playwright/test';
import { hostMessage } from '../../../../packages/core/src/editor/connection/validate';
import type {
  ClientMessage,
  HostMessage,
  PageMessage,
} from '../../../../packages/core/src/editor/connection/types';
import { session } from '../session';
import { Trace } from '../trace';
import { VIEWPORT } from '../../action-response/session';
import { Frames, controls } from './frames';
import type { Port } from './bridge';
import { links } from './links';

export async function exercise(browser: Browser, outDir: string, adapter: 'react' | 'vue') {
  const base = 'http://127.0.0.1';
  const trace = new Trace(),
    s = await session('near', undefined, trace);
  const pending = Promise.withResolvers<void>();
  try {
    const context = await browser.newContext({
      viewport: VIEWPORT,
      deviceScaleFactor: 1,
      locale: 'en-US',
      serviceWorkers: 'block',
    });
    try {
      const page = await context.newPage(),
        cdp = await context.newCDPSession(page);
      let errors = 0,
        action = 0;
      const queue: HostMessage[] = [],
        acks: number[] = [];
      let held: PageMessage | undefined;
      const cell = (ref: string) => page.locator('[data-cell="' + ref + '"]');
      const box = page.locator('.xlsx-name-box');
      const press = (key: string) => page.keyboard.press(key);
      const choose = async (ref: string) => {
        await box.fill(ref);
        await press('Enter');
        assert.equal(await box.inputValue(), ref);
      };
      const send = (message: HostMessage) =>
        page.evaluate((m) => (window as Port).deliver(m), message);
      const wait = async (ready: () => boolean | Promise<boolean>) => {
        for (let i = 0; i < 100; i++) {
          await s.host.exec.flush();
          trace.check();
          for (const m of queue.splice(0)) await send(m);
          if (await ready()) return;
          await Bun.sleep(8);
        }
        throw Error('missing delivery at ' + action);
      };
      const status = (tag: string, total = '—') =>
        wait(() =>
          page.evaluate(
            ([tag, total]) =>
              document.querySelector('#status')?.textContent === tag &&
              document.querySelector<HTMLOutputElement>('#total')?.value === total &&
              (total === '—'
                ? document.querySelector('[data-cell="D4"]')?.getAttribute('data-stale') === '1'
                : document.querySelector('[data-cell="D4"]')?.textContent === total),
            [tag, total]
          )
        );
      page.setDefaultTimeout(4000);
      await context.route('**/*', (route) => {
        const url = new URL(route.request().url());
        if (
          url.origin !== base ||
          (url.pathname !== '/' &&
            !/^\/assets\/[a-zA-Z0-9._-]+\.(?:css|js|woff2?|ttf|otf|wasm)$/.test(url.pathname))
        )
          return route.abort();
        return route.fulfill({
          path: join(outDir, url.pathname === '/' ? 'index.html' : url.pathname.slice(1)),
        });
      });
      page.on('console', (m) => {
        if (['warning', 'error'].includes(m.type())) errors++;
      });
      page.on('pageerror', () => errors++);
      page.on('requestfailed', () => errors++);
      page.on('response', (m) => {
        if (m.status() >= 400) errors++;
      });
      await page.exposeFunction('workbook', () => Array.from(s.workbook));
      await page.exposeFunction('dispatchWire', (m: ClientMessage) => {
        trace.capture(() => {
          trace.send(m, action);
          if (m.kind === 'page-ack') acks.push(m.viewId);
          s.wire.send(m);
        });
      });
      const origin = trace.clock();
      const seen = new Frames(
        { context, page, cdp, errors: () => errors, close: () => context.close() },
        origin
      );
      await s.wire.open({
        channelDown() {},
        channelUp() {},
        receive(raw) {
          trace.capture(() => {
            const m = hostMessage(raw);
            assert(m);
            trace.receive(m);
            if (action === 5 && m.kind === 'page') {
              assert(
                !held &&
                  m.revision === 2 &&
                  m.runId === 2 &&
                  m.cells.find((c) => c.row === 3 && c.col === 3)?.text === '41'
              );
              held = m;
              trace.delivery({ kind: 'held', view: m.viewId, run: m.runId, sequence: m.sequence });
            } else if (queue.length < 32) queue.push(m);
            else errors++;
          });
        },
      });
      await page.goto(base + '/?adapter=' + adapter);
      await status('Stored', '31');
      assert.equal(s.phase.attempts, 0);
      await page.evaluate(() => document.fonts.ready.then(() => undefined));
      await seen.stream.start();
      const calculate = () => page.locator('#calculate').click();
      action = 1;
      seen.begin();
      await calculate();
      await status('Current', '31');
      const warm = await seen.see('warm', 'A1', true);
      action = 2;
      await choose('B2');
      await press('4');
      await seen.draft();
      s.transfer.holdNext = pending.promise;
      seen.begin();
      await press('Enter');
      await wait(() => s.transfer.held === 1);
      await status('Pending');
      assert.equal(await cell('B2').textContent(), '2');
      const blank = await seen.see('pending', 'B3', false);
      seen.begin();
      pending.resolve();
      await status('Stale');
      await wait(async () => acks.length === 3 && (await cell('B2').textContent()) === '4');
      const stale = await seen.see('stale', 'B3', false);
      action = 3;
      seen.begin();
      await calculate();
      await status('Calculating');
      assert(s.phase.waiting);
      const calculating = await seen.see('calculating', 'B3', false);
      action = 4;
      seen.begin();
      await press('ArrowRight');
      await wait(async () => (await box.inputValue()) === 'C3');
      const key = await seen.see('key', 'C3', false);
      assert(s.phase.waiting);
      action = 3;
      await s.host.advance(17);
      seen.begin();
      s.resume();
      await status('Current', '41');
      const old = await seen.see('current', 'C3', true);
      action = 0;
      await choose('D500');
      await wait(async () => acks.length === 5 && (await cell('D500').textContent()) === '91');
      action = 5;
      await choose('B2');
      await wait(() => !!held);
      assert(held);
      action = 6;
      await press('6');
      await press('Enter');
      await status('Stale');
      await wait(async () => acks.length === 6 && (await cell('B2').textContent()) === '6');
      action = 7;
      seen.begin();
      await calculate();
      await status('Current', '51');
      const newer = await seen.see('newer', 'B3', true);
      // A hover forces a distinct composited frame after the delayed page was consumed.
      seen.begin();
      assert.deepEqual(await send(held), { notices: 0, acks: 0 });
      const delivered = performance.now();
      trace.delivery({
        kind: 'rejected',
        view: held.viewId,
        run: held.runId,
        sequence: held.sequence,
      });
      await page.locator('#end').hover();
      await status('Current', '51');
      const late = await seen.see('late', 'B3', true, newer, delivered);
      await seen.misplaced('B3');
      controls(warm, old, newer, blank, stale, late, calculating, key);
      assert.deepEqual(acks, [1, 2, 3, 4, 5, 7, 8]);
      await seen.stream.stop();
      await page.locator('#end').click();
      assert.equal(await page.locator('#status').textContent(), 'Closed');
      assert(await page.locator('#editor').evaluate((el) => el.hasAttribute('inert')));
      assert.deepEqual(await send(held), { notices: 0, acks: 0 });
      assert.equal(await page.locator('#status').textContent(), 'Closed');
      assert.equal(errors, 0);
      await s.close();
      const t = trace.finish(s.host.events, s.host.supervisor.records());
      assert.equal(t.frames.length, 20);
      assert.equal(t.operations.length, 13);
      assert.equal(s.counters().delivered, 20);
      assert.deepEqual(
        t.operations.filter((o) => o.kind === 'calculate').map((o) => o.result?.evaluated),
        [3, 2, 2]
      );
      assert.equal(s.transfer.held + s.transfer.pending, 0);
      assert.equal(s.counters().channelsClosed, 1);
      assert.equal(queue.length, 0);
      const frames = links(t, seen.observed);
      assert.throws(
        () => links(t, { ...seen.observed, pending: undefined }),
        /missing observation/
      );
      assert.throws(
        () => links(t, { ...seen.observed, key: seen.observed.current }),
        /reversed handoff/
      );
      return {
        adapter,
        frames,
        messages: t.frames.length,
        operations: t.operations.length,
        heldView: held.viewId,
        errors,
      };
    } finally {
      await context.close();
    }
  } finally {
    pending.resolve();
    await s.close();
  }
}
