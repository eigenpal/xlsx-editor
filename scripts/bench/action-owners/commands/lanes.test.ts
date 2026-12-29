// Controls of the lanes of the command checks (`lanes.ts`), and of the case loop of one adapter
// (`runAdapterCases`) with a fake browser: no browser, no page server and no port.

import { describe, expect, test } from 'bun:test';
import type { Browser } from '@playwright/test';
import { withRelease } from '../../action-routes/release.ts';
import { ROUTE_CASES, runAdapterCases, type CaseList, type CommandRun } from './browser-checks.ts';
import { COMMAND_CASES } from './cases.ts';
import { runLanes } from './lanes.ts';
import type { PageAdapter } from './subjects.ts';

/** A promise that the test settles. */
function gate() {
  let open: () => void = () => undefined;
  const opened = new Promise<void>((resolve) => (open = resolve));
  return { open, opened };
}

describe('runLanes', () => {
  test('the two adapters run at once', async () => {
    const other = { react: gate(), vue: gate() };
    // Each adapter ends only after the other one started.
    await runLanes(['react', 'vue'], async (adapter) => {
      other[adapter].open();
      await other[adapter === 'react' ? 'vue' : 'react'].opened;
    });
  });

  test('a repeated adapter waits for its earlier turn, and two at most run', async () => {
    const log: string[] = [];
    const running = new Set<PageAdapter>();
    let peak = 0;
    await runLanes(['react', 'vue', 'react', 'react', 'vue'], async (adapter, index) => {
      expect(running.has(adapter)).toBe(false);
      running.add(adapter);
      peak = Math.max(peak, running.size);
      await Bun.sleep(1);
      running.delete(adapter);
      log.push(`${adapter}-${index}`);
    });
    expect(peak).toBe(2);
    expect(log.filter((l) => l.startsWith('react'))).toEqual(['react-0', 'react-2', 'react-3']);
    expect(log.filter((l) => l.startsWith('vue'))).toEqual(['vue-1', 'vue-4']);
  });

  test('no adapter runs nothing', async () => {
    let ran = 0;
    await runLanes([], async () => void (ran += 1));
    expect(ran).toBe(0);
  });

  for (const failing of ['react', 'vue'] as const)
    test(`a failure of ${failing} releases the shared owner after the other lane ended`, async () => {
      const log: string[] = [];
      const failed = gate();
      const run = withRelease(
        () =>
          runLanes(['react', 'vue', failing], async (adapter) => {
            try {
              if (adapter === failing) throw new Error(adapter);
              await failed.opened;
              await Bun.sleep(1);
              log.push('other ended');
            } finally {
              log.push(`${adapter} server`);
              if (adapter === failing) failed.open();
            }
          }),
        () => [() => log.push('browser')]
      );
      await expect(run).rejects.toThrow(failing);
      const other = failing === 'react' ? 'vue' : 'react';
      // The later turn of the failed adapter does not start.
      expect(log).toEqual([`${failing} server`, 'other ended', `${other} server`, 'browser']);
    });

  test('the failures of both lanes reject together, in the order of the input', async () => {
    const vueFailed = gate();
    const error = await runLanes(['react', 'vue'], async (adapter) => {
      if (adapter === 'react') await vueFailed.opened;
      else vueFailed.open();
      throw new Error(adapter);
    }).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(AggregateError);
    expect((error as AggregateError).errors.map((e: Error) => e.message)).toEqual(['react', 'vue']);
  });
});

/** The page servers of the fake browser. Nothing listens on them. */
const URLS: Readonly<Record<PageAdapter, string>> = {
  react: 'http://127.0.0.1:1/',
  vue: 'http://127.0.0.1:2/',
};

/** One context of the fake browser: what its one page did. */
interface FakeContext {
  url: string;
  mounts: number;
  closes: number;
  /** Whether the page aborts a request to a URL. */
  aborts: (url: string) => boolean;
}

/**
 * A browser whose pages answer each call after a task. The read of a page gives its own address
 * and its own mount count. A page whose address has `broken` does not open.
 */
function fakeBrowser(broken?: string) {
  const contexts: FakeContext[] = [];
  const open = new Set<FakeContext>();
  const peak = { all: 0, react: 0, vue: 0 };
  const count = (adapter: PageAdapter) =>
    [...open].filter((c) => c.url.startsWith(URLS[adapter])).length;
  const later = async <T>(value: T): Promise<T> => {
    await Bun.sleep(0);
    return value;
  };
  const browser = {
    newContext: async () => {
      const own: FakeContext = { url: '', mounts: 0, closes: 0, aborts: () => false };
      contexts.push(own);
      open.add(own);
      peak.all = Math.max(peak.all, open.size);
      const page = {
        on: () => undefined,
        route: async (match: (u: URL) => boolean) => {
          own.aborts = (url) => match(new URL(url));
        },
        goto: async (url: string) => {
          own.url = url;
          peak.react = Math.max(peak.react, count('react'));
          peak.vue = Math.max(peak.vue, count('vue'));
          await later(null);
          if (broken && url.includes(broken)) throw new Error('not-opened');
        },
        waitForFunction: () => later(null),
        evaluate: (_: unknown, [, name]: readonly [string, string, unknown]) => {
          if (name === 'mount') own.mounts += 1;
          if (name === 'read') return later({ url: own.url, mounts: own.mounts });
          return later(name === 'mount' ? true : 'done');
        },
        keyboard: { press: () => later(null), type: () => later(null) },
      };
      return {
        newPage: async () => page,
        close: async () => {
          await later(null);
          own.closes += 1;
          open.delete(own);
        },
      };
    },
  } as unknown as Browser;
  return { browser, contexts, open, peak };
}

// Cases of keys and page steps only: the fake page has no slots, no chooser and no input method.
const LIST: CaseList = {
  cases: COMMAND_CASES.slice(0, 4),
  fault: 'none',
  routes: ROUTE_CASES.filter((c) => c.name.startsWith('keys.')).slice(0, 4),
};
const CASES = LIST.cases.length + LIST.routes.length;

/** Runs the list in both adapters in the lanes, with `fake` as the shared browser. */
async function runBoth(
  fake: ReturnType<typeof fakeBrowser>,
  adapters: readonly PageAdapter[],
  tripped: () => string | null = () => null
): Promise<CommandRun[][]> {
  const runs = adapters.map((): CommandRun[] => []);
  await runLanes(adapters, (adapter, index) =>
    runAdapterCases(fake.browser, URLS[adapter], adapter, LIST, tripped, runs[index]!)
  );
  return runs;
}

const checks = (runs: readonly CommandRun[]) =>
  runs.map((r) => `${r.spec.check}|${r.spec.subject}`);

describe('the cases of both adapters in one browser', () => {
  test('each case has a context of its own, and at most one of each adapter is open', async () => {
    const fake = fakeBrowser();
    await runBoth(fake, ['react', 'vue']);
    expect(LIST.routes).toHaveLength(4);
    expect(fake.contexts).toHaveLength(2 * CASES);
    for (const c of fake.contexts) expect([c.mounts, c.closes]).toEqual([1, 1]);
    expect(fake.open.size).toBe(0);
    expect(fake.peak).toEqual({ all: 2, react: 1, vue: 1 });
  });

  test('each adapter reads its own pages, in the order of the cases, as it does alone', async () => {
    const [react, vue] = await runBoth(fakeBrowser(), ['react', 'vue']);
    const alone = {
      react: (await runBoth(fakeBrowser(), ['react']))[0]!,
      vue: (await runBoth(fakeBrowser(), ['vue']))[0]!,
    };
    expect(react).toEqual(alone.react);
    expect(vue).toEqual(alone.vue);
    for (const [adapter, runs] of [
      ['react', react!],
      ['vue', vue!],
    ] as const)
      for (const r of runs) {
        expect(r.spec.adapter).toBe(adapter);
        expect(String(r.seen?.['url'])).toStartWith(URLS[adapter]);
        expect(r.seen?.['mounts']).toBe(1);
      }
    // An adapter that is named again gives its runs again, at its own place.
    const again = await runBoth(fakeBrowser(), ['vue', 'react', 'vue']);
    expect(again).toEqual([alone.vue, alone.react, alone.vue]);
  });

  test('each page aborts a request that leaves the loopback host', async () => {
    const fake = fakeBrowser();
    await runBoth(fake, ['react', 'vue']);
    for (const c of fake.contexts) {
      expect(c.aborts(c.url)).toBe(false);
      expect(c.aborts('https://example.com/')).toBe(true);
      expect(c.aborts('http://localhost:1/')).toBe(true);
    }
  });

  test('a page that does not open closes its context and fails its own cases only', async () => {
    const fake = fakeBrowser('routes-vue');
    const [react, vue] = await runBoth(fake, ['react', 'vue']);
    expect(react!.every((r) => r.seen !== null)).toBe(true);
    const routes = new Set(LIST.routes.map((c) => `commands.vue.${c.name}`));
    for (const r of vue!) expect(r.seen === null).toBe(routes.has(r.spec.check));
    expect(fake.contexts).toHaveLength(2 * CASES);
    for (const c of fake.contexts) expect(c.closes).toBe(1);
  });

  test('after the watchdog tripped, each later case has a record and opens no page', async () => {
    const fake = fakeBrowser();
    const runs = await runBoth(fake, ['react', 'vue'], () =>
      fake.contexts.length >= 4 ? 'the browser' : null
    );
    // The two lanes each check before they open, so the count is exact.
    expect(fake.contexts).toHaveLength(4);
    expect(fake.open.size).toBe(0);
    const full = await runBoth(fakeBrowser(), ['react', 'vue']);
    expect(runs.map(checks)).toEqual(full.map(checks));
    for (const lane of runs) expect(lane.at(-1)!.seen).toBeNull();
  });
});
