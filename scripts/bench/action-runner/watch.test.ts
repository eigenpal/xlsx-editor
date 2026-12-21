import { expect, test } from 'bun:test';
import { affectsReads, watchQueue, type WatchResult } from './watch.ts';

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((accept) => {
    resolve = accept;
  });
  return { promise, resolve };
}

const result: WatchResult = { code: 0, output: 'complete', diagnostics: '' };

test('a change during a run discards its success and coalesces further changes', async () => {
  const log: string[] = [];
  const first = deferred<WatchResult>();
  const started = deferred<void>();
  const finished = deferred<void>();
  const queue = watchQueue(
    {
      async run(n) {
        log.push('start ' + n);
        if (n === 1) {
          started.resolve();
          return first.promise;
        }
        return { ...result, code: 1 };
      },
      superseded(n) {
        log.push('discard ' + n);
      },
      publish(n, r) {
        log.push('publish ' + n + ' ' + r.code);
        finished.resolve();
      },
    },
    0
  );
  try {
    expect(log).toEqual([]);
    queue.change();
    await started.promise;
    queue.change();
    queue.change();
    queue.change();
    first.resolve(result);
    await finished.promise;
    expect(log).toEqual(['start 1', 'discard 1', 'start 4', 'publish 4 1']);
  } finally {
    queue.close();
  }
});

test('closing a watch cancels outstanding work and publishes nothing', async () => {
  const started = deferred<void>();
  const stopped = deferred<void>();
  const events: string[] = [];
  const queue = watchQueue(
    {
      run(_, signal) {
        started.resolve();
        return new Promise<WatchResult>((_, reject) => {
          signal.addEventListener(
            'abort',
            () => {
              stopped.resolve();
              reject(Error());
            },
            { once: true }
          );
        });
      },
      superseded() {
        events.push('discard');
      },
      publish() {
        events.push('publish');
      },
    },
    0
  );
  queue.change();
  await started.promise;
  queue.change();
  queue.close();
  queue.change();
  await stopped.promise;
  expect(events).toEqual([]);
});

test('watches include new callers and binding files but ignore build output', () => {
  for (const path of [
    'src/route.tsx',
    'new-package',
    'shared.mjs',
    'actions.json',
    'editor.vue',
    null,
  ])
    expect(affectsReads(path)).toBe(true);
  for (const path of ['node_modules/tmp.ts', 'dist/index.js', 'summary.log', 'dir\\dist\\part.js'])
    expect(affectsReads(path)).toBe(false);
});

test('a change aborts the stale run and the next run starts after it ends', async () => {
  const log: string[] = [];
  const started = deferred<void>();
  const finished = deferred<void>();
  const queue = watchQueue(
    {
      run(n, signal) {
        log.push('start ' + n);
        if (n > 1) return Promise.resolve(result);
        started.resolve();
        return new Promise<WatchResult>((accept) => {
          signal.addEventListener('abort', () => {
            log.push('abort ' + n);
            accept({ ...result, code: 143 });
          });
        });
      },
      superseded(n) {
        log.push('discard ' + n);
      },
      publish(n, r) {
        log.push('publish ' + n + ' ' + r.code);
        finished.resolve();
      },
    },
    0
  );
  try {
    queue.change();
    await started.promise;
    queue.change();
    await finished.promise;
    expect(log).toEqual(['start 1', 'abort 1', 'discard 1', 'start 2', 'publish 2 0']);
  } finally {
    queue.close();
  }
});

test('a failing report does not stop later runs', async () => {
  const published: number[] = [];
  const second = deferred<void>();
  let calls = 0;
  const queue = watchQueue(
    {
      run() {
        calls += 1;
        if (calls === 1) throw Error('synchronous failure');
        return Promise.resolve(result);
      },
      superseded() {},
      publish(n, r) {
        published.push(r.code);
        if (n === 1) throw Error('report failure');
        second.resolve();
      },
    },
    0
  );
  try {
    queue.change();
    while (published.length === 0) await new Promise((resolve) => setTimeout(resolve, 1));
    queue.change();
    await second.promise;
    expect(published).toEqual([1, 0]);
  } finally {
    queue.close();
  }
});

test('closing before the quiet interval ends starts no run', async () => {
  let runs = 0;
  const queue = watchQueue(
    {
      run() {
        runs += 1;
        return Promise.resolve(result);
      },
      superseded() {},
      publish() {},
    },
    5
  );
  queue.change();
  queue.close();
  await new Promise((resolve) => setTimeout(resolve, 20));
  expect(runs).toBe(0);
});
