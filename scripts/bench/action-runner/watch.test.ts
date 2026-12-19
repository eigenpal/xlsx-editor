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

test('closing a watch waits for the active run, starts nothing and publishes nothing', async () => {
  const started = deferred<void>();
  const release = deferred<WatchResult>();
  const events: string[] = [];
  let aborted = false;
  const queue = watchQueue(
    {
      run(n, signal) {
        events.push('start ' + n);
        signal.addEventListener('abort', () => (aborted = true), { once: true });
        started.resolve();
        return release.promise;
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
  let closed = false;
  const done = queue.close().then(() => (closed = true));
  queue.change();
  await new Promise((resolve) => setTimeout(resolve, 10));
  expect(closed).toBe(false);
  expect(queue.busy()).toBe(true);
  release.resolve(result);
  await done;
  expect(queue.busy()).toBe(false);
  expect(aborted).toBe(false);
  expect(events).toEqual(['start 1']);
});

test('a forced stop aborts the active run and resolves after its cleanup', async () => {
  const started = deferred<void>();
  const events: string[] = [];
  const queue = watchQueue(
    {
      run(n, signal) {
        events.push('start ' + n);
        started.resolve();
        return new Promise<WatchResult>((accept) => {
          signal.addEventListener(
            'abort',
            () => {
              events.push('abort ' + n);
              // The cleanup of the run ends later than the abort.
              setTimeout(() => {
                events.push('clean ' + n);
                accept({ ...result, code: 137 });
              }, 5);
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
  await queue.stop();
  expect(events).toEqual(['start 1', 'abort 1', 'clean 1']);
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

test('a change lets the stale run finish and the next run starts after it ends', async () => {
  const log: string[] = [];
  const started = deferred<void>();
  const release = deferred<WatchResult>();
  const finished = deferred<void>();
  let running = 0;
  const queue = watchQueue(
    {
      async run(n, signal) {
        running += 1;
        log.push('start ' + n + ' with ' + running);
        signal.addEventListener('abort', () => log.push('abort ' + n));
        if (n === 1) started.resolve();
        const value = n === 1 ? await release.promise : result;
        log.push('end ' + n);
        running -= 1;
        return value;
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
    await new Promise((resolve) => setTimeout(resolve, 10));
    expect(log).toEqual(['start 1 with 1']);
    release.resolve({ ...result, code: 0 });
    await finished.promise;
    expect(log).toEqual([
      'start 1 with 1',
      'end 1',
      'discard 1',
      'start 2 with 1',
      'end 2',
      'publish 2 0',
    ]);
  } finally {
    await queue.close();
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
