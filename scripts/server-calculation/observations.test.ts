import { expect, test } from 'bun:test';
import type { CgroupFs } from '../../packages/server/src/isolation/cgroup';
import { createObserver, liveObserverSource } from './observations';

const work = '/sys/fs/cgroup/abc.slice/abc-work.slice';
const slice = work + '/abc-work-w3.slice';
const scope = slice + '/docker-' + 'a'.repeat(64) + '.scope';

function groups(missing = '', different = '') {
  const paths: string[] = [];
  const fs: CgroupFs = {
    async read(path) {
      paths.push(path);
      if (path === missing) return { kind: 'missing' };
      const dir = path.slice(0, path.lastIndexOf('/'));
      const counts: Record<string, string> = {
        'memory.max': path === different ? '456' : '1024',
        'memory.swap.max': '0',
        'cpu.max': '100000 100000',
        'pids.max': '64',
        'memory.current': dir === slice ? '250' : '240',
        'memory.peak': dir === slice ? '500' : '450',
        'cpu.stat':
          'usage_usec ' +
          (dir === slice ? 80 : 70) +
          '\nuser_usec 60\nsystem_usec 10\nnr_periods 1\nnr_throttled 0',
        'pids.current': dir === slice ? '6' : '5',
      };
      const text = counts[path.slice(path.lastIndexOf('/') + 1)];
      return text === undefined ? { kind: 'missing' } : { kind: 'text', text };
    },
    async write() {
      throw new Error('read only');
    },
    async exists() {
      return true;
    },
  };
  return { source: liveObserverSource('abc', work, fs)!, paths };
}

test('outside usage reads the same worker slice as the operation boundaries', async () => {
  const { source, paths } = groups();
  expect(await source.usage(scope)).toMatchObject({
    memoryPeakBytes: 500,
    memoryCurrentBytes: 250,
    cpuUsageMicros: 80,
  });
  expect(await source.pidsCurrent(scope)).toBe(6);
  expect(paths.every((p) => p.startsWith(slice + '/') && !p.startsWith(scope + '/'))).toBe(true);
  expect(await source.limits(scope)).toMatchObject({ memoryMaxBytes: 1024, pidsMax: 64 });
  expect(paths).toContain(scope + '/memory.max');
  expect(paths).toContain(slice + '/memory.max');
});

test('both limits must agree and missing counts stay unreadable', async () => {
  for (const dir of [scope, slice]) {
    expect((await groups(dir + '/memory.max').source.limits(scope)).memoryMaxBytes).toBeNull();
    expect((await groups('', dir + '/memory.max').source.limits(scope)).memoryMaxBytes).toBeNull();
  }
  expect((await groups(slice + '/memory.peak').source.usage(scope)).memoryPeakBytes).toBeNull();
});

test('a different namespace, slice or scope is not a worker of this run', async () => {
  const { source, paths } = groups();
  for (const other of [
    work,
    slice,
    scope.replace('abc-work-w3', 'abcd-work-w3'),
    scope.replace('w3.slice', 'w0.slice'),
    scope + '/sub',
    scope.slice(0, -1),
  ]) {
    expect((await source.usage(other)).memoryPeakBytes).toBeNull();
    expect((await source.limits(other)).pidsMax).toBeNull();
    expect(await source.pidsCurrent(other)).toBeNull();
  }
  expect(paths).toEqual([]);
});

test('a second scope in the old slice cannot stand for a recovery', async () => {
  const { source } = groups();
  const first = scope.replace('w3.slice', 'w1.slice');
  const second = first.replace('a'.repeat(64), 'b'.repeat(64));
  for (const [ids, expected] of [
    [
      [1, 2, 2],
      [1, 2, 2],
    ],
    [
      [1, 1, 1],
      [1, null, null],
    ],
    [
      [1, 3, 3],
      [1, null, null],
    ],
    [
      [2, 1, 1],
      [null, null, null],
    ],
    [
      [1, 2, 3],
      [1, 2, 3], // All numbers are real. The case plan rejects a third launch.
    ],
  ] as const) {
    let i = 0;
    const obs = createObserver(
      {
        ...source,
        workerGroups: async () => [
          (i === 0 ? first : second).replace('w1.slice', 'w' + ids[i++]! + '.slice'),
        ],
      },
      () => i,
      3,
      ['open', 'next', 'end']
    );
    for (const label of ['open', 'next', 'end']) await obs.sample(label);
    expect(obs.samples.map((s) => s.groupNumber)).toEqual([...expected]);
  }
});
