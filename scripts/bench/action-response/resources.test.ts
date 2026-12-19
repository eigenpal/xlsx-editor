// Tests of the cleanup stack: a failed or hanging release never stops the others.

import { expect, test } from 'bun:test';
import { Resources } from './resources.ts';
import { registerBrowserProcess } from './session.ts';

test('a failed or stalled browser close records the failure and stops only a live process', async () => {
  for (const reason of ['threw', 'timed-out', 'exited'] as const) {
    const r = new Resources();
    const stopped: number[] = [];
    const child = { pid: 13, exitCode: null as number | null, signalCode: null };
    registerBrowserProcess(
      r,
      {
        process: () => child,
        async close() {
          if (reason === 'timed-out') return new Promise<void>(() => {});
          if (reason === 'threw') throw new Error('close failed');
          child.exitCode = 0;
        },
      },
      async (pid) => {
        stopped.push(pid);
      }
    );
    const failures = await r.releaseAll(20);
    expect(failures).toEqual(reason === 'exited' ? [] : [{ owner: 'browser-process', reason }]);
    expect(stopped).toEqual(reason === 'exited' ? [] : [13]);
  }
});

test('every owner is released newest first, also after one throws', async () => {
  const order: string[] = [];
  const r = new Resources();
  r.add('server', () => order.push('server'));
  r.add('browser', () => {
    order.push('browser');
    throw new Error('closed twice');
  });
  r.add('folder', async () => order.push('folder'));
  expect(await r.releaseAll()).toEqual([{ owner: 'browser', reason: 'threw' }]);
  expect(order).toEqual(['folder', 'browser', 'server']);
  expect(r.open).toEqual([]);
});

test('a hanging release times out and the next release still runs', async () => {
  const r = new Resources();
  let released = false;
  r.add('first', () => (released = true));
  r.add('hang', () => new Promise(() => undefined));
  expect(await r.releaseAll(20)).toEqual([{ owner: 'hang', reason: 'timed-out' }]);
  expect(released).toBe(true);
});

test('a registration after release is refused, so it cannot leak unseen', async () => {
  const r = new Resources();
  await r.releaseAll();
  expect(() => r.add('late', () => undefined)).toThrow('would leak');
});

test('a failed scope releases every owner and keeps the first reason', async () => {
  const { withResources, StepError, RunStopped, step } = await import('./resources.ts');
  const released: string[] = [];
  const error = await withResources(async (r) => {
    r.add('server', () => released.push('server'));
    r.add('broken', () => {
      throw new Error('teardown');
    });
    await step('build-failed', () => {
      throw new Error('/private/path tool output');
    });
  }).catch((e: unknown) => e);
  expect(error).toBeInstanceOf(RunStopped);
  expect((error as InstanceType<typeof RunStopped>).reason).toBe('build-failed');
  expect((error as InstanceType<typeof RunStopped>).failures).toEqual([
    { owner: 'broken', reason: 'threw' },
  ]);
  expect((error as Error).message).not.toContain('private');
  expect(released).toEqual(['server']);
  expect(new StepError('serve-failed').message).toBe('serve-failed');
});
