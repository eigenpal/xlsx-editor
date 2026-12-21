// Controls of the release rules (`release.ts`) with fake owners, and of the bounded diagnostics
// (`failure.ts`): no browser, no port.

import { describe, expect, test } from 'bun:test';
import { caseLine, FAILURE_CODES, failureCode, RouteFailure, token } from './failure.ts';
import { listenOrClose, releaseAll, settleAll, withRelease } from './release.ts';
import { parseOptions } from './run.ts';

const fail = (message: string) => () => {
  throw new Error(message);
};

describe('releaseAll', () => {
  test('a failed release does not stop the later releases', async () => {
    const order: string[] = [];
    const errors = await releaseAll([
      () => order.push('watch'),
      fail('browser'),
      async () => {
        order.push('server');
      },
    ]);
    expect(order).toEqual(['watch', 'server']);
    expect(errors.map((e) => (e as Error).message)).toEqual(['browser']);
  });
});

describe('withRelease', () => {
  test('a pass releases every owner and returns the value', async () => {
    let released = 0;
    const value = await withRelease(
      async () => 7,
      () => [() => released++, () => released++]
    );
    expect(value).toBe(7);
    expect(released).toBe(2);
  });

  test('a failed release fails a pass, after the later releases', async () => {
    let released = 0;
    const run = withRelease(
      async () => 7,
      () => [fail('close'), () => released++]
    );
    await expect(run).rejects.toThrow('close');
    expect(released).toBe(1);
  });

  test('a failed work and a failed release reject together', async () => {
    let released = 0;
    const error = await withRelease(
      async () => {
        throw new Error('work');
      },
      () => [fail('close'), () => released++]
    ).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(AggregateError);
    expect((error as AggregateError).errors.map((e: Error) => e.message)).toEqual([
      'work',
      'close',
    ]);
    expect(released).toBe(1);
  });

  test('the releases are named after the work, so a late owner is released', async () => {
    let owner: { close(): void } | undefined;
    let closed = false;
    await withRelease(
      async () => {
        owner = { close: () => void (closed = true) };
      },
      () => [() => owner?.close()]
    );
    expect(closed).toBe(true);
  });
});

describe('listenOrClose', () => {
  const server = (listen: boolean, close: boolean) => {
    const counts = { closed: 0 };
    return {
      counts,
      listen: async () => {
        if (!listen) throw new Error('occupied');
      },
      close: async () => {
        counts.closed += 1;
        if (!close) throw new Error('close failed');
      },
    };
  };

  test('a listening server stays open', async () => {
    const s = server(true, true);
    expect(await listenOrClose(s)).toBe(s);
    expect(s.counts.closed).toBe(0);
  });

  test('a failed listen closes the server and keeps the listen error', async () => {
    const s = server(false, true);
    await expect(listenOrClose(s)).rejects.toThrow('occupied');
    expect(s.counts.closed).toBe(1);
  });

  test('a failed listen and a failed close reject together', async () => {
    const s = server(false, false);
    const error = await listenOrClose(s).catch((e: unknown) => e);
    expect((error as AggregateError).errors.map((e: Error) => e.message)).toEqual([
      'occupied',
      'close failed',
    ]);
    expect(s.counts.closed).toBe(1);
  });
});

describe('settleAll', () => {
  test('an early rejection waits for the other task to settle', async () => {
    let otherDone = false;
    const early = Promise.reject(new Error('react'));
    const late = (async () => {
      await Bun.sleep(20);
      otherDone = true;
      return 'vue';
    })();
    await expect(settleAll([early, late])).rejects.toThrow('react');
    expect(otherDone).toBe(true);
  });

  test('every value returns in order, and every error rejects', async () => {
    expect(await settleAll([Promise.resolve(1), Promise.resolve(2)])).toEqual([1, 2]);
    const error = await settleAll([
      Promise.reject(new Error('a')),
      Promise.reject(new Error('b')),
    ]).catch((e: unknown) => e);
    expect((error as AggregateError).errors.map((e: Error) => e.message)).toEqual(['a', 'b']);
  });
});

describe('bounded diagnostics', () => {
  const raw = 'test/private/location\nSAMPLE_WORKBOOK_TEXT';

  test('a raw error message never reaches a diagnostic line', () => {
    const line = caseLine('react', 'editable', 'route.bold.toolbar', failureCode(new Error(raw)));
    expect(line).toBe('react editable route.bold.toolbar: error unexpected');
    expect(line).not.toContain('\n');
  });

  test('each error class maps to a fixed code', () => {
    expect(failureCode(new RouteFailure('setup-refused', raw))).toBe('setup-refused');
    expect(failureCode(new AggregateError([new Error(raw)]))).toBe('several-failures');
    const timeout = new Error(raw);
    timeout.name = 'TimeoutError';
    expect(failureCode(timeout)).toBe('timeout');
    expect(failureCode(raw)).toBe('unexpected');
    for (const code of FAILURE_CODES) expect(token(code)).toBe(code);
  });

  test('a case ID that is not a token is not echoed', () => {
    expect(caseLine('vue', 'protected', raw, 'timeout')).toBe(
      'vue protected invalid: error timeout'
    );
    expect(token('refused:view-mode')).toBe('refused:view-mode');
    expect(token('a'.repeat(65))).toBe('invalid');
  });

  test('a rejected argument names no value from the command line', () => {
    for (const argv of [
      ['--private/path'],
      ['--adapter', 'private/path'],
      ['--state', 'private/path'],
      ['--json', '--json'],
    ]) {
      let error: unknown = null;
      try {
        parseOptions(argv);
      } catch (e) {
        error = e;
      }
      expect(error).toBeInstanceOf(RouteFailure);
      expect((error as Error).message).not.toContain('private');
      expect((error as Error).message).not.toContain('--json --json');
    }
  });
});
