// The page server of the calibration closes on a failed start: a listen that rejects, or a server
// with no local address, never leaves a server open. A failed close keeps the start failure. The
// test uses a local stand-in, without changing the server module for other tests.

import { describe, expect, test } from 'bun:test';
import { listenForCalibration } from './session.ts';
import { CleanupError, failureCode } from './calibration.ts';

let fault: 'listen' | 'missing' | 'missing-and-close' | 'none' = 'none';
const counts = { starts: 0, stops: 0 };
function startPageServer() {
  return listenForCalibration({
    async listen() {
      counts.starts += 1;
      if (fault === 'listen') throw new Error('listen rejected at /private/path');
    },
    async close() {
      counts.stops += 1;
      if (fault === 'missing-and-close') throw new Error('close rejected');
    },
    get resolvedUrls() {
      return { local: fault === 'none' ? ['http://127.0.0.1:5310/'] : [] };
    },
  });
}

async function start(trial: typeof fault): Promise<unknown> {
  fault = trial;
  counts.starts = 0;
  counts.stops = 0;
  return startPageServer().then(
    () => null,
    (error: unknown) => error
  );
}

describe('startPageServer', () => {
  test('closes the server when its listen rejects', async () => {
    const error = await start('listen');
    expect(failureCode(error)).toBe('page-unavailable');
    expect(counts).toEqual({ starts: 1, stops: 1 });
  });

  test('closes the server when it has no local address', async () => {
    const error = await start('missing');
    expect(failureCode(error)).toBe('page-unavailable');
    expect(counts).toEqual({ starts: 1, stops: 1 });
  });

  test('a failed close keeps the start failure as its prior failure', async () => {
    const error = await start('missing-and-close');
    expect(error).toBeInstanceOf(CleanupError);
    expect((error as InstanceType<typeof CleanupError>).prior).toBe('page-unavailable');
    expect(counts).toEqual({ starts: 1, stops: 1 });
  });

  test('a started server stays open for its caller', async () => {
    fault = 'none';
    counts.starts = 0;
    counts.stops = 0;
    const { base } = await startPageServer();
    expect(base).toBe('http://127.0.0.1:5310/');
    expect(counts).toEqual({ starts: 1, stops: 0 });
  });
});
