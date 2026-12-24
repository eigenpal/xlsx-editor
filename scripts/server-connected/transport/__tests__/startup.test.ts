/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The start of the loopback host (server task 5.1): `serveConnectedHost` with a server object of
// the test, so that nothing listens. A refused option before `listen` opens nothing; a refusal
// after it closes the server before the start rejects.
import { describe, expect, test } from 'bun:test';
import { EventEmitter } from 'node:events';
import {
  FakeAccess,
  HANDLE,
  ManualScheduler,
  TOKEN,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import {
  serveConnectedHost,
  type ConnectedHostSession,
  type ConnectedListener,
  type ConnectedServerOptions,
} from '../host-server';
import { DIGEST, ORIGIN, SOURCE } from './memory';

/** A server that records `listen` and `close`, and whose `address` the test sets. */
function fakeServer(address: { port: number } | null = { port: 55555 }) {
  const seen = { listens: 0, closes: 0, handler: null as unknown };
  const make = (handler: unknown) => {
    seen.handler = handler;
    const server = new EventEmitter() as EventEmitter & Record<string, unknown>;
    server.listen = (_options: unknown, ready: () => void) => {
      seen.listens += 1;
      ready();
      return server;
    };
    server.address = () => address;
    server.close = (done?: () => void) => {
      seen.closes += 1;
      done?.();
      return server;
    };
    return server as unknown as ConnectedListener;
  };
  return { seen, make };
}

function options(
  o: { sheets?: number; calcMode?: unknown; limits?: ConnectedServerOptions['limits'] } = {}
) {
  const access = new FakeAccess();
  const edits = {
    read: access.read.bind(access),
    write: access.write.bind(access),
    calculate: async () => ({ ok: false, failure: 'unsupported' }),
    save: async () => ({ ok: false, failure: 'busy', stage: 'admission' }),
  } as unknown as ConnectedHostSession['edits'];
  return {
    host: {
      edits,
      handle: HANDLE as unknown as ConnectedHostSession['handle'],
      revision: 1,
      summary: {
        sheets: o.sheets ?? 1,
        calcMode: o.calcMode === undefined ? 'manual' : o.calcMode,
      } as unknown as ConnectedHostSession['summary'],
      sheets: ['Items'],
      grant: () => TOKEN,
      sourceSha256: DIGEST,
    },
    pristine: SOURCE,
    allowedOrigin: ORIGIN,
    limits: o.limits,
    timers: new ManualScheduler(),
  } satisfies ConnectedServerOptions;
}

const reason = (p: Promise<unknown>) =>
  p.then(
    () => 'started',
    (error: Error) => error.message
  );

describe('the start of the loopback host', () => {
  test('a limit that the wire refuses opens nothing', async () => {
    for (const limits of [{ maxReplyBytes: 8 }, { maxBodyBytes: 0 }, { pollMs: 1e12 }]) {
      const s = fakeServer();
      expect(await reason(serveConnectedHost(options({ limits }), s.make))).not.toBe('started');
      expect(s.seen).toMatchObject({ listens: 0, closes: 0 });
    }
  });

  test('a summary that the bridge refuses after listen closes the server', async () => {
    const s = fakeServer();
    expect(await reason(serveConnectedHost(options({ sheets: 2 }), s.make))).not.toBe('started');
    expect(s.seen).toMatchObject({ listens: 1, closes: 1 });
  });

  test('a summary without one supported calculation mode opens nothing', async () => {
    const s = fakeServer();
    expect(await reason(serveConnectedHost(options({ calcMode: null }), s.make))).toBe(
      'connected calculation mode'
    );
    expect(s.seen).toMatchObject({ listens: 0, closes: 0 });
    // A mode that no decoder gives reaches the bridge, which refuses it.
    expect(await reason(serveConnectedHost(options({ calcMode: 'automatic' }), s.make))).toBe(
      'connection mode'
    );
    expect(s.seen).toMatchObject({ listens: 1, closes: 1 });
  });

  test('a listener without a port address closes the server', async () => {
    const s = fakeServer(null);
    expect(await reason(serveConnectedHost(options(), s.make))).toBe('connected address');
    expect(s.seen).toMatchObject({ listens: 1, closes: 1 });
  });

  test('the control: a start listens once and a close stops it once', async () => {
    const s = fakeServer();
    const server = await serveConnectedHost(options(), s.make);
    expect(server.url).toBe('http://127.0.0.1:55555');
    expect(server.port).toBe(55555);
    expect(s.seen).toMatchObject({ listens: 1, closes: 0 });
    await server.close();
    await server.close();
    expect(s.seen).toMatchObject({ listens: 1, closes: 1 });
  });
});
