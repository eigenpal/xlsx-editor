/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The loopback host in memory for the transport tests (server task 5.1): `createConnectedHost`
// with request and response objects of the test, the bridge test facade (`harness.ts`) and a
// manual clock, and a `fetch` that hands each browser request to that host. No listener, no
// socket and no worker.
import { createHash } from 'node:crypto';
import { EventEmitter } from 'node:events';
import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  FakeAccess,
  HANDLE,
  ManualScheduler,
  TOKEN,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import {
  createConnectedHost,
  type ConnectedHost,
  type ConnectedHostSession,
  type ConnectedWatchOptions,
} from '../host-server';
import type { LoopbackLimits } from '../protocol';

export const SOURCE = new TextEncoder().encode('synthetic workbook bytes');
export const DIGEST = createHash('sha256').update(SOURCE).digest('hex');
export const ORIGIN = 'http://127.0.0.1:5348';
export const AUTHORITY = '127.0.0.1:55555';

export const flush = async (rounds = 64) => {
  for (let i = 0; i < rounds; i += 1) await null;
};

export class FakeRequest extends EventEmitter {
  constructor(
    readonly method: string,
    readonly url: string,
    readonly headers: Record<string, string | number>
  ) {
    super();
  }
  resume() {
    return this;
  }
}

export class FakeResponse extends EventEmitter {
  destroyed = false;
  headersSent = false;
  ended = false;
  status = 0;
  headers: Record<string, string | number> = {};
  data: Uint8Array[] = [];
  writeHead(status: number, headers: Record<string, string | number>) {
    this.headersSent = true;
    this.status = status;
    this.headers = headers;
    return this;
  }
  write(chunk: Uint8Array) {
    this.data.push(Uint8Array.from(chunk));
    return true;
  }
  /** A response closes as soon as it ends, as a socket can. */
  end(chunk?: Uint8Array) {
    if (chunk) this.write(chunk);
    this.ended = true;
    this.emit('finish');
    this.emit('close');
    return this;
  }
  destroy() {
    if (this.destroyed) return this;
    this.destroyed = true;
    this.emit('close');
    return this;
  }
  text() {
    return Buffer.concat(this.data).toString('utf8');
  }
  json() {
    return JSON.parse(this.text()) as Record<string, unknown>;
  }
}

/**
 * A loopback host of one session in memory, with the test's limits and clock. `watches` enables
 * the watch channel; `grant` replaces the fixed session grant; `session` replaces fields of the
 * fake session, for a test with a session of the real facade.
 */
export function memoryHost(
  limits?: Partial<LoopbackLimits>,
  options: {
    watches?: ConnectedWatchOptions;
    grant?: () => string | null;
    session?: Partial<ConnectedHostSession>;
  } = {}
) {
  const timers = new ManualScheduler();
  const access = new FakeAccess();
  let detaches = 0;
  const edits = {
    read: access.read.bind(access),
    write: access.write.bind(access),
    calculate: async () => ({ ok: false, failure: 'unsupported' }),
    save: async () => ({ ok: false, failure: 'busy', stage: 'admission' }),
  } as unknown as ConnectedHostSession['edits'];
  const host: ConnectedHost = createConnectedHost({
    host: {
      edits,
      handle: HANDLE as unknown as ConnectedHostSession['handle'],
      revision: 1,
      summary: { sheets: 1, calcMode: 'manual' } as unknown as ConnectedHostSession['summary'],
      sheets: ['Items'],
      grant: options.grant ?? (() => TOKEN),
      sourceSha256: DIGEST,
      ...options.session,
    },
    ...(options.watches !== undefined ? { watches: options.watches } : {}),
    pristine: SOURCE,
    allowedOrigin: ORIGIN,
    authority: AUTHORITY,
    limits,
    timers,
    onDetach: () => (detaches += 1),
  });
  let secret = '';

  /** One request of the test, answered after the host's microtasks. */
  async function request(method: string, url: string, body: unknown = {}) {
    const bytes = Buffer.from(JSON.stringify(body));
    const req = new FakeRequest(method, url, {
      host: AUTHORITY,
      origin: ORIGIN,
      'x-connection-secret': secret,
      'content-type': 'application/json',
      'content-length': bytes.byteLength,
    });
    const res = new FakeResponse();
    host.handle(req as unknown as IncomingMessage, res as unknown as ServerResponse);
    req.emit('data', bytes);
    req.emit('end');
    await flush();
    return res;
  }

  /** A `fetch` of the browser transport that this host answers. */
  const fetch = (async (input: RequestInfo | URL, init: RequestInit = {}) => {
    const u = new URL(String(input));
    const signal = init.signal;
    if (signal?.aborted) throw new Error('aborted');
    const bytes = Buffer.from(typeof init.body === 'string' ? init.body : '');
    const req = new FakeRequest(init.method ?? 'GET', u.pathname + u.search, {
      host: AUTHORITY,
      origin: ORIGIN,
      'content-length': bytes.byteLength,
      ...(init.headers as Record<string, string>),
    });
    const res = new FakeResponse();
    const answer = Promise.withResolvers<Response>();
    const abort = () => res.destroy();
    signal?.addEventListener('abort', abort);
    res.on('finish', () => {
      signal?.removeEventListener('abort', abort);
      answer.resolve(
        new Response(Buffer.concat(res.data), {
          status: res.status,
          headers: res.headers as Record<string, string>,
        })
      );
    });
    res.on('close', () => {
      signal?.removeEventListener('abort', abort);
      if (!res.ended) answer.reject(new Error('closed'));
    });
    host.handle(req as unknown as IncomingMessage, res as unknown as ServerResponse);
    req.emit('data', bytes);
    req.emit('end');
    return answer.promise;
  }) as typeof globalThis.fetch;

  return {
    host,
    timers,
    access,
    request,
    fetch,
    detaches: () => detaches,
    async attach() {
      const res = await request('POST', '/attach');
      secret = String(res.json().secret);
      return res;
    },
    async channel() {
      return Number((await request('POST', '/channel')).json().channel);
    },
    async watchChannel() {
      return Number((await request('POST', '/watch-channel')).json().channel);
    },
  };
}
