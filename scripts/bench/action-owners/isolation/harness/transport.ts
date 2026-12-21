// Transport checks: the six stream listeners of `nodeStreamLink` and its inline `destroy`, the
// `destroy` of the in-memory link end, and the `close` of a connection. Streams are real
// `PassThrough` streams of this process. Every event is a real stream event: a write, an end, a
// destroy with or without an error, or a drain after a consumer reads.

import { PassThrough } from 'node:stream';
import { InFlightBudget } from '../../../../../packages/server/src/transport/budget.ts';
import { createManualClock } from '../../../../../packages/server/src/transport/clock.ts';
import { createTransportConnection } from '../../../../../packages/server/src/transport/connection.ts';
import { resolveTransportLimits } from '../../../../../packages/server/src/transport/limits.ts';
import {
  nodeStreamLink,
  type ByteLink,
  type ByteLinkHandlers,
} from '../../../../../packages/server/src/transport/link.ts';
import { createMemoryLinkPair } from '../../../../../packages/server/src/transport/memory-link.ts';
import { handlerCounts, inputDigest, Sink, turns, yn } from './common.ts';

type Key = 'linkData' | 'linkEnd' | 'linkReadError' | 'linkDrain' | 'linkWriteError' | 'linkClose';
export const LINK_KEYS: readonly Key[] = [
  'linkData',
  'linkEnd',
  'linkReadError',
  'linkDrain',
  'linkWriteError',
  'linkClose',
];

/** Which stream and event each listener ordinal registers (`sites.ts` binds the ordinal). */
const SOURCE: Record<Key, { side: 'readable' | 'writable'; event: string }> = {
  linkData: { side: 'readable', event: 'data' },
  linkEnd: { side: 'readable', event: 'end' },
  linkReadError: { side: 'readable', event: 'error' },
  linkDrain: { side: 'writable', event: 'drain' },
  linkWriteError: { side: 'writable', event: 'error' },
  linkClose: { side: 'writable', event: 'close' },
};

const PAYLOAD = Uint8Array.of(1, 2, 3, 4);
const DRAIN_BYTES = 16;
const WRITABLE_HWM = 8;

/** A link over two fresh streams. The writable side has a small high-water mark. */
export interface StreamRig {
  readonly readable: PassThrough;
  readonly writable: PassThrough;
  readonly link: ByteLink;
  readonly baseline: (key: Key) => number;
  readonly count: (key: Key) => number;
}

export type LinkFactory = (readable: PassThrough, writable: PassThrough) => ByteLink;

export function streamRig(make: LinkFactory = nodeStreamLink, objectMode = false): StreamRig {
  const readable = new PassThrough({ objectMode });
  const writable = new PassThrough({ highWaterMark: WRITABLE_HWM });
  const source = (key: Key) => (SOURCE[key].side === 'readable' ? readable : writable);
  const base = new Map<Key, number>();
  for (const key of LINK_KEYS) base.set(key, source(key).listenerCount(SOURCE[key].event));
  return {
    readable,
    writable,
    link: make(readable, writable),
    baseline: (key) => base.get(key) ?? 0,
    count: (key) => source(key).listenerCount(SOURCE[key].event),
  };
}

/** Make the source of `key` emit its event once, with real stream operations. */
async function trigger(rig: StreamRig, key: Key): Promise<void> {
  const { readable, writable, link } = rig;
  switch (key) {
    case 'linkData':
      readable.write(PAYLOAD);
      break;
    case 'linkEnd':
      readable.end();
      break;
    case 'linkReadError':
      readable.destroy(new Error('synthetic'));
      break;
    case 'linkDrain':
      if (link.write([new Uint8Array(DRAIN_BYTES)], () => undefined))
        throw new Error('no backpressure');
      writable.resume();
      break;
    case 'linkWriteError':
      writable.destroy(new Error('synthetic'));
      break;
    case 'linkClose':
      writable.destroy();
      break;
  }
  await turns(12);
}

const bytesCode = (bytes: number[]): string =>
  bytes.length === 0
    ? 'bytes-none'
    : bytes.length === PAYLOAD.length && bytes.every((b, i) => b === PAYLOAD[i])
      ? 'bytes-ok'
      : 'bytes-bad';

/** Active: one event reaches the handler once. Exported for the harness controls. */
export async function observeActive(key: Key, make: LinkFactory = nodeStreamLink): Promise<string> {
  const rig = streamRig(make);
  const h = handlerCounts();
  rig.link.start(h.handlers);
  const delta = rig.count(key) - rig.baseline(key);
  await trigger(rig, key);
  rig.link.destroy();
  return `${h.code()}.l${delta}.s0.${bytesCode(h.c.bytes)}`;
}

/**
 * Inactive: after `end` (detached), the same event reaches only a harness sink. For `drain`, the
 * link stops at the peer end, keeps its listeners, and ignores the drain.
 */
export async function observeInactive(
  key: Key,
  make: LinkFactory = nodeStreamLink
): Promise<string> {
  const rig = streamRig(make);
  const h = handlerCounts();
  rig.link.start(h.handlers);
  const { readable, writable } = rig;
  let sink = 0;
  const count = (): void => {
    sink++;
  };
  if (key === 'linkDrain') {
    readable.end();
    await turns(8);
    writable.on('drain', count);
    if (writable.write(new Uint8Array(DRAIN_BYTES))) throw new Error('no backpressure');
    writable.resume();
    await turns(12);
  } else {
    rig.link.end();
    await turns(4);
    const s = SOURCE[key];
    const stream = s.side === 'readable' ? readable : writable;
    if (key === 'linkEnd') readable.on('data', () => undefined);
    stream.on(s.event, count);
    if (key === 'linkData') readable.write(PAYLOAD);
    if (key === 'linkEnd') readable.end();
    if (key === 'linkReadError') readable.destroy(new Error('synthetic'));
    if (key === 'linkWriteError') writable.destroy(new Error('synthetic'));
    if (key === 'linkClose') writable.destroy();
    await turns(12);
  }
  // One sink listener of the harness is on the same stream and event.
  const delta = rig.count(key) - rig.baseline(key) - 1;
  rig.link.destroy();
  readable.destroy();
  writable.destroy();
  return `${h.code()}.l${delta}.s${sink}`;
}

/** Reopened: a fresh link on fresh streams, after the first link was destroyed. */
export async function observeReopened(
  key: Key,
  make: LinkFactory = nodeStreamLink
): Promise<string> {
  const first = streamRig(make);
  const h1 = handlerCounts();
  first.link.start(h1.handlers);
  first.link.destroy();
  await turns(4);
  const before = h1.c.data + h1.c.drain + h1.c.end + h1.c.error;
  const active = await observeActive(key, make);
  const after = h1.c.data + h1.c.drain + h1.c.end + h1.c.error;
  return `${active}.prior${after - before}`;
}

/** Disposed: after `destroy`, no listener of the link stays and both streams are destroyed. */
export async function observeDisposed(
  key: Key,
  make: LinkFactory = nodeStreamLink
): Promise<string> {
  const rig = streamRig(make);
  const h = handlerCounts();
  rig.link.start(h.handlers);
  rig.link.destroy();
  await turns(8);
  const delta = rig.count(key) - rig.baseline(key);
  let again = true;
  try {
    rig.link.destroy();
  } catch {
    again = false;
  }
  await turns(4);
  const destroyed = rig.readable.destroyed && rig.writable.destroyed;
  return `${h.code()}.l${delta}.destroyed-${yn(destroyed)}.again-${yn(again)}`;
}

/** Control of the real subject: object-mode streams are refused at start. */
export async function observeObjectMode(key: Key): Promise<string> {
  const rig = streamRig(nodeStreamLink, true);
  const h = handlerCounts();
  rig.link.start(h.handlers);
  const delta = rig.count(key) - rig.baseline(key);
  await turns(4);
  rig.link.destroy();
  return `${h.code()}.l${delta}.${delta === 0 && h.c.error === 1 ? 'refused' : 'attached'}`;
}

async function destroyRoute(sink: Sink): Promise<void> {
  const settings = `hwm-${WRITABLE_HWM}`;
  await sink.run(
    'isolation.stream-link.destroy.active',
    inputDigest('isolation.stream-link.destroy.active', settings),
    async () => {
      const rig = streamRig();
      const h = handlerCounts();
      rig.link.start(h.handlers);
      rig.link.destroy();
      await turns(8);
      let left = 0;
      for (const key of LINK_KEYS) left += rig.count(key) - rig.baseline(key);
      const destroyed = rig.readable.destroyed && rig.writable.destroyed;
      const write = rig.link.write([PAYLOAD], () => undefined);
      return `destroyed-${yn(destroyed)}.l${left}.${h.code()}.write-${write}`;
    }
  );
  await sink.run(
    'isolation.stream-link.destroy.disposed',
    inputDigest('isolation.stream-link.destroy.disposed', settings),
    async () => {
      const rig = streamRig();
      const h = handlerCounts();
      rig.link.start(h.handlers);
      rig.link.destroy();
      await turns(4);
      let noop = true;
      try {
        rig.link.destroy();
      } catch {
        noop = false;
      }
      await turns(4);
      return `noop-${yn(noop)}.${h.code()}`;
    }
  );
}

async function memoryEnd(sink: Sink): Promise<void> {
  const fixture = PAYLOAD;
  const run = (state: 'active' | 'disposed') => async () => {
    const pair = createMemoryLinkPair();
    const ha = handlerCounts();
    const hb = handlerCounts();
    pair.a.start(ha.handlers);
    pair.b.start(hb.handlers);
    pair.a.write([fixture], () => undefined);
    pair.a.destroy();
    pair.deliver();
    if (state === 'active') {
      const write = pair.a.write([fixture], () => undefined);
      return `peer-end${hb.c.end}.peer-data${hb.c.data}.write-${write}`;
    }
    const before = JSON.stringify(hb.c);
    pair.a.destroy();
    pair.deliver();
    const noop = JSON.stringify(hb.c) === before;
    return `peer-end${hb.c.end}.queue${pair.queuedBytes('b')}.noop-${yn(noop)}`;
  };
  for (const state of ['active', 'disposed'] as const) {
    const check = `isolation.memory-end.destroy.${state}`;
    await sink.run(check, inputDigest(check, fixture), run(state));
  }
}

const LIMITS = {
  maxPageBytes: 16,
  maxMetadataBytes: 32,
  maxOpenExchanges: 2,
  blockedReceiverMs: 1_000,
  cancelAckMs: 250,
  channels: {
    job: { pageBytes: 16, windowPages: 2, maxBodyBytes: 4_096 },
    edit: { pageBytes: 16, windowPages: 1, maxBodyBytes: 512 },
    diagnostic: { pageBytes: 8, windowPages: 1, maxBodyBytes: 256 },
  },
} as const;

async function connectionClose(sink: Sink): Promise<void> {
  const settings = JSON.stringify(LIMITS);
  const open = async () => {
    const limits = resolveTransportLimits(LIMITS);
    if (!limits.ok) throw new Error('limits');
    const clock = createManualClock();
    const budget = new InFlightBudget();
    const pair = createMemoryLinkPair();
    const common = { limits: limits.value, budget, clock, validateMetadata: () => true };
    const initiator = createTransportConnection({ ...common, role: 'initiator', link: pair.a });
    const responder = createTransportConnection({
      ...common,
      role: 'responder',
      link: pair.b,
      onRequest: () => undefined,
    });
    if (!initiator.ok || !responder.ok) throw new Error('refused');
    await pair.settle();
    if (initiator.value.state !== 'open' || responder.value.state !== 'open')
      throw new Error('not open');
    return { pair, budget, initiator: initiator.value, responder: responder.value };
  };
  await sink.run(
    'isolation.connection.close.active',
    inputDigest('isolation.connection.close.active', settings),
    async () => {
      const t = await open();
      t.initiator.close();
      await t.pair.settle();
      const local = await t.initiator.closed;
      const peer = await t.responder.closed;
      return `${t.initiator.state}.${local.reason}.${peer.reason}.budget${t.budget.counters().reservedBytes}`;
    }
  );
  await sink.run(
    'isolation.connection.close.disposed',
    inputDigest('isolation.connection.close.disposed', settings),
    async () => {
      const t = await open();
      t.initiator.close();
      await t.pair.settle();
      await t.initiator.closed;
      const before = JSON.stringify(t.initiator.counters());
      t.initiator.close();
      await t.pair.settle();
      const noop =
        JSON.stringify(t.initiator.counters()) === before && t.pair.queuedBytes('b') === 0;
      return `${t.initiator.state}.noop-${yn(noop)}.budget${t.budget.counters().reservedBytes}`;
    }
  );
}

const STATE_RUNS = {
  active: observeActive,
  inactive: observeInactive,
  reopened: observeReopened,
  disposed: observeDisposed,
} as const;

/** The core group: lifecycle routes of the transport. */
export async function transportCore(sink: Sink): Promise<void> {
  await destroyRoute(sink);
  await memoryEnd(sink);
  await connectionClose(sink);
}

/** The server group: the six listeners of `nodeStreamLink` in four states, and the controls. */
export async function transportServer(sink: Sink): Promise<void> {
  for (const key of LINK_KEYS) {
    for (const [state, observe] of Object.entries(STATE_RUNS)) {
      const check = `isolation.stream-link.${key}.${state}`;
      await sink.run(check, inputDigest(check, PAYLOAD, DRAIN_BYTES, WRITABLE_HWM), () =>
        observe(key)
      );
    }
    const check = `isolation.stream-link.${key}.object-mode.active`;
    await sink.run(check, inputDigest(check, 'object-mode'), () => observeObjectMode(key));
  }
}

/** A harness-only link that never removes its listeners: a fault for the controls. */
export const leakyLink: LinkFactory = (readable, writable) => {
  let handlers: ByteLinkHandlers | null = null;
  return {
    start(next) {
      handlers = next;
      readable.on('data', (c: Uint8Array) => handlers?.data(c));
      readable.on('end', () => handlers?.end());
      readable.on('error', () => handlers?.error());
      writable.on('drain', () => handlers?.drain());
      writable.on('error', () => handlers?.error());
      writable.on('close', () => handlers?.end());
    },
    write: (chunks) => chunks.every((c) => writable.write(c)),
    end: () => writable.end(),
    destroy: () => {
      writable.destroy();
      readable.destroy();
    },
  };
};
