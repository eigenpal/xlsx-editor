/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The command metadata schema, the limit resolution and the worker capsule on its own
// (server-workbook-calculation task 1.3, design section 6). Synthetic inputs only.
import { describe, expect, test } from 'bun:test';
import { getEventListeners } from 'node:events';
import { InFlightBudget } from '../../transport/budget';
import { createManualClock } from '../../transport/clock';
import { createTransportConnection } from '../../transport/connection';
import { createMemoryLinkPair } from '../../transport/memory-link';
import { startCapsule } from '../capsule';
import { COMMAND_KINDS } from '../codes';
import { capsuleRun } from '../capsule-payload';
import { resolveSupervisorLimits } from '../limits';
import {
  REPLY_METADATA_BYTES,
  REQUEST_METADATA_BYTES,
  decodeReply,
  decodeRequest,
  encodeReply,
  encodeRequest,
  validateCommandMetadata,
} from '../metadata';
import { TINY, bytes } from './fakes';

describe('command metadata', () => {
  test('a request round-trips with exact length and large ordinals', () => {
    const meta = {
      command: 'compute' as const,
      op: Number.MAX_SAFE_INTEGER,
      attempt: 3,
      revision: 2 ** 40 + 5,
      replyMaxBytes: 4096,
    };
    const encoded = encodeRequest(meta);
    expect(encoded?.length).toBe(REQUEST_METADATA_BYTES);
    expect(decodeRequest(encoded as Uint8Array)).toEqual(meta);
  });

  test('a malformed request is refused before any field is used', () => {
    const good = encodeRequest({
      command: 'echo',
      op: 1,
      attempt: 1,
      revision: 0,
      replyMaxBytes: 8,
    });
    if (good === undefined) throw new Error('encode');
    const cases: Uint8Array[] = [
      good.subarray(0, 27),
      new Uint8Array([...good, 0]),
      Uint8Array.from(good, (b, i) => (i === 0 ? 2 : b)),
      Uint8Array.from(good, (b, i) => (i === 1 ? COMMAND_KINDS.length + 1 : b)),
      Uint8Array.from(good, (b, i) => (i === 2 ? 1 : b)),
      Uint8Array.from(good, (b, i) => (i >= 4 && i < 12 ? 0 : b)),
      Uint8Array.from(good, (b, i) => (i >= 12 && i < 16 ? 0 : b)),
      Uint8Array.from(good, (b, i) => (i === 16 ? 0xff : b)),
    ];
    for (const bad of cases) expect(decodeRequest(bad)).toBeUndefined();
    expect(
      encodeRequest({ command: 'echo', op: 0, attempt: 1, revision: 0, replyMaxBytes: 8 })
    ).toBeUndefined();
    expect(
      encodeRequest({ command: 'echo', op: 1.5, attempt: 1, revision: 0, replyMaxBytes: 8 })
    ).toBeUndefined();
  });

  test('each command rides only its own channel, and the diagnostic channel takes none', () => {
    const echo = encodeRequest({
      command: 'echo',
      op: 1,
      attempt: 1,
      revision: 1,
      replyMaxBytes: 8,
    });
    const compute = encodeRequest({
      command: 'compute',
      op: 1,
      attempt: 1,
      revision: 1,
      replyMaxBytes: 0,
    });
    if (echo === undefined || compute === undefined) throw new Error('encode');
    expect(validateCommandMetadata({ channel: 'edit', direction: 'request', bytes: echo })).toBe(
      true
    );
    expect(validateCommandMetadata({ channel: 'job', direction: 'request', bytes: echo })).toBe(
      false
    );
    expect(validateCommandMetadata({ channel: 'job', direction: 'request', bytes: compute })).toBe(
      true
    );
    expect(
      validateCommandMetadata({ channel: 'diagnostic', direction: 'request', bytes: compute })
    ).toBe(false);
  });

  test('a reply names a reason exactly when it is not ok', () => {
    const ok = encodeReply({ status: 'ok', reason: 'none', revision: 4, replayBoundary: 2 });
    expect(ok?.length).toBe(REPLY_METADATA_BYTES);
    expect(decodeReply(ok as Uint8Array)).toEqual({
      status: 'ok',
      reason: 'none',
      revision: 4,
      replayBoundary: 2,
    });
    const mixed = Uint8Array.from(ok as Uint8Array, (b, i) => (i === 2 ? 1 : b));
    expect(decodeReply(mixed)).toBeUndefined();
    expect(
      encodeReply({ status: 'ok', reason: 'none', revision: 1, replayBoundary: 2 })
    ).toBeUndefined();
  });
});

describe('limits', () => {
  test('the design profile resolves and nothing can raise it', () => {
    expect(resolveSupervisorLimits().ok).toBe(true);
    expect(resolveSupervisorLimits({ supervisor: { computeBytes: 2 ** 40 } })).toEqual({
      ok: false,
      reason: 'options-invalid',
    });
    expect(resolveSupervisorLimits({ supervisor: { tickMs: 1 } })).toEqual({
      ok: false,
      reason: 'options-invalid',
    });
    expect(resolveSupervisorLimits({ supervisor: { unknown: 1 } as never })).toEqual({
      ok: false,
      reason: 'options-invalid',
    });
    expect(resolveSupervisorLimits({ admission: { workers: 3 } })).toEqual({
      ok: false,
      reason: 'admission-limits',
    });
  });

  test('owners that disagree are refused instead of clamped', () => {
    expect(resolveSupervisorLimits({ admission: { workers: 1 } })).toEqual({
      ok: false,
      reason: 'limits-inconsistent',
    });
    expect(
      resolveSupervisorLimits({ transport: { cancelAckMs: 250 }, admission: { cancelAckMs: 100 } })
    ).toEqual({
      ok: false,
      reason: 'limits-inconsistent',
    });
    expect(resolveSupervisorLimits(TINY).ok).toBe(true);
  });
});

describe('capsule', () => {
  function pair() {
    const limits = resolveSupervisorLimits(TINY);
    if (!limits.ok) throw new Error(limits.reason);
    const clock = createManualClock();
    const link = createMemoryLinkPair();
    const capsule = startCapsule({
      link: link.b,
      limits: limits.value.transport,
      clock,
      handlers: {},
    });
    if (!capsule.ok) throw new Error('capsule');
    const client = createTransportConnection({
      role: 'initiator',
      link: link.a,
      limits: limits.value.transport,
      budget: new InFlightBudget(),
      clock,
      validateMetadata: validateCommandMetadata,
    });
    if (!client.ok) throw new Error('client');
    return { link, capsule: capsule.value, client: client.value };
  }

  test('a request waits for its operation, and an absent handler refuses as unsupported', async () => {
    const { link, capsule, client } = pair();
    const metadata = encodeRequest({
      command: 'compute',
      op: 7,
      attempt: 1,
      revision: 1,
      replyMaxBytes: 0,
    });
    if (metadata === undefined) throw new Error('encode');
    const exchange = client.request({ channel: 'job', metadata });
    if (!exchange.ok) throw new Error('request');
    await link.settle();
    const op = capsule.operation({ job: 7, attempt: 1, signal: new AbortController().signal });
    await link.settle();
    const reply = await exchange.value.reply;
    if (!reply.ok) throw new Error('reply');
    expect(decodeReply(reply.value.metadata)).toMatchObject({
      status: 'refused',
      reason: 'unsupported',
    });
    reply.value.discard();
    await link.settle();
    expect(await op).toBe(1);
    expect(capsule.counters()).toMatchObject({ paired: 1, refused: 1 });
  });

  test('an echo above its reply bound is refused without a reply body', async () => {
    const { link, capsule, client } = pair();
    const metadata = encodeRequest({
      command: 'echo',
      op: 3,
      attempt: 1,
      revision: 1,
      replyMaxBytes: 4,
    });
    if (metadata === undefined) throw new Error('encode');
    const op = capsule.operation({ job: 3, attempt: 1, signal: new AbortController().signal });
    const exchange = client.request({ channel: 'edit', metadata, body: bytes(20) });
    if (!exchange.ok) throw new Error('request');
    await link.settle();
    const reply = await exchange.value.reply;
    if (!reply.ok) throw new Error('reply');
    expect(decodeReply(reply.value.metadata)).toMatchObject({
      status: 'refused',
      reason: 'too-large',
    });
    reply.value.discard();
    await link.settle();
    expect(await op).toBe(1);
  });

  test('an operation cancelled before its request arrives rejects and frees its slot', async () => {
    const { capsule } = pair();
    const abort = new AbortController();
    const op = capsule.operation({ job: 9, attempt: 1, signal: abort.signal });
    abort.abort();
    await expect(op).rejects.toThrow('cancelled');
    expect(capsule.counters().unpaired).toBe(1);
  });

  const held = (signal: AbortSignal) => getEventListeners(signal, 'abort').length;

  test('a paired operation keeps no listener on its signal after it ends', async () => {
    const { link, capsule, client } = pair();
    const abort = new AbortController();
    const metadata = encodeRequest({
      command: 'compute',
      op: 4,
      attempt: 1,
      revision: 1,
      replyMaxBytes: 0,
    });
    if (metadata === undefined) throw new Error('encode');
    const op = capsule.operation({ job: 4, attempt: 1, signal: abort.signal });
    expect(held(abort.signal)).toBe(1);
    const exchange = client.request({ channel: 'job', metadata });
    if (!exchange.ok) throw new Error('request');
    await link.settle();
    const reply = await exchange.value.reply;
    if (!reply.ok) throw new Error('reply');
    reply.value.discard();
    await link.settle();
    expect(await op).toBe(1);
    // Neither the waiting listener nor the run listener stays, and a late abort reaches nothing.
    expect(held(abort.signal)).toBe(0);
    abort.abort();
    expect(capsule.counters()).toMatchObject({ paired: 1, refused: 1, cancelled: 0 });
  });

  test('a handler signal does not abort after its run ended', async () => {
    const limits = resolveSupervisorLimits(TINY);
    if (!limits.ok) throw new Error(limits.reason);
    const clock = createManualClock();
    const link = createMemoryLinkPair();
    let handlerSignal: AbortSignal | null = null;
    const started = startCapsule({
      link: link.b,
      limits: limits.value.transport,
      clock,
      handlers: {
        compute: async ({ signal }) => {
          handlerSignal = signal;
        },
      },
    });
    if (!started.ok) throw new Error('capsule');
    const client = createTransportConnection({
      role: 'initiator',
      link: link.a,
      limits: limits.value.transport,
      budget: new InFlightBudget(),
      clock,
      validateMetadata: validateCommandMetadata,
    });
    if (!client.ok) throw new Error('client');
    const abort = new AbortController();
    const metadata = encodeRequest({
      command: 'compute',
      op: 5,
      attempt: 1,
      revision: 3,
      replyMaxBytes: 0,
    });
    if (metadata === undefined) throw new Error('encode');
    const op = started.value.operation({ job: 5, attempt: 1, signal: abort.signal });
    const exchange = client.value.request({ channel: 'job', metadata });
    if (!exchange.ok) throw new Error('request');
    await link.settle();
    const reply = await exchange.value.reply;
    if (!reply.ok) throw new Error('reply');
    reply.value.discard();
    await link.settle();
    expect(await op).toBe(0);
    abort.abort();
    expect((handlerSignal as AbortSignal | null)?.aborted).toBe(false);
    expect(held(abort.signal)).toBe(0);
  });

  test('close removes the listener of a waiting operation', async () => {
    const { capsule } = pair();
    const abort = new AbortController();
    const op = capsule.operation({ job: 6, attempt: 1, signal: abort.signal });
    expect(held(abort.signal)).toBe(1);
    capsule.close();
    await expect(op).rejects.toThrow('capsule closed');
    expect(held(abort.signal)).toBe(0);
  });

  test('the payload run removes its control listener when the transport ends', async () => {
    const link = createMemoryLinkPair();
    const control = new AbortController();
    const run = capsuleRun({})({
      job: 1,
      attempt: 1,
      mode: 0,
      signal: control.signal,
      phase: () => undefined,
      link: link.b,
      operations: () => true,
      resident: true,
    });
    await link.settle();
    expect(held(control.signal)).toBe(1);
    link.sever();
    expect(await run).toBe(0);
    expect(held(control.signal)).toBe(0);
  });
});
