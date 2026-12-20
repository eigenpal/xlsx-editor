/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The `calculate` operation of the worker capsule (server tasks 3.7 and 8.3, design section 6).
// Synthetic handlers over an in-memory link only: no worker, no engine.
import { describe, expect, test } from 'bun:test';
import { InFlightBudget } from '../../transport/budget';
import { createManualClock } from '../../transport/clock';
import { createTransportConnection } from '../../transport/connection';
import { collectBody } from '../../transport/incoming';
import { createMemoryLinkPair } from '../../transport/memory-link';
import {
  CALCULATION_REPLY_BYTES,
  decodeCalculationReply,
  encodeCalculationReply,
} from '../../workbook-wire/calculation-reply';
import { type CapsuleHandlers, startCapsule } from '../capsule';
import { COMMAND_KINDS } from '../codes';
import { resolveSupervisorLimits } from '../limits';
import { COMMAND_CHANNEL, decodeReply, encodeRequest, validateCommandMetadata } from '../metadata';
import { TINY, bytes } from './fakes';

const REPLY = {
  ok: true,
  revision: 6,
  resultSequence: 2,
  generation: '0f'.repeat(16),
  writerToken: 4,
  contentDigest: 'cd'.repeat(32),
  run: 'full',
  counts: {
    current: 3,
    errors: 1,
    unsupported: 1,
    missing: 0,
    participants: 0,
    evaluations: 4,
    passes: 1,
    steps: 12,
    visits: 20,
    invalidated: 4,
    reused: 0,
    held: 0,
  },
  diagnostic: 'unsupported-formula',
} as const;

function pair(handlers: CapsuleHandlers) {
  const limits = resolveSupervisorLimits(TINY);
  if (!limits.ok) throw new Error(limits.reason);
  const clock = createManualClock();
  const link = createMemoryLinkPair();
  const capsule = startCapsule({ link: link.b, limits: limits.value.transport, clock, handlers });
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

async function run(
  handlers: CapsuleHandlers,
  body: Uint8Array,
  replyMaxBytes = CALCULATION_REPLY_BYTES
) {
  const { link, capsule, client } = pair(handlers);
  const metadata = encodeRequest({
    command: 'calculate',
    op: 11,
    attempt: 1,
    revision: 6,
    replyMaxBytes,
  });
  if (metadata === undefined) throw new Error('encode');
  // A failed operation rejects at once; its message names the end.
  const op = capsule
    .operation({ job: 11, attempt: 1, signal: new AbortController().signal })
    .catch((error: unknown) => (error as Error).message);
  const exchange = client.request({ channel: 'job', metadata, body });
  if (!exchange.ok) throw new Error(exchange.reason);
  await link.settle();
  const reply = await exchange.value.reply;
  if (!reply.ok) throw new Error(reply.reason);
  const meta = decodeReply(reply.value.metadata);
  const read = collectBody(reply.value, CALCULATION_REPLY_BYTES);
  await link.settle();
  const collected = await read;
  await link.settle();
  return {
    meta,
    body: collected.ok ? collected.bytes : null,
    end: await op,
    counters: capsule.counters(),
  };
}

describe('capsule calculate', () => {
  test('the kind is appended, so every earlier numeric tag keeps its value', () => {
    expect(COMMAND_KINDS).toEqual([
      'echo',
      'compute',
      'checkpoint',
      'restore',
      'open',
      'view',
      'write',
      'confirm',
      'save',
      'calculate',
    ]);
    expect(COMMAND_CHANNEL.calculate).toBe('job');
    const metadata = encodeRequest({
      command: 'calculate',
      op: 1,
      attempt: 1,
      revision: 2,
      replyMaxBytes: CALCULATION_REPLY_BYTES,
    });
    if (metadata === undefined) throw new Error('encode');
    expect(metadata[1]).toBe(COMMAND_KINDS.length);
    expect(validateCommandMetadata({ channel: 'job', direction: 'request', bytes: metadata })).toBe(
      true
    );
    expect(
      validateCommandMetadata({ channel: 'edit', direction: 'request', bytes: metadata })
    ).toBe(false);
  });

  test('the handler gets the revision, the body and the reply bound, and its reply arrives', async () => {
    const seen: { revision: number; limitBytes: number; body: number[] }[] = [];
    const encoded = encodeCalculationReply(REPLY);
    if (encoded === null) throw new Error('encode');
    const result = await run(
      {
        calculate: async ({ revision, body, limitBytes }) => {
          const read = await collectBody(body, 64);
          seen.push({ revision, limitBytes, body: read.ok ? Array.from(read.bytes) : [] });
          return { ok: true, bytes: encoded };
        },
      },
      bytes(24, 5)
    );
    expect(seen).toEqual([
      { revision: 6, limitBytes: CALCULATION_REPLY_BYTES, body: Array.from(bytes(24, 5)) },
    ]);
    expect(result.meta).toMatchObject({ status: 'ok', reason: 'none', revision: 6 });
    expect(decodeCalculationReply(result.body)).toEqual(REPLY);
    expect(result.end).toBe(0);
  });

  test('an absent handler refuses as unsupported, and other kinds do not reach calculate', async () => {
    let calls = 0;
    const absent = await run({}, bytes(8));
    expect(absent.meta).toMatchObject({ status: 'refused', reason: 'unsupported' });
    expect(absent.end).toBe(1);
    const other = await run(
      {
        write: () => {
          calls += 1;
          return { ok: false, reason: 'invalid' };
        },
      },
      bytes(8)
    );
    expect(other.meta).toMatchObject({ status: 'refused', reason: 'unsupported' });
    expect(calls).toBe(0);
  });

  test('a body fault and a reply past its bound are refused without a reply body', async () => {
    const invalid = await run({ calculate: () => ({ ok: false, reason: 'invalid' }) }, bytes(8));
    expect(invalid.meta).toMatchObject({ status: 'refused', reason: 'invalid' });
    const large = await run({ calculate: () => ({ ok: false, reason: 'too-large' }) }, bytes(8));
    expect(large.meta).toMatchObject({ status: 'refused', reason: 'too-large' });
    const past = await run(
      { calculate: () => ({ ok: true, bytes: new Uint8Array(CALCULATION_REPLY_BYTES) }) },
      bytes(8),
      CALCULATION_REPLY_BYTES - 1
    );
    expect(past.meta).toMatchObject({ status: 'refused', reason: 'too-large' });
    expect(past.end).toBe(1);
  });

  test('a handler that throws fails the operation', async () => {
    const thrown = await run(
      {
        calculate: () => {
          throw new Error('synthetic');
        },
      },
      bytes(8)
    );
    expect(thrown.meta).toMatchObject({ status: 'failed', reason: 'handler-failed' });
    expect(thrown.end).toBe('failed');
  });
});
