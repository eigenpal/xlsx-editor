/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The Node.js stream adapter with the full transport profile (design section 6, "Transport").
// Two in-process byte streams stand in for worker stdio. No process starts.
import { describe, expect, test } from 'bun:test';
import { PassThrough } from 'node:stream';
import { InFlightBudget } from '../budget';
import { createManualClock, systemClock } from '../clock';
import { createTransportConnection } from '../connection';
import { type BodyRead, collectBody } from '../incoming';
import { TRANSPORT_PROFILE } from '../limits';
import { nodeStreamLink } from '../link';
import { bytes, text } from './harness';

function streams() {
  const toWorker = new PassThrough();
  const toSupervisor = new PassThrough();
  return {
    supervisor: nodeStreamLink(toSupervisor, toWorker),
    worker: nodeStreamLink(toWorker, toSupervisor),
    toWorker,
    toSupervisor,
  };
}

describe('nodeStreamLink', () => {
  test('carries a paged upload and reply with the profile limits', async () => {
    const links = streams();
    const budget = new InFlightBudget();
    const clock = systemClock();
    const limits = TRANSPORT_PROFILE;
    const upload = bytes(600 * 1024, 5);
    let peakPages = 0;
    const worker = createTransportConnection({
      role: 'responder',
      link: links.worker,
      limits,
      budget,
      clock,
      validateMetadata: ({ bytes: metadata }) => metadata.length <= 16,
      onRequest: async (request) => {
        let total = 0;
        let sum = 0;
        for (;;) {
          const read: BodyRead = await request.body.next();
          if (read.kind !== 'page') break;
          peakPages = Math.max(
            peakPages,
            worker.ok ? Math.ceil(worker.value.counters().bufferedBytes / (256 * 1024)) : 0
          );
          for (const value of read.page.bytes) sum = (sum + value) % 65_521;
          total += read.page.length;
          read.page.release();
        }
        const summary = new Uint8Array(8);
        new DataView(summary.buffer).setUint32(0, total);
        new DataView(summary.buffer).setUint32(4, sum);
        request.respond({ metadata: text('sum'), body: summary });
      },
    });
    const supervisor = createTransportConnection({
      role: 'initiator',
      link: links.supervisor,
      limits,
      budget,
      clock,
      validateMetadata: () => true,
    });
    if (!worker.ok || !supervisor.ok) throw new Error('refused');
    expect(budget.counters().reservedBytes).toBe(2 * 1_376_896);

    const sent = supervisor.value.request({
      channel: 'job',
      metadata: text('upload'),
      body: upload,
      ordinal: 7,
    });
    if (!sent.ok) throw new Error(sent.reason);
    const reply = await sent.value.reply;
    if (!reply.ok) throw new Error(reply.reason);
    const body = await collectBody(reply.value, 64);
    if (!body.ok) throw new Error(body.reason);
    let expected = 0;
    for (const value of upload) expected = (expected + value) % 65_521;
    const view = new DataView(body.bytes.buffer);
    expect(view.getUint32(0)).toBe(upload.length);
    expect(view.getUint32(4)).toBe(expected);
    const outcome = await sent.value.settled;
    expect(outcome).toMatchObject({ result: 'completed', requestPages: 3, ordinal: 7 });
    expect(peakPages).toBeLessThanOrEqual(TRANSPORT_PROFILE.channels.job.windowPages);
    expect(budget.counters().peakChargedBytes).toBeLessThanOrEqual(budget.counters().reservedBytes);

    supervisor.value.close();
    expect(await supervisor.value.closed).toMatchObject({ reason: 'local-close' });
    expect(await worker.value.closed).toMatchObject({ reason: 'peer-close' });
    expect(budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });

  test('refuses a stream in object mode', async () => {
    const objects = new PassThrough({ objectMode: true });
    const created = createTransportConnection({
      role: 'initiator',
      link: nodeStreamLink(objects, new PassThrough()),
      limits: TRANSPORT_PROFILE,
      budget: new InFlightBudget(),
      clock: createManualClock(),
      validateMetadata: () => true,
    });
    if (!created.ok) throw new Error(created.reason);
    expect(await created.value.closed).toMatchObject({ reason: 'link-error' });
  });

  test('a peer that exits closes the connection with link-ended', async () => {
    const links = streams();
    const created = createTransportConnection({
      role: 'initiator',
      link: links.supervisor,
      limits: TRANSPORT_PROFILE,
      budget: new InFlightBudget(),
      clock: createManualClock(),
      validateMetadata: () => true,
    });
    if (!created.ok) throw new Error(created.reason);
    links.toSupervisor.end();
    expect(await created.value.closed).toMatchObject({ reason: 'link-ended' });
  });
});
