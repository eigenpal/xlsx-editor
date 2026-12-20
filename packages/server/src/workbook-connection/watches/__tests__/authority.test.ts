/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Authority, channel and lifetime of the watch hub: the audit decision and the live grant at each
// request, read and delivery; revocation; replacement and removal; channels; shutdown, epoch
// change and disposal.
import { describe, expect, test } from 'bun:test';
import { createWatchHub } from '../hub';
import {
  A1_C3,
  ackAll,
  flush,
  HANDLE,
  ManualScheduler,
  num,
  pages,
  setup,
  TOKEN,
  watch,
} from './watch-harness';

const B2 = { sheet: 'Items', range: { top: 1, left: 1, bottom: 1, right: 1 } };

describe('the audit caller and the live grant', () => {
  test('both are checked fresh at the request, each read and each delivery', async () => {
    const s = setup();
    let n = 0;
    const grants: string[] = [];
    // A grant that the host renews: each read takes the one of that moment.
    const hub = createWatchHub({
      session: { handle: HANDLE, revision: 1 },
      access: s.facade,
      grant: () => {
        n += 1;
        const token = `${TOKEN}-${n}`;
        grants.push(token);
        return token;
      },
      audit: (check) => {
        s.audits.push(check);
        return 'allow';
      },
      sheetOrdinal: (name) => (name === 'Items' ? 0 : null),
      send: (m) => s.sent.push(m),
      scheduler: s.scheduler,
    });
    hub.channelUp();
    hub.receive(watch(1, A1_C3));
    await hub.settled();
    s.facade.revision = 2;
    hub.invalidate(2, { scope: 'ranges', ranges: [B2] });
    hub.receive({ kind: 'watch-ack', watchId: 1, version: 1, sequence: 0 });
    await hub.settled();
    expect(s.audits.map((a) => a.stage)).toEqual([
      'request',
      'read',
      'delivery',
      'delivery',
      'read',
      'delivery',
    ]);
    expect(s.audits.every((a) => a.watchId === 1)).toBe(true);
    // Each read used the grant of its own moment, never a kept one.
    expect(s.facade.tokens).toEqual([grants[1], grants[4]]);
    expect(grants).toHaveLength(6);
  });

  test('a refused request reads nothing; a lost decision denies the channel', async () => {
    const s = setup();
    s.audit = 'deny';
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(s.sent).toEqual([{ kind: 'watch-refused', channel: 1, watchId: 1, code: 'forbidden' }]);
    expect(s.facade.queries).toHaveLength(0);
    s.audit = 'revoked';
    s.hub.receive(watch(2, A1_C3));
    s.audit = 'allow';
    s.hub.receive(watch(3, A1_C3));
    await s.hub.settled();
    expect(s.sent.slice(1)).toEqual([{ kind: 'watch-denied', channel: 1, code: 'revoked' }]);
    expect(s.facade.queries).toHaveLength(0);
  });

  test('a decision lost at the read or at the delivery sends no data', async () => {
    for (const stage of ['read', 'delivery'] as const) {
      const s = setup();
      s.audit = (check) => (check.stage === stage ? 'expired' : 'allow');
      s.hub.receive(watch(1, A1_C3));
      await s.hub.settled();
      expect([stage, s.sent]).toEqual([
        stage,
        [{ kind: 'watch-denied', channel: 1, code: 'expired' }],
      ]);
      expect(s.facade.queries).toHaveLength(stage === 'read' ? 0 : 1);
    }
    // A throwing policy is a denial.
    const t = setup();
    t.audit = (check) => {
      if (check.stage === 'delivery') throw new Error('policy down');
      return 'allow';
    };
    t.hub.receive(watch(1, A1_C3));
    await t.hub.settled();
    expect(t.sent).toEqual([{ kind: 'watch-denied', channel: 1, code: 'unauthorized' }]);
  });

  test('a grant lost before a delivery sends no page and no stale notice', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    const from = s.sent.length;
    s.grant = null;
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'ranges', ranges: [B2] });
    await s.hub.settled();
    expect(s.sent.slice(from)).toEqual([
      { kind: 'watch-denied', channel: 1, code: 'unauthorized' },
    ]);
  });

  test('after a denial or a revocation nothing more is sent or read', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.hub.revoke('revoked');
    s.hub.revoke('expired');
    const reads = s.facade.queries.length;
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'workbook' });
    s.hub.result({ revision: 2, generation: 1, writerToken: 4 });
    s.hub.receive(watch(2, A1_C3));
    await s.hub.settled();
    expect(s.sent.filter((m) => m.kind === 'watch-denied')).toEqual([
      { kind: 'watch-denied', channel: 1, code: 'revoked' },
    ]);
    expect(s.sent.at(-1)!.kind).toBe('watch-denied');
    expect(s.facade.queries.length).toBe(reads);
    expect(s.hub.counters().denied).toBe(1);
  });
});

describe('replacement and removal', () => {
  test('a replacement removes the old watch and delivers the new one', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.hub.receive(watch(2, { top: 1, left: 0, bottom: 1, right: 0 }, { replaces: 1 }));
    await ackAll(s);
    expect(s.sent.slice(1).map((m) => m.kind)).toEqual(['watch-removed', 'watch-page']);
    expect(s.sent[1]).toEqual({ kind: 'watch-removed', channel: 1, watchId: 1 });
    // The old watch is gone: an edit that reaches it sends nothing for it.
    s.facade.revision = 2;
    s.hub.invalidate(2, {
      scope: 'ranges',
      ranges: [{ sheet: 'Items', range: { top: 0, left: 1, bottom: 0, right: 1 } }],
    });
    await ackAll(s);
    expect(s.sent).toHaveLength(3);
  });

  test('a refused replacement keeps the old watch', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.hub.receive(watch(2, { top: 0, left: 0, bottom: 99, right: 99 }, { replaces: 1 }));
    await s.hub.settled();
    expect(s.sent.at(-1)).toEqual({
      kind: 'watch-refused',
      channel: 1,
      watchId: 2,
      code: 'too-large',
    });
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'ranges', ranges: [B2] });
    await ackAll(s);
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ version: 2, revision: 2 });
  });

  test('a removal stops reads, timers and pages of the watch', async () => {
    const s = setup();
    s.facade.failures.push('busy');
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(s.scheduler.pending).toBe(1);
    s.hub.receive({ kind: 'unwatch', watchId: 1 });
    expect(s.scheduler.pending).toBe(0);
    s.scheduler.advance(1000);
    await s.hub.settled();
    expect(s.sent).toEqual([{ kind: 'watch-removed', channel: 1, watchId: 1 }]);
    s.hub.receive({ kind: 'unwatch', watchId: 1 });
    expect(s.hub.counters().lateMessages).toBe(1);
  });

  test('watch ids rise on a channel: a repeated or lower id is late', async () => {
    const s = setup();
    s.hub.receive(watch(5, A1_C3));
    s.hub.receive(watch(5, A1_C3));
    s.hub.receive(watch(3, A1_C3));
    await s.hub.settled();
    expect(pages(s.sent)).toHaveLength(1);
    expect(s.hub.counters().lateMessages).toBe(2);
  });
});

describe('channels and lifetime', () => {
  test('messages before the channel is up are late; a new channel starts empty', async () => {
    const scheduler = new ManualScheduler();
    const sent: unknown[] = [];
    const hub = createWatchHub({
      session: { handle: HANDLE, revision: 1 },
      access: { read: async () => ({ ok: false, failure: 'busy' }) },
      grant: () => TOKEN,
      audit: () => 'allow',
      sheetOrdinal: () => 0,
      send: (m) => sent.push(m),
      scheduler,
    });
    hub.receive(watch(1, A1_C3));
    expect(hub.counters().lateMessages).toBe(1);
    const s = setup();
    s.hub.receive(watch(4, A1_C3));
    await ackAll(s);
    s.hub.channelDown();
    s.hub.receive(watch(5, A1_C3));
    s.hub.channelUp();
    // Ids start again on the new channel, and its messages carry channel 2.
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    expect(pages(s.sent).map((p) => [p.channel, p.watchId])).toEqual([
      [1, 4],
      [2, 1],
    ]);
    // The old watch of channel 1 is gone.
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'workbook' });
    await ackAll(s);
    expect(s.sent.slice(2).every((m) => m.channel === 2 && 'watchId' in m && m.watchId === 1)).toBe(
      true
    );
  });

  test('a send fault drops the channel: nothing more is sent', async () => {
    const s = setup();
    s.failSend = true;
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    s.failSend = false;
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'workbook' });
    await s.hub.settled();
    expect(s.sent).toHaveLength(0);
    expect(s.hub.counters().sendFaults).toBe(1);
  });

  test('a shutdown or an epoch change cancels reads, timers and pages, and tells the client', async () => {
    for (const code of ['shutdown', 'epoch'] as const) {
      const s = setup();
      s.facade.failures.push('busy');
      s.hub.receive(watch(1, A1_C3));
      s.hub.receive(watch(2, { top: 0, left: 0, bottom: 0, right: 0 }));
      await flush();
      s.facade.hold = true;
      s.scheduler.advance(100);
      await flush();
      s.hub.close(code);
      expect(s.scheduler.pending).toBe(0);
      s.facade.release();
      s.scheduler.advance(10_000);
      await s.hub.settled();
      expect(s.sent.at(-1)).toEqual({ kind: 'watch-closed', channel: 1, code });
      const after = s.sent.length;
      s.hub.invalidate(2, { scope: 'workbook' });
      s.hub.receive(watch(3, A1_C3));
      s.hub.channelUp();
      await s.hub.settled();
      expect(s.sent.length).toBe(after);
    }
  });

  test('a disposal stops at once and sends nothing', async () => {
    const s = setup({ cells: [num(0, 0, 1)] });
    s.facade.hold = true;
    s.hub.receive(watch(1, A1_C3));
    await flush();
    s.hub.dispose();
    s.facade.release();
    await s.hub.settled();
    expect(s.sent).toHaveLength(0);
    expect(s.hub.counters().dropped).toBe(1);
  });

  test('options are checked when the hub is made', () => {
    const s = setup();
    const base = {
      session: { handle: HANDLE, revision: 1 },
      access: s.facade,
      grant: () => TOKEN,
      audit: () => 'allow' as const,
      sheetOrdinal: () => 0,
      send: () => {},
      scheduler: s.scheduler,
    };
    expect(() => createWatchHub({ ...base, session: { handle: HANDLE, revision: 0 } })).toThrow(
      TypeError
    );
    expect(() =>
      createWatchHub({ ...base, session: { handle: HANDLE, revision: 1, generation: 2 } })
    ).toThrow(TypeError);
    expect(() => createWatchHub({ ...base, audit: undefined as never })).toThrow(TypeError);
    expect(() => createWatchHub({ ...base, limits: { maxWatches: 99 } })).toThrow(RangeError);
  });
});
