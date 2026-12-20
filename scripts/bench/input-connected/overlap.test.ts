// Additional session checks at the same mounted boundary. The executor advances only on a flush.
// The hold, the dropped response and the grant all belong to the synthetic test session.
import { test, expect } from 'bun:test';
import {
  type EditorConnection,
  connectEditor,
  connectedResultsOf,
} from '../../../packages/core/src/editor/connected-editor';
import { hostMessage } from '../../../packages/core/src/editor/connection/validate';
import type { PageMessage } from '../../../packages/core/src/editor/connection/types';
import { ActionHarness } from '../action-cases/harness';
import { session } from './session';

async function mounted(
  run: (
    s: Awaited<ReturnType<typeof session>>,
    h: ActionHarness,
    conn: EditorConnection,
    until: (ready: () => boolean) => Promise<void>
  ) => Promise<void>,
  limits?: Parameters<typeof session>[1],
  delay?: { first?: PageMessage }
) {
  const s = await session('sparse', limits);
  const until = async (ready: () => boolean) => {
    for (let i = 0; i < 32; i++) {
      await s.host.exec.flush();
      if (ready()) return;
    }
    throw Error('missing delivery');
  };
  try {
    const h = await ActionHarness.create();
    try {
      await h.warm();
      await h.open(s.workbook);
      const binding = connectEditor(h.editor, {
        scheduler: s.timers,
        followViewport: true,
        transport: s.wire,
      });
      if (!binding.ok) throw Error('binding');
      const conn = binding.connection;
      await s.wire.open(
        delay
          ? {
              channelUp: () => conn.channelUp(),
              channelDown: () => conn.channelDown(),
              receive(raw) {
                const message = hostMessage(raw);
                if (message?.kind === 'page' && message.runId === 1 && !delay.first)
                  delay.first = message;
                else conn.receive(raw);
              },
            }
          : conn
      );
      h.paint();
      await until(() => conn.state().connection.view === 'current');
      await run(s, h, conn, until);
    } finally {
      await h.close();
    }
  } finally {
    await s.close();
  }
  expect(s.transfer.pending).toBe(0);
  expect(s.transfer.held).toBe(0);
}

const quantity = { row: 1, col: 1 };
for (const command of ['edit', 'undo', 'edit with a lost reply'] as const)
  test(command + ' during a held calculation preempts it once', async () => {
    await mounted(async (s, h, conn, until) => {
      const current = (revision: number) =>
        connectedResultsOf(h.editor)?.current === true && conn.state().mirrorRevision === revision;
      expect(conn.calculate().ok).toBe(true);
      await until(() => current(1));
      h.commit(quantity, '4');
      await until(
        () => conn.state().mirrorRevision === 2 && conn.state().connection.view === 'current'
      );
      expect(conn.calculate().ok).toBe(true);
      await until(() => s.phase.waiting && conn.state().connection.calculation === 'calculating');
      if (command === 'undo') expect(h.editor.undo().ok).toBe(true);
      else h.commit(quantity, '6');
      await until(() => s.host.events.some((e) => e.kind === 'preempted'));
      expect(s.phase.waiting).toBe(true);
      expect(conn.state().pending).toHaveLength(1);
      expect(conn.calculate()).toEqual({ ok: false, code: 'pending-input' });
      s.transfer.dropNext = command === 'edit with a lost reply';
      s.resume();
      if (command === 'edit with a lost reply') {
        await until(() => s.wire.state() === 'reopening');
        expect(conn.state().mirrorRevision).toBe(2);
        expect(conn.state().pending).toHaveLength(1);
        expect(conn.calculate()).toEqual({ ok: false, code: 'offline' });
        expect(connectedResultsOf(h.editor)?.current).not.toBe(true);
        s.timers.advance(250);
      }
      await until(
        () => conn.state().mirrorRevision === 3 && conn.state().connection.view === 'current'
      );
      expect(conn.state().connection.calculation).toBe('stale');
      expect(conn.calculate().ok).toBe(true);
      await until(() => current(3));
      h.paint();
      expect(h.host.querySelector('[data-cell="D4"]')?.textContent).toBe(
        command === 'undo' ? '31' : '51'
      );
      expect(s.host.events.filter((e) => e.kind === 'preempted')).toHaveLength(1);
      expect(s.phase).toMatchObject({
        attempts: 3,
        cancelled: 1,
        publications: 2,
        revision: 3,
        faults: 0,
      });
      expect(s.host.workers[0].counters()).toMatchObject({ writes: 2, confirms: 2, duplicates: 0 });
    });
  });

test('one lost receipt and an offline edit settle in order after the next hello', async () => {
  await mounted(async (s, h, conn, until) => {
    s.transfer.dropNext = true;
    h.commit(quantity, '4');
    await until(() => s.wire.state() === 'reopening');
    expect(s.host.workers[0].counters()).toMatchObject({ writes: 1, confirms: 1 });
    h.commit(quantity, '6');
    expect(conn.state().pending.map((m) => m.state)).toEqual(['in-flight', 'queued']);
    expect(conn.state().mirrorRevision).toBe(1);
    expect(conn.calculate()).toEqual({ ok: false, code: 'offline' });
    s.timers.advance(250);
    await until(
      () => conn.state().mirrorRevision === 3 && conn.state().connection.view === 'current'
    );
    expect(conn.state()).toMatchObject({ pending: [], unconfirmed: [], mirror: 'in-step' });
    expect(s.host.workers[0].counters()).toMatchObject({ writes: 2, confirms: 2, duplicates: 0 });
    expect(h.contentAt(quantity)).toBe('6');
    expect(s.counters()).toMatchObject({ channels: 2, channelsClosed: 1 });
    expect(s.phase.attempts).toBe(0);
  });
});

test('loss of the grant keeps the proposed edit with the client', async () => {
  await mounted(async (s, h, conn, until) => {
    expect(s.revoke()).toBe(true);
    h.commit(quantity, '4');
    await until(() => conn.state().connection.phase === 'unauthorized');
    expect(conn.state().connection.error).toBe('revoked');
    expect(conn.state().pending).toHaveLength(1);
    expect(h.contentAt(quantity)).toBe('2');
    expect(h.editor.enterValue('6', quantity).ok).toBe(false);
    expect(s.host.workers[0].counters()).toMatchObject({ writes: 0, confirms: 0 });
  });
});

test('a formula error reaches the connected grid and its dependent', async () => {
  await mounted(async (s, h, conn, until) => {
    h.commit({ row: 1, col: 3 }, '=1/0');
    await until(
      () => conn.state().mirrorRevision === 2 && conn.state().connection.view === 'current'
    );
    expect(s.phase.attempts).toBe(0);
    expect(conn.calculate().ok).toBe(true);
    await until(() => connectedResultsOf(h.editor)?.current === true);
    h.paint();
    expect(s.phase).toMatchObject({
      attempts: 1,
      errors: 2,
      publications: 1,
      revision: 2,
      faults: 0,
    });
    for (const ref of ['D2', 'D4']) {
      const cell = h.host.querySelector('[data-cell="' + ref + '"]');
      expect(cell?.textContent).toBe('#DIV/0!');
      expect(cell?.getAttribute('data-stale')).toBeNull();
    }
  });
});

test('repeating a calculation reuses the result and all three cell values', async () => {
  await mounted(async (s, h, conn, until) => {
    for (const runId of [1, 2]) {
      if (runId === 2) s.resume();
      expect(conn.calculate().ok).toBe(true);
      await until(() => {
        const results = connectedResultsOf(h.editor);
        return results?.runId === runId && results.current;
      });
      h.paint();
      expect(h.host.querySelector('[data-cell="D4"]')?.textContent).toBe('31');
      expect(s.phase).toMatchObject({
        attempts: runId,
        deliveries: runId,
        publications: 1,
        evaluations: 3,
        reused: runId === 1 ? 0 : 3,
        revision: 1,
        sequence: 1,
        warmRebuilds: 0,
        faults: 0,
      });
    }
  });
});

test('a slow reader recovers the published result after one bounded overflow', async () => {
  await mounted(
    async (s, h, conn, until) => {
      const gate = Promise.withResolvers<void>();
      s.transfer.holdNext = gate.promise;
      try {
        expect(conn.calculate().ok).toBe(true);
        await until(() => s.counters().overflows === 1);
        expect(s.transfer.holdNext).toBeNull();
        expect(s.phase).toMatchObject({ attempts: 1, publications: 1 });
        expect(connectedResultsOf(h.editor)?.current).not.toBe(true);
      } finally {
        gate.resolve();
      }
      await until(() => s.wire.state() === 'reopening');
      expect(conn.calculate()).toEqual({ ok: false, code: 'offline' });
      s.timers.advance(250);
      await until(() => connectedResultsOf(h.editor)?.current === true);
      h.paint();
      expect(h.host.querySelector('[data-cell="D4"]')?.textContent).toBe('31');
      expect(s.counters()).toMatchObject({ channels: 2, channelsClosed: 1, overflows: 1 });
      expect(s.phase).toMatchObject({ attempts: 1, publications: 1, evaluations: 3 });
    },
    { maxOutboxMessages: 2 }
  );
});

test('a late page of the same revision cannot replace a newer run or revive a closed view', async () => {
  const delay: { first?: PageMessage } = {};
  await mounted(
    async (s, h, conn, until) => {
      expect(conn.calculate().ok).toBe(true);
      await until(() => !!delay.first);
      expect(delay.first).toMatchObject({ revision: 1, runId: 1 });
      s.resume();
      expect(conn.calculate().ok).toBe(true);
      await until(() => connectedResultsOf(h.editor)?.runId === 2);
      const saved = connectedResultsOf(h.editor)!;
      expect(saved).toMatchObject({ current: true, revision: 1 });
      let notifications = 0;
      const stop = conn.subscribe(() => notifications++);
      try {
        const sends = s.counters().sends;
        conn.receive(delay.first);
        await s.host.exec.flush();
        expect(connectedResultsOf(h.editor)?.identity).toBe(saved.identity);
        expect(notifications).toBe(0);
        expect(s.counters().sends).toBe(sends);
        conn.disconnect();
        const after = notifications;
        conn.receive(delay.first);
        await s.host.exec.flush();
        expect(connectedResultsOf(h.editor)).toBeNull();
        expect(notifications).toBe(after);
        expect(s.phase).toMatchObject({ attempts: 2, evaluations: 3, publications: 1 });
      } finally {
        stop();
      }
    },
    undefined,
    delay
  );
});

test('a revoked grant cannot release a calculation', async () => {
  await mounted(async (s, h, conn, until) => {
    expect(conn.calculate().ok).toBe(true);
    await until(() => connectedResultsOf(h.editor)?.current === true);
    h.commit(quantity, '4');
    await until(
      () => conn.state().mirrorRevision === 2 && conn.state().connection.view === 'current'
    );
    expect(conn.calculate().ok).toBe(true);
    await until(() => s.phase.waiting);
    expect(s.revoke()).toBe(true);
    s.resume();
    await until(
      () =>
        !s.phase.waiting &&
        (conn.state().connection.phase === 'unauthorized' ||
          conn.state().connection.calculation === 'failed')
    );
    h.paint();

    expect(conn.state().connection.phase).toBe('unauthorized');
    expect(connectedResultsOf(h.editor)?.current).not.toBe(true);
    expect(conn.calculate().ok).toBe(false);
    await s.host.exec.flush();
    expect(s.phase.publications).toBe(1);
  });
});

test('closing a session releases transport holds and ignores later deliveries over 100 cycles', async () => {
  for (let cycle = 0; cycle < 100; cycle++) {
    const gate = Promise.withResolvers<void>();
    const delay: { first?: PageMessage } = {};
    const polling = cycle % 2 === 0;
    try {
      await mounted(
        async (s, h, conn, until) => {
          let calls = 0;
          const stop = conn.subscribe(() => calls++);
          try {
            if (polling) s.transfer.holdNext = gate.promise;
            expect(conn.calculate().ok).toBe(true);
            await until(() => (polling ? s.transfer.held === 1 : delay.first !== undefined));
            expect(connectedResultsOf(h.editor)?.current).not.toBe(true);
            expect(s.transfer.held).toBe(polling ? 1 : 0);
            conn.disconnect();
            const before = calls;
            await Promise.all([s.close(), s.close()]);
            // Closing the transport must release the reply before the test releases its handle.
            expect(s.transfer.held).toBe(0);
            const sent = s.counters().sends;
            if (polling) gate.resolve();
            else conn.receive(delay.first);
            await s.host.exec.flush();
            expect(calls).toBe(before);
            expect(s.counters().sends).toBe(sent);
            expect(connectedResultsOf(h.editor)).toBeNull();
            expect(
              s.host.events.filter((e) => e.kind === 'worker-retired' && e.cleanup === 'verified')
            ).toHaveLength(1);
          } finally {
            stop();
          }
        },
        undefined,
        polling ? undefined : delay
      );
    } finally {
      gate.resolve();
    }
  }
}, 60000);
