/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Planned discards of a sound writer worker (server design, sections 2 and 6). After a verified
// prepare, a host that denies or aborts the commit check, or a journal that refuses the record for
// capacity, leaves an unwanted private edit on the worker. The supervisor stops that worker as a
// planned discard: no loss, no quarantine, the active storage stays, and the next open recovers
// the durable revision. Real losses (a crash during the stop, an uncertain journal write) still
// count, and repeated losses at one revision still quarantine. Trusted in-process fakes only.
import { describe, expect, test } from 'bun:test';
import type { SupervisorEvent } from '../telemetry';
import type { FakeWorker } from './fakes';
import { cellsOf, editCommand, writerBook, writerHost } from './writer-host';

type Host = ReturnType<typeof writerHost>;

/** A host with B2 = 7 durable at revision 2, and a command builder for that generation. */
async function atRevision2(options: Parameters<typeof writerHost>[0] = {}) {
  const host = writerHost(options);
  const open = await host.open(writerBook());
  if (!open.ok || open.value.writerGeneration === undefined) throw new Error('open');
  const generation = open.value.writerGeneration;
  const edit = (requestId: number, baseRevision: number, value: number | string) =>
    editCommand({ generation, requestId, baseRevision, cells: [['B2', value]] });
  const first = await host.write(edit(1, 1, 7), generation);
  expect(first).toMatchObject({
    ok: true,
    answer: { kind: 'committed' },
    summary: { revision: 2 },
  });
  return { host, generation, edit };
}

function tally(host: Host) {
  const c = host.supervisor.counters();
  const retired = host.events.filter(
    (e): e is Extract<SupervisorEvent, { kind: 'worker-retired' }> => e.kind === 'worker-retired'
  );
  return {
    discards: c.residency.workerDiscards,
    losses: c.residency.workerLosses,
    admissionLosses: c.admission.events.workerLosses,
    retiredDiscard: c.supervisor.retires.discard,
    retiredLost: c.supervisor.retires.lost,
    causes: retired.map((e) => e.cause),
  };
}

/** Reopens after a stop and expects recovery of revision 2 with B2 = 7. */
async function expectRecovered(host: Host, generation: string) {
  await host.advance(100);
  const back = await host.open();
  expect(back).toMatchObject({
    ok: true,
    value: { mode: 'recover', writerGeneration: generation, workbook: { revision: 2 } },
  });
  expect(cellsOf((await host.view(2)).page)).toEqual({ A1: 1, B2: 7 });
}

/** The newest worker crashes right after its `n`th operation begins. */
function crashAtBegin(worker: FakeWorker, n: number) {
  const begin = worker.begin.bind(worker);
  let count = 0;
  worker.begin = async (request) => {
    const scope = await begin(request);
    if (++count === n) worker.crash();
    return scope;
  };
}

describe('a planned discard after a verified prepare is not a worker loss', () => {
  for (const mode of ['deny', 'abort', 'throw'] as const) {
    test(`a commit check at one revision, three attempts with outcome ${mode}`, async () => {
      const { host, generation, edit } = await atRevision2();
      try {
        for (let i = 0; i < 3; i++) {
          const stop = new AbortController();
          const checkCommit = () => {
            if (mode === 'abort') stop.abort();
            if (mode === 'throw') throw new Error('check failed');
            return mode !== 'deny';
          };
          const out = await host.write(edit(2, 2, 9 + i), generation, {
            signal: stop.signal,
            checkCommit,
          });
          expect(out).toEqual({ ok: false, reason: 'aborted' });
          await expectRecovered(host, generation);
        }
        expect(tally(host)).toEqual({
          discards: 3,
          losses: 0,
          admissionLosses: 0,
          retiredDiscard: 3,
          retiredLost: 0,
          causes: ['discard', 'discard', 'discard'],
        });
        // Nothing of the discarded edits is durable: request 2 is still free at revision 2.
        expect(await host.write(edit(2, 2, 13), generation)).toMatchObject({
          ok: true,
          answer: { kind: 'committed', receipt: { revision: 3 } },
          summary: { revision: 3 },
        });
      } finally {
        await host.settle(host.supervisor.close());
      }
    });
  }

  test('a record that the journal refuses for its size is a write-capacity discard', async () => {
    const { host, generation, edit } = await atRevision2();
    try {
      for (let i = 0; i < 3; i++) {
        // The journal payload cap of these limits is 936 bytes: this record is larger.
        const out = await host.write(edit(2, 2, 'x'.repeat(800)), generation);
        expect(out).toEqual({ ok: false, reason: 'write-capacity', revision: 2 });
        await expectRecovered(host, generation);
      }
      expect(tally(host)).toMatchObject({ discards: 3, losses: 0, retiredDiscard: 3 });
      expect(await host.write(edit(2, 2, 'short'), generation)).toMatchObject({
        ok: true,
        summary: { revision: 3 },
      });
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
});

describe('real losses still count and quarantine', () => {
  test('a crash during a planned stop is a loss; two at one revision quarantine', async () => {
    const { host, generation, edit } = await atRevision2();
    try {
      for (let i = 0; i < 2; i++) {
        const worker = host.exec.workers.at(-1)!;
        worker.close = async () => {
          worker.crash();
          return worker.outcome;
        };
        const out = await host.write(edit(2, 2, 9), generation, { checkCommit: () => false });
        expect(out).toEqual({ ok: false, reason: 'aborted' });
        if (i === 0) await expectRecovered(host, generation);
      }
      await host.advance(100);
      expect(await host.open()).toEqual({
        ok: false,
        reason: 'residency',
        residency: 'quarantined',
      });
      expect(tally(host)).toMatchObject({ discards: 0, losses: 2, retiredDiscard: 0 });
      expect(tally(host).causes).toEqual(['lost', 'lost']);
    } finally {
      await host.settle(host.supervisor.close());
    }
  });

  test('a planned stop that leaves its cleanup unverified is a loss', async () => {
    const { host, generation, edit } = await atRevision2({
      scripts: [{ cleanup: 'group-remains' }],
    });
    try {
      const out = await host.write(edit(2, 2, 9), generation, { checkCommit: () => false });
      expect(out).toEqual({ ok: false, reason: 'aborted' });
      await host.advance(100);
      expect(tally(host)).toMatchObject({ discards: 0, losses: 1, retiredDiscard: 0 });
      expect(tally(host).causes).toEqual(['lost']);
    } finally {
      await host.settle(host.supervisor.close());
    }
  });

  test('two uncertain journal writes at one revision quarantine', async () => {
    const { host, generation, edit } = await atRevision2();
    try {
      for (let i = 0; i < 2; i++) {
        host.store.failNextSync = true;
        expect(await host.write(edit(2, 2, 9), generation)).toEqual({
          ok: false,
          reason: 'uncertain',
        });
        if (i === 0) await expectRecovered(host, generation);
      }
      await host.advance(100);
      expect(await host.open()).toMatchObject({ ok: false, residency: 'quarantined' });
      expect(tally(host)).toMatchObject({ discards: 0, losses: 2, retiredDiscard: 0 });
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
});

describe('a loss during confirmation counts at the durable revision', () => {
  for (const priorLoss of [false, true]) {
    test(`recovers the confirmed revision${priorLoss ? ' after a loss at the revision before' : ''}`, async () => {
      const host = writerHost();
      try {
        const open = await host.open(writerBook());
        if (!open.ok || open.value.writerGeneration === undefined) throw new Error('open');
        const generation = open.value.writerGeneration;
        if (priorLoss) {
          host.exec.workers[0]!.crash();
          await host.advance(100);
          expect(await host.open()).toMatchObject({
            ok: true,
            value: { workbook: { revision: 1 } },
          });
        }
        // Operation 1 is the prepare, operation 2 the confirmation.
        crashAtBegin(host.exec.workers.at(-1)!, 2);
        const command = editCommand({
          generation,
          requestId: 1,
          baseRevision: 1,
          cells: [['A1', 8]],
        });
        expect(await host.write(command, generation)).toEqual({ ok: false, reason: 'uncertain' });
        await host.advance(100);
        expect(await host.open()).toMatchObject({
          ok: true,
          value: { mode: 'recover', workbook: { revision: 2 } },
        });
        expect(await host.write(command, generation)).toMatchObject({
          ok: true,
          answer: { kind: 'duplicate', receipt: { revision: 2 } },
          summary: { revision: 2 },
        });
        expect(cellsOf((await host.view(2)).page)).toEqual({ A1: 8, B2: 2 });
        expect(tally(host)).toMatchObject({ losses: priorLoss ? 2 : 1, discards: 0 });
      } finally {
        await host.settle(host.supervisor.close());
      }
    });
  }

  test('a second loss at the confirmed revision still quarantines', async () => {
    const host = writerHost();
    try {
      const open = await host.open(writerBook());
      if (!open.ok || open.value.writerGeneration === undefined) throw new Error('open');
      const generation = open.value.writerGeneration;
      crashAtBegin(host.exec.workers[0]!, 2);
      const command = editCommand({
        generation,
        requestId: 1,
        baseRevision: 1,
        cells: [['A1', 8]],
      });
      expect(await host.write(command, generation)).toEqual({ ok: false, reason: 'uncertain' });
      await host.advance(100);
      expect(await host.open()).toMatchObject({ ok: true, value: { workbook: { revision: 2 } } });
      host.exec.workers.at(-1)!.crash();
      await host.advance(100);
      expect(await host.open()).toEqual({
        ok: false,
        reason: 'residency',
        residency: 'quarantined',
      });
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
});

describe('a worker that exits while opening a recovered revision', () => {
  for (const previous of ['older', 'same'] as const) {
    test(`counts a second loss only for the same revision, after a loss at the ${previous} revision`, async () => {
      const host = writerHost();
      try {
        const open = await host.open(writerBook());
        if (!open.ok || !open.value.writerGeneration) throw new Error('open');
        const generation = open.value.writerGeneration;
        const edit = (requestId: number) =>
          editCommand({
            generation,
            requestId,
            baseRevision: requestId,
            cells: [['B2', requestId + 6]],
          });
        if (previous === 'older') {
          host.exec.workers.at(-1)!.crash();
          await host.advance(100);
          expect(await host.open()).toMatchObject({
            ok: true,
            value: { workbook: { revision: 1 } },
          });
        }
        expect(await host.write(edit(1), generation)).toMatchObject({
          ok: true,
          summary: { revision: 2 },
        });
        if (previous === 'older') {
          expect(await host.write(edit(2), generation, { checkCommit: () => false })).toEqual({
            ok: false,
            reason: 'aborted',
          });
        } else host.exec.workers.at(-1)!.crash();
        await host.advance(100);
        const start = host.exec.startResident.bind(host.exec);
        let once = true;
        host.exec.startResident = (input) => {
          const worker = start(input);
          if (worker.ok && once) {
            once = false;
            crashAtBegin(host.exec.workers.at(-1)!, 1);
          }
          return worker;
        };
        expect(await host.open()).toMatchObject({
          ok: false,
          reason: 'residency',
          residency: 'worker-lost',
        });
        if (previous === 'older') await expectRecovered(host, generation);
        else {
          await host.advance(100);
          expect(await host.open()).toMatchObject({ ok: false, residency: 'quarantined' });
        }
      } finally {
        await host.settle(host.supervisor.close());
      }
    });
  }
});

describe('the host sees only the open summary', () => {
  test('no open counts after open, commit, duplicate, reopen, refusal or recovery', async () => {
    const { host, generation, edit } = await atRevision2();
    try {
      const summaries: object[] = [];
      const reopenedResident = await host.open();
      if (!reopenedResident.ok) throw new Error('reopen');
      expect(reopenedResident.value.mode).toBe('resident');
      summaries.push(reopenedResident.value.workbook!);
      const committed = await host.write(edit(2, 2, 3), generation);
      const duplicate = await host.write(edit(2, 2, 3), generation);
      const refused = await host.write(edit(3, 1, 4), generation);
      for (const r of [committed, duplicate, refused]) {
        if (!r.ok) throw new Error(r.reason);
        summaries.push(r.summary);
      }
      expect([committed, duplicate, refused].map((r) => r.ok && r.answer.kind)).toEqual([
        'committed',
        'duplicate',
        'refused',
      ]);
      await host.write(edit(3, 3, 5), generation, { checkCommit: () => false });
      await host.advance(100);
      const recovered = await host.open();
      if (!recovered.ok) throw new Error('recover');
      expect(recovered.value.mode).toBe('recover');
      summaries.push(recovered.value.workbook!);
      expect(summaries.map((s) => Object.hasOwn(s, 'work'))).toEqual([
        false,
        false,
        false,
        false,
        false,
      ]);
      expect(summaries.every((s) => Object.isFrozen(s))).toBe(true);
      // Control: the counts still reach supervisor telemetry.
      const opened = host.events.filter((e) => e.kind === 'workbook-opened');
      expect(opened.length).toBe(2);
      expect(opened.every((e) => 'work' in e && typeof e.work === 'object')).toBe(true);
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
});
