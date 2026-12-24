/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Connected read from a host grant through the real transport and store. The executor double
// gives the capsule its in-memory links and a small storage region. No process starts here.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { fixture } from '../../authority/__tests__/support';
import { memoryReading, sampleMark } from '../../supervisor/supervisor-types';
import { harness, tinyWith, type WorkerScript } from '../../supervisor/__tests__/fakes';
import { workbookHandlers } from '../../workbook/handlers';
import { snapshotReader } from '../../workbook/snapshot-reader';
import type { ViewQuery, ViewPage } from '../../workbook/protocol';
import { attachWorkbookReads } from '../supervised-reads';
import type { AccessResult } from '../types';

const manual = readFileSync(
  join(import.meta.dir, '../../../../../fixtures/items/items-manual.xlsx')
);
const query = (maxCells = 4, after: ViewQuery['after'] = null): ViewQuery => ({
  revision: 1,
  generation: 0,
  area: { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 },
  sheet: 0,
  maxCells,
  after,
});

function accepted<T>(outcome: AccessResult<T>): T {
  if (!outcome.ok) throw new Error(outcome.failure);
  return outcome.value;
}

function read(page: ViewPage) {
  if (!page.ok) throw new Error(page.refusal);
  return page;
}

function start(
  maxPageBytes = 512,
  refuseOnce = false,
  cpuMicros?: number,
  measureWorkbookOpen = false,
  loseOnOpen: false | 'always' | 'after-first' = false
) {
  const limits = tinyWith({
    idleStorageBytes: 4096,
    idleWorkerTimeoutMs: 10000,
    idleRetentionMs: 12000,
  });
  let refuse = refuseOnce;
  const f = fixture();
  const token = f.grant(f.a, {});
  const h = harness(
    () => {
      const handlers = workbookHandlers(snapshotReader, { maxInputBytes: 4096, maxPageBytes });
      if (!loseOnOpen) return handlers;
      return {
        ...handlers,
        open: async (context) => {
          if (loseOnOpen === 'always' || h.exec.workers.length > 1) h.exec.workers.at(-1)!.crash();
          return handlers.open!(context);
        },
      };
    },
    {
      sessionFormat: 'workbook',
      measureWorkbookOpen,
      ...(cpuMicros
        ? {
            limits: {
              ...limits,
              admission: { jobCpuMicros: cpuMicros },
              supervisor: { ...limits.supervisor, maintenanceCpuMicros: 100000 },
            },
          }
        : {}),
      handoff: async () => {
        if (refuse) {
          refuse = false;
          return { kind: 'refused' };
        }
        return { kind: 'handed-off' };
      },
    },
    { idleStorageBytes: 4096, idleWorkerTimeoutMs: 10000, idleRetentionMs: 12000 }
  );
  const port = attachWorkbookReads(f.authority, h.supervisor);
  // The fake links need a pump. Advance the clock for the outside sample after each load.
  async function pump<T>(result: Promise<T>): Promise<T> {
    let done = false;
    const finish = () => {
      done = true;
    };
    void result.then(finish, finish);
    for (let i = 0; i < 50 && !done; i++) await h.advance(50);
    if (!done) throw new Error('in-memory exchange did not settle');
    return result;
  }
  const access: typeof port = {
    ...port,
    open: (request) => pump(port.open(request)),
    read: (...args) => pump(port.read(...args)),
    close: (handle) => pump(port.close(handle)),
    dispose: () => pump(port.dispose()),
  };
  const input = (bytes: Uint8Array = manual) => ({
    token,
    document: f.a.document,
    tenant: f.a.tenant,
    principal: 'user-1',
    upload: {
      declaredBytes: bytes.length,
      chunks: (async function* () {
        yield bytes.subarray(0, 7);
        yield bytes.subarray(7);
      })(),
    },
  });
  async function end() {
    await access.dispose();
    expect(access.counters()).toMatchObject({
      sessionsOpen: 0,
      readsInFlight: 0,
      backendCloseFailures: refuseOnce ? 1 : 0,
    });
    expect(f.authority.counters().activeDecisions).toBe(0);
    expect(await pump(h.supervisor.close())).toMatchObject({
      unverifiedCleanups: 0,
      sessionsRetained: 0,
      retainedStorageBytes: 0,
      heldSlots: 0,
    });
  }
  return { h, f, token, input, access, port, pump, end };
}

describe('supervised workbook reads', () => {
  test('two worker losses on initial open return quarantine for the same verified upload', async () => {
    const { access, input, h, end } = start(512, false, undefined, false, 'always');
    try {
      for (let attempt = 0; attempt < 2; attempt++) {
        expect(await access.open(input())).toMatchObject({ ok: false, failure: 'backend-failed' });
      }
      expect(await access.open(input())).toMatchObject({ ok: false, failure: 'quarantined' });
      expect(h.exec.workers).toHaveLength(2);
    } finally {
      await end();
    }
  });

  for (const mode of ['restore', 'recover'] as const) {
    test(`repeated losses on ${mode} return quarantine without another launch`, async () => {
      const { access, input, token, h, end } = start(512, false, undefined, false, 'after-first');
      try {
        const { handle } = accepted(await access.open(input()));
        const worker = h.exec.workers[0]!;
        if (mode === 'restore') worker.pressure = 'recycle-soon';
        else worker.crash();
        await h.advance(300);
        const attempts = mode === 'restore' ? 2 : 1;
        for (let i = 0; i < attempts; i++) {
          expect(await access.read(handle, token, query())).toMatchObject({
            ok: false,
            failure: 'backend-failed',
          });
        }
        expect(await access.read(handle, token, query())).toMatchObject({
          ok: false,
          failure: 'quarantined',
        });
        expect(h.exec.workers).toHaveLength(1 + attempts);
      } finally {
        await end();
      }
    });
  }

  test('a reading already in progress when the workbook opened cannot confirm that load', async () => {
    const { access, input, h, end } = start();
    try {
      accepted(await access.open(input()));
      const worker = h.exec.workers[0]!;
      const loaded = { ...worker.record, memoryReadsStarted: 2, sampledMemoryReadOrdinal: 1 };
      const mark = sampleMark(loaded, true);
      expect(mark).toBe(2);
      const late = { ...loaded, sampledMemoryReadOrdinal: 2, memoryReadsStarted: 3 };
      expect(memoryReading(late, mark)).toBeNull();
      const fresh = { ...late, sampledMemoryReadOrdinal: 3, memoryReadsStarted: 4 };
      expect(memoryReading(fresh, mark)).toMatchObject({
        measuredBytes: worker.record.sampledMemoryBytes,
      });
      expect(memoryReading({ ...fresh, sampledMemoryReadOrdinal: 5 }, mark)).toBeNull();
      expect(memoryReading({ ...fresh, sampledMemoryReadOrdinal: null }, mark)).toBeNull();
    } finally {
      await end();
    }
  });

  for (const study of [true, false]) {
    test(`opening measurements are opt-in and never delay a view, study=${study}`, async () => {
      const { access, input, token, h, end } = start(512, false, undefined, study);
      try {
        const { handle } = accepted(await access.open(input()));
        accepted(await access.read(handle, token, query()));
        expect(h.exec.workers[0]!.begins.map((op) => op.boundaryDiagnostics === true)).toEqual([
          study,
          false,
        ]);
      } finally {
        await end();
      }
    });
  }

  test('an executor time limit between ticks reaches the reader and persists on retry', async () => {
    const { access, input, h, port, pump, token, end } = start();
    try {
      const { handle } = accepted(await access.open(input()));
      const worker = h.exec.workers[0]!;
      worker.pair.hold('b', true);
      const pending = port.read(handle, token, query());
      await h.exec.flush();
      worker.kill('elapsed-budget');
      await h.exec.flush();
      const elapsed = { ok: false, failure: 'elapsed-budget' };
      expect(await pump(pending)).toMatchObject(elapsed);
      expect(await access.read(handle, token, query())).toMatchObject(elapsed);
    } finally {
      await end();
    }
  });

  test('a refused workbook load counts if the executor reaches its time limit', async () => {
    const { access, input, h, end } = start();
    try {
      // The worker cannot open this incomplete package. Under the limit it may try again.
      const bytes = manual.subarray(0, 18);
      const elapsedMs = h.supervisor.limits.own.maintenanceElapsedMs;
      for (const over of [false, false, true, true]) {
        h.exec.scripts.push({ finalReading: { elapsedMs: over ? elapsedMs : 1 } });
        expect(await access.open(input(bytes))).toMatchObject({
          ok: false,
          failure: over ? 'maintenance-budget' : 'backend-failed',
        });
      }
      expect(await access.open(input(bytes))).toMatchObject({ ok: false, failure: 'quarantined' });
      expect(h.exec.workers).toHaveLength(4);
      expect((await access.open(input())).ok).toBe(true);
    } finally {
      await end();
    }
  });

  for (const reopen of [false, true]) {
    test(`an elapsed limit between ticks survives retry, reopen=${reopen}`, async () => {
      const { access, input, token, h, end } = start();
      try {
        const script: WorkerScript = {};
        h.exec.scripts.push(script);
        let { handle } = accepted(await access.open(input()));
        script.finalReading = { elapsedMs: h.supervisor.limits.admission.jobElapsedMs };
        const exhausted = { ok: false, failure: 'elapsed-budget' };
        expect(await access.read(handle, token, query())).toMatchObject(exhausted);
        script.finalReading = {};
        if (reopen) {
          accepted(await access.close(handle));
          handle = accepted(await access.open(input())).handle;
        }
        expect(await access.read(handle, token, query())).toMatchObject(exhausted);
        accepted(await access.close(handle));
        const other = buildXlsx({ sheets: [{ name: 'Amounts', rows: row(1, [c('A1', 22)]) }] });
        const next = accepted(await access.open(input(other)));
        expect((await access.read(next.handle, token, query())).ok).toBe(true);
      } finally {
        await end();
      }
    });
  }

  test('a failed final open measurement reaches the caller and charges the verified input', async () => {
    const { access, input, h, end } = start();
    try {
      for (let attempt = 0; attempt < 2; attempt++) {
        h.exec.scripts.push({ finalReading: { cpuMicros: null } });
        expect(await access.open(input())).toMatchObject({
          ok: false,
          failure: 'maintenance-budget',
        });
      }
      expect(await access.open(input())).toMatchObject({ ok: false, failure: 'quarantined' });
      expect(h.exec.workers).toHaveLength(2);
    } finally {
      await end();
    }
  });

  for (const sample of ['missing', 'exact', 'over', 'elapsed', 'under'] as const) {
    test(`a view retains the final budget decision at the host, sample=${sample}`, async () => {
      const { access, input, h, token, end } = start(512, false, 200_000);
      try {
        const script: WorkerScript = {};
        h.exec.scripts.push(script);
        const { handle } = accepted(await access.open(input()));
        const { jobElapsedMs, jobCpuMicros } = h.supervisor.limits.admission;
        script.finalReading = {
          missing: { cpuMicros: null },
          exact: { cpuMicros: jobCpuMicros },
          over: { cpuMicros: jobCpuMicros + 1 },
          elapsed: { elapsedMs: jobElapsedMs },
          under: { cpuMicros: jobCpuMicros - 1, elapsedMs: jobElapsedMs - 1 },
        }[sample];
        const answer = await access.read(handle, token, query());
        if (sample === 'under') expect(answer.ok).toBe(true);
        else
          expect(answer).toMatchObject({
            ok: false,
            failure: sample === 'elapsed' ? 'elapsed-budget' : 'cpu-budget',
          });
      } finally {
        await end();
      }
    });
  }

  for (const micros of [195_000, 200_000]) {
    test(`a read charged ${micros} microseconds reports the exhausted resource across a reopen`, async () => {
      const { access, port, input, token, h, pump, end } = start(512, false, 200_000);
      try {
        const { handle } = accepted(await access.open(input()));
        const worker = h.exec.workers.at(-1)!;
        worker.pair.hold('b', true);
        const reading = port.read(handle, token, query());
        await h.advance(250);
        worker.burn(micros);
        const exhausted = micros === 200_000;
        if (!exhausted) worker.pair.hold('b', false);
        const first = await pump(reading);
        if (exhausted) expect(first).toMatchObject({ ok: false, failure: 'cpu-limit' });
        else expect(first.ok).toBe(true);
        accepted(await access.close(handle));
        const again = accepted(await access.open(input()));
        const retry = await access.read(again.handle, token, query());
        if (exhausted) expect(retry).toMatchObject({ ok: false, failure: 'cpu-budget' });
        else expect(retry.ok).toBe(true);
        accepted(await access.close(again.handle));
        const other = buildXlsx({ sheets: [{ name: 'Amounts', rows: row(1, [c('A1', 22)]) }] });
        const replaced = accepted(await access.open(input(other)));
        expect((await access.read(replaced.handle, token, query())).ok).toBe(true);
      } finally {
        await end();
      }
    });
  }

  for (const failure of ['revoked', 'expired'] as const) {
    test(`a grant that is ${failure} during storage sync never starts a worker`, async () => {
      const { h, f, token, input, access, end } = start();
      const sync = h.store.sync.bind(h.store);
      let stop = true;
      h.store.sync = async (...args) => {
        await sync(...args);
        if (!stop) return;
        stop = false;
        if (failure === 'revoked') f.authority.revokeGrant(token);
        else f.clock.advance(3_600_001);
      };
      try {
        expect(await access.open(input())).toMatchObject({
          ok: false,
          failure,
          stage: 'execution',
        });
        expect(stop).toBe(false);
        expect(h.exec.workers).toHaveLength(0);
        expect(h.supervisor.counters().residency.storage.chargedBytes).toBe(0);
      } finally {
        await end();
      }
    });

    test(`a grant that is ${failure} in the queue stops the other three views`, async () => {
      const { h, f, token, input, access, port, pump, end } = start();
      const starts = () =>
        h.events.filter((e) => e.kind === 'operation-began' && e.command === 'view').length;
      try {
        const { handle } = accepted(await access.open(input()));
        const link = h.exec.workers[0]!.pair;
        link.hold('b', true);
        const jobs = Array.from({ length: 4 }, () => port.read(handle, token, query(1)));
        await h.advance(50);
        expect(starts()).toBe(1);
        if (failure === 'revoked') f.authority.revokeGrant(token);
        else f.clock.advance(3_600_001);
        link.hold('b', false);
        const replies = await pump(Promise.all(jobs));
        expect(starts()).toBe(1);
        for (const reply of replies) expect(reply).toMatchObject({ ok: false, failure });
        for (const reply of replies.slice(1)) expect(reply).toMatchObject({ stage: 'execution' });
        expect(access.counters().pagesDelivered).toBe(0);
        // The three views never ran. They cannot exhaust the retry budget of this revision.
        const fresh = f.grant(f.a, {});
        for (let i = 0; i < 4; i++) {
          const result = await access.read(handle, fresh, query(1));
          expect(result).toMatchObject({ ok: true });
          expect(read(accepted(result).page).cells).toHaveLength(1);
        }
        expect(starts()).toBe(5);
        expect(access.counters().pagesDelivered).toBe(4);
      } finally {
        await end();
      }
    });
  }

  test('an expired session releases its document for another open and rejects the old handle', async () => {
    const { h, access, input, end, token } = start();
    try {
      const first = accepted(await access.open(input()));
      await h.advance(25_000);
      const second = accepted(await access.open(input()));
      expect(second.handle).not.toBe(first.handle);
      expect(await access.read(first.handle, token, query())).toMatchObject({
        ok: false,
        failure: 'session-released',
        stage: 'admission',
      });
      expect(await access.close(first.handle)).toMatchObject({
        ok: false,
        failure: 'session-released',
        stage: 'admission',
      });
      expect(
        read(accepted(await access.read(second.handle, token, query())).page).cells
      ).toHaveLength(4);
      expect(access.counters().sessionsOpen).toBe(1);
    } finally {
      await end();
    }
  });

  test('a refused handoff keeps the document locked until the host succeeds on retry', async () => {
    const { access, input, end } = start(512, true);
    try {
      const { handle } = accepted(await access.open(input()));
      expect(await access.close(handle)).toMatchObject({
        ok: false,
        failure: 'close-failed',
        stage: 'execution',
      });
      expect(await access.open(input())).toMatchObject({
        ok: false,
        failure: 'document-busy',
        stage: 'admission',
      });
      expect(access.counters().sessionsOpen).toBe(1);
      expect(accepted(await access.close(handle))).toBeUndefined();
      expect(access.counters().sessionsOpen).toBe(0);
      expect(accepted(await access.open(input())).handle).not.toBe(handle);
    } finally {
      await end();
    }
  });

  test('an idle owner table and a smaller admission ledger both permit new documents', async () => {
    const { f, input, access, end } = start();
    try {
      // The supervisor holds at most 8 ledgers per tenant in this harness. The access
      // facade holds 64 idle identities. Exercise both limits in one tenant.
      for (let n = 0; n < 68; n++) {
        const document = f.authority.registerDocument(f.a.tenant);
        if (!document.ok) throw new Error(document.refusal.code);
        const binding = { ...f.a, document: document.value };
        const token = f.grant(binding, {});
        const opened = await access.open({ ...input(), token, document: binding.document });
        if (!opened.ok)
          throw new Error(`document ${n + 1} failed at ${opened.stage}: ${opened.failure}`);
        const handle = opened.value.handle;
        expect(read(accepted(await access.read(handle, token, query(1))).page).cells.length).toBe(
          1
        );
        accepted(await access.close(handle));
        expect(access.counters().sessionsOpen).toBe(0);
      }
      expect(access.counters().ownersForgotten).toBeGreaterThanOrEqual(4);
      expect(access.counters().ownerRefusals).toBe(0);
    } finally {
      await end();
    }
  }, 20_000);

  test('a broken text cell does not hide a valid value in the same page', async () => {
    const { access, input, end, token } = start();
    try {
      const bytes = buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: row(1, [
              c('A1', '_xD800_'),
              c('B1', 42),
              c('C1', '_xDC00_'),
              c('D1', '_xD83D__xDC08_'),
              c('E1', '\uFEFFfirst'),
            ]),
          },
        ],
      });
      const { handle } = accepted(await access.open(input(bytes)));
      const page = read(accepted(await access.read(handle, token, query(5))).page);
      expect(page.cells.map((cell) => cell.value)).toEqual([
        { kind: 'unknown' },
        { kind: 'number', value: 42 },
        { kind: 'unknown' },
        { kind: 'string', value: '\uD83D\uDC08' },
        { kind: 'string', value: '\uFEFFfirst' },
      ]);
      for (const cell of page.cells) expect(Object.isFrozen(cell.value)).toBe(true);
    } finally {
      await end();
    }
  });

  test('an array follower keeps its output ownership even without a stale flag', async () => {
    const { access, input, end, token } = start();
    try {
      const bytes = buildXlsx({
        sheets: [
          {
            name: 'S',
            rows: row(1, ['<c r="A1"><f t="array" ref="A1:B1">{2,4}</f><v>2</v></c>', c('B1', 4)]),
          },
        ],
      });
      const { handle } = accepted(await access.open(input(bytes)));
      const page = read(accepted(await access.read(handle, token, query())).page);
      expect(page.cells[1]).toMatchObject({ formula: false, derived: 'array', stale: false });
    } finally {
      await end();
    }
  });

  for (const [label, limit, cells, refusal] of [
    ['ambiguous coordinates', 512, [c('A1', 1), c('A1', 2)], 'unavailable-sheet'],
    ['insufficient space', 52, [c('A1', 1)], 'page-too-small'],
  ] as const) {
    test('distinguishes ' + label + ' from an absent sheet', async () => {
      const { access, input, end, token } = start(limit);
      try {
        const bytes = buildXlsx({ sheets: [{ name: 'S', rows: row(1, [...cells]) }] });
        const { handle } = accepted(await access.open(input(bytes)));
        const result = accepted(await access.read(handle, token, query()));
        expect(result.page).toEqual({ ok: false, refusal, revision: 1 });
        const absent = accepted(await access.read(handle, token, { ...query(), sheet: 10 }));
        expect(absent.page).toMatchObject({ ok: false, refusal: 'unknown-sheet' });
      } finally {
        await end();
      }
    });
  }

  test('disposal stops an outstanding upload before a worker starts', async () => {
    const { h, access, input, end } = start();
    let notify!: () => void;
    const pulling = new Promise<void>((resolve) => {
      notify = resolve;
    });
    let returned = 0;
    const upload = {
      declaredBytes: manual.byteLength,
      chunks: {
        [Symbol.asyncIterator]() {
          return {
            next() {
              notify();
              return new Promise<IteratorResult<Uint8Array>>(() => {});
            },
            async return() {
              returned++;
              return { done: true, value: undefined } as const;
            },
          };
        },
      },
    };
    try {
      const opening = access.open({ ...input(), upload });
      await pulling;
      await access.dispose();
      expect((await opening).ok).toBe(false);
      expect(returned).toBe(1);
      expect(h.exec.workers).toHaveLength(0);
    } finally {
      await end();
    }
  });

  test('revocation while restoring a workbook stops the page before execution', async () => {
    const { h, f, token, access, input, end } = start();
    try {
      const session = accepted(await access.open(input()));
      h.exec.workers[0]!.crash();
      await h.advance(100);
      const startResident = h.exec.startResident.bind(h.exec);
      h.exec.startResident = (spec) => {
        const worker = startResident(spec);
        f.authority.revokeGrant(token);
        return worker;
      };
      expect(await access.read(session.handle, token, query())).toMatchObject({
        ok: false,
        failure: 'revoked',
        stage: 'execution',
      });
      expect(h.exec.workers).toHaveLength(2);
      expect(
        h.events.filter((e) => e.kind === 'operation-began' && e.command === 'view')
      ).toHaveLength(0);
      expect(access.counters()).toMatchObject({
        backendReads: 1,
        pagesDelivered: 0,
        pagesDiscarded: 0,
      });
    } finally {
      await end();
    }
  });

  test('a continuation belongs to its original open, even for the same document and bytes', async () => {
    const { access, token, input, end } = start();
    try {
      const first = accepted(await access.open(input()));
      const next = read(accepted(await access.read(first.handle, token, query())).page).next!;
      expect(next.sequence).toBe(1);
      expect(accepted(await access.close(first.handle))).toBeUndefined();
      const second = accepted(await access.open(input()));
      const fresh = read(accepted(await access.read(second.handle, token, query())).page).next!;
      expect(fresh).toEqual(next);
      for (const cursor of [next, { ...fresh }, { ...fresh, row: 3 }]) {
        expect(await access.read(second.handle, token, query(4, cursor))).toMatchObject({
          ok: false,
          failure: 'invalid-request',
          stage: 'admission',
        });
      }
      expect(access.counters().backendReads).toBe(2);
      expect(Object.isFrozen(fresh)).toBe(true);
      expect(Object.isFrozen(fresh.area)).toBe(true);
      expect(
        read(accepted(await access.read(second.handle, token, query(4, fresh))).page).sequence
      ).toBe(1);
    } finally {
      await end();
    }
  });

  test('one upload reads all 13 cells across a worker loss, without repeating a page', async () => {
    const { h, access, token, input, end } = start();
    try {
      const session = accepted(await access.open(input()));
      expect(session.summary).toEqual({
        revision: 1,
        generation: 0,
        sheets: 1,
        formulaCells: null,
        workbookStale: false,
        staleSheets: 0,
        calcMode: 'manual',
        evaluations: 0,
      });
      const seen = [];
      let after: ViewQuery['after'] = null;
      for (let i = 0; i < 4; i++) {
        const response = accepted(await access.read(session.handle, token, query(4, after)));
        const page = read(response.page);
        expect(page.sequence).toBe(i);
        expect(page.cells.every((cell) => cell.origin === 'stored' && !cell.stale)).toBe(true);
        seen.push(
          ...page.cells.map((cell) => [
            cell.row,
            cell.col,
            cell.value.kind === 'number' || cell.value.kind === 'string' ? cell.value.value : null,
          ])
        );
        after = page.next;
        if (i === 0) {
          h.exec.workers[0]!.crash();
          await h.advance(100);
        }
      }
      expect(after).toBeNull();
      expect(seen).toEqual([
        [0, 0, 'Item'],
        [0, 1, 'Quantity'],
        [0, 2, 'Price'],
        [0, 3, 'Total'],
        [1, 0, 'A'],
        [1, 1, 2],
        [1, 2, 5],
        [1, 3, 10],
        [2, 0, 'B'],
        [2, 1, 3],
        [2, 2, 7],
        [2, 3, 21],
        [3, 3, 31],
      ]);
      expect(h.exec.workers.length).toBe(2);
      const opens = h.events.filter((e) => e.kind === 'workbook-opened');
      expect(opens.map((e) => e.mode)).toEqual(['new', 'recover']);
      expect(new Set(opens.map((e) => e.worker)).size).toBe(2);
      // The fixture has eight XML parts. The largest is 1,904 UTF-16 code units.
      // All four page reads reuse their activation. Recovery opens the original once.
      for (const { work } of opens) {
        expect(Object.isFrozen(work)).toBe(true);
        expect(work).toEqual({
          compressedBytes: 3439,
          entries: 8,
          expandedBytes: 6428,
          xmlParts: 8,
          cells: 13,
          parsedElements: 174,
          peakXmlDecodeBytes: 3808,
          temporaryBytes: 52 + 3439 + 6428 + 3808,
        });
      }
      expect(access.counters()).toMatchObject({
        uploadBytes: manual.byteLength,
        uploadChunks: 2,
        backendOpens: 1,
        pagesDelivered: 4,
      });
    } finally {
      await end();
    }
  });

  test('the original caches, including a deliberately different result and a missing value, stay stale', async () => {
    const { access, token, input, end } = start();
    try {
      const bytes = buildXlsx({
        calcPr: 'calcId="1" fullCalcOnLoad="1"',
        sheets: [
          {
            name: 'Stored',
            rows: row(1, [
              c('A1', 42, { f: '1+1' }),
              c('B1', undefined, { f: 'A1*2' }),
              c('C1', false, { f: 'TRUE()' }),
              c('D1', '#DIV/0!', { t: 'e', f: '1/0' }),
              c('E1', 'stored', { t: 'str', f: '"fresh"' }),
              c('F1', '2021-12-01', { t: 'd' }),
            ]),
          },
        ],
      });
      const { handle, summary } = accepted(await access.open(input(bytes)));
      expect(summary).toMatchObject({ evaluations: 0, staleSheets: 1, workbookStale: true });
      const page = read(accepted(await access.read(handle, token, query(6))).page);
      expect(page.cells.map(({ formula, stale, value }) => [formula, stale, value])).toEqual([
        [true, true, { kind: 'number', value: 42 }],
        [true, true, { kind: 'none' }],
        [true, true, { kind: 'boolean', value: false }],
        [true, true, { kind: 'error', value: '#DIV/0!' }],
        [true, true, { kind: 'string', value: 'stored' }],
        [false, false, { kind: 'date', value: '2021-12-01' }],
      ]);
    } finally {
      await end();
    }
  });

  // The read-only worker reports the mode as the writer does (x:calcPr, CT_CalcPr, 18.2.2).
  test('the summary has the calculation mode of the file, or null when it is not supported', async () => {
    for (const [calcPr, calcMode] of [
      ['calcMode="manual"', 'manual'],
      ['calcMode="auto"', 'auto'],
      ['calcMode="autoNoTable"', 'autoNoTable'],
      ['calcId="191029"', 'auto'],
      ['calcMode="Manual"', null],
    ] as const) {
      const { access, input, end } = start();
      try {
        const bytes = buildXlsx({
          calcPr,
          sheets: [{ name: 'Stored', rows: row(1, [c('A1', 2, { f: '1+1' })]) }],
        });
        expect(accepted(await access.open(input(bytes))).summary).toMatchObject({
          calcMode,
          evaluations: 0,
        });
      } finally {
        await end();
      }
    }
  });

  test('a stale revision after worker loss does not reload the workbook', async () => {
    const { h, access, input, end, token } = start();
    try {
      const session = accepted(await access.open(input()));
      h.exec.workers[0]!.crash();
      await h.advance(100);
      expect(await access.read(session.handle, token, { ...query(), revision: 2 })).toMatchObject({
        ok: false,
        failure: 'invalid-request',
        stage: 'admission',
      });
      expect(access.counters().backendReads).toBe(0);
      expect(h.exec.workers).toHaveLength(1);
      expect((await access.read(session.handle, token, query())).ok).toBe(true);
      expect(h.exec.workers).toHaveLength(2);
    } finally {
      await end();
    }
  });

  test('a second owner, a stale cursor, or a stale revision cannot obtain a page', async () => {
    const { h, access, token, f, input, end } = start();
    try {
      expect(() => attachWorkbookReads(f.authority, h.supervisor)).toThrow();
      const { handle } = accepted(await access.open(input()));
      const other = f.grant(f.b, {});
      expect((await access.read(handle, other, query())).ok).toBe(false);
      const first = read(accepted(await access.read(handle, token, query(1))).page);
      expect(first.next).not.toBeNull();
      expect((await access.read(handle, token, { ...query(1, first.next), sheet: 1 })).ok).toBe(
        false
      );
      expect((await access.read(handle, token, { ...query(), revision: 2 })).ok).toBe(false);
      expect(f.authority.revokeGrant(token)).toBe(true);
      expect((await access.read(handle, token, query())).ok).toBe(false);
      expect(access.counters().pagesDelivered).toBe(1);
      expect(accepted(await access.close(handle))).toBeUndefined();
      expect((await access.read(handle, f.grant(f.a, {}), query())).ok).toBe(false);
    } finally {
      await end();
    }
  });

  test('a failed package read releases the input and allows another open', async () => {
    const { access, input, end } = start();
    try {
      expect((await access.open(input(new Uint8Array(8)))).ok).toBe(false);
      expect(access.counters().sessionsOpen).toBe(0);
      expect(accepted(await access.open(input())).revision).toBe(1);
    } finally {
      await end();
    }
  });
});
