/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The editable supervisor adapter against a synthetic supervisor double: the writer generation,
// shared transport ordinals, answer checks, the one restore of a write, and failure codes. No
// worker or process starts here.

import { describe, expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support.ts';
import type { WorkbookSupervisor } from '../../supervisor/supervisor';
import type { OpenedSession, SessionResult } from '../../supervisor/supervisor-types';
import type { WriteRequest, WriteResult, WriterAnswer } from '../../supervisor/writer-types';
import type { OpenSummary, ViewPage, ViewQuery } from '../../workbook/protocol';
import { attachWorkbookEdits } from '../supervised-edits.ts';
import { attachWorkbookReads } from '../supervised-reads.ts';
import { failed, ok, tick } from './support.ts';
import { chunks } from './support.ts';

const GENERATION = 'fedcba9876543210fedcba9876543210';
const OTHER = '00000000000000000000000000000000';
const EDIT = ['workbook.edit', 'workbook.read'] as const;

function summary(revision: number): OpenSummary {
  return {
    revision,
    generation: 0,
    sheets: 1,
    formulaCells: null,
    workbookStale: false,
    staleSheets: 0,
    calcMode: 'manual',
    evaluations: 0,
  };
}

function committed(base: number, requestId = 1): Extract<WriterAnswer, { kind: 'committed' }> {
  return {
    kind: 'committed',
    receipt: {
      requestId,
      kind: 'edit',
      baseRevision: base,
      revision: base + 1,
      outcome: 'accepted',
      contentDigest: '0'.repeat(64),
    },
    change: {
      parts: 1,
      cells: 1,
      rows: 1,
      effects: 0,
      wholeWorkbook: false,
      history: 'added',
      stepRefused: null,
    },
    selection: null,
  };
}

const refusal = (code: string, revision: number) =>
  ({ kind: 'refused', code, field: null, storeCode: null, revision }) as WriterAnswer;

type Opened = SessionResult<OpenedSession>;

/** The supervisor members that the adapter uses, with a scripted write. */
class FakeSupervisor {
  viewEpoch() {
    return this.resident ? this : null;
  }
  revision = 1;
  resident = true;
  generation: string | undefined = GENERATION;
  restoreGeneration: string | undefined = undefined;
  restoreRevision: number | null = null;
  /** The restore fails as a full residency would. */
  restoreFails = false;
  readonly opens: { session: number; input: boolean }[] = [];
  readonly writes: WriteRequest[] = [];
  readonly submits: { request: number; revision: number }[] = [];
  readonly closes: number[] = [];
  /** Replaces the scripted write. */
  onWrite: ((input: WriteRequest) => WriteResult) | null = null;

  async open(request: {
    session: number;
    input?: { chunks: AsyncIterable<Uint8Array> };
  }): Promise<Opened> {
    this.opens.push({ session: request.session, input: request.input !== undefined });
    if (request.input !== undefined) {
      for await (const _chunk of request.input.chunks);
      this.resident = true;
      return {
        ok: true,
        value: {
          mode: 'new',
          workbook: summary(this.revision),
          ...(this.generation === undefined ? {} : { writerGeneration: this.generation }),
        },
      };
    }
    if (this.restoreFails) return { ok: false, reason: 'residency', residency: 'capacity' };
    this.resident = true;
    return {
      ok: true,
      value: {
        mode: 'restore',
        workbook: summary(this.restoreRevision ?? this.revision),
        writerGeneration: this.restoreGeneration ?? this.generation,
      },
    };
  }

  submit(input: {
    request: number;
    revision: number;
    sink: { view?(page: ViewPage): void; ended(end: object): void };
  }) {
    if (!this.resident) {
      return { ok: false, reason: 'not-resident', admission: 'none', residency: 'none' } as const;
    }
    this.submits.push({ request: input.request, revision: input.revision });
    queueMicrotask(() => {
      input.sink.view?.({
        ok: true,
        revision: input.revision,
        generation: 0,
        sheet: 0,
        sequence: 0,
        cells: [],
        next: null,
      });
      input.sink.ended({ cause: 'completed', invalidationsRetained: false, shutdown: false });
    });
    return { ok: true, outcome: 'queued', intake: 'open' } as const;
  }

  async write(input: WriteRequest): Promise<WriteResult> {
    this.writes.push(input);
    if (!this.resident) return { ok: false, reason: 'not-resident' };
    if (this.onWrite !== null) return this.onWrite(input);
    if (!input.checkCommit()) return { ok: false, reason: 'aborted' };
    this.revision += 1;
    return {
      ok: true,
      answer: committed(this.revision - 1, input.request),
      summary: summary(this.revision),
    };
  }

  cancel(): void {}
  async closeSession(session: number) {
    this.closes.push(session);
    return { ok: true, value: undefined } as const;
  }
  isReleased(): boolean {
    return false;
  }
  ownerForgotten(): boolean {
    return false;
  }
}

function start() {
  const f = fixture();
  const supervisor = new FakeSupervisor();
  const access = attachWorkbookEdits(f.authority, supervisor as unknown as WorkbookSupervisor);
  const token = f.grant(f.a, { operations: [...EDIT] });
  const input = () => ({
    token,
    tenant: f.a.tenant,
    principal: 'user-1',
    document: f.a.document,
    upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
  });
  const query = (revision: number): ViewQuery => ({
    revision,
    generation: 0,
    area: { r0: 0, c0: 0, r1: 3, c1: 3 },
    sheet: 0,
    maxCells: 4,
    after: null,
  });
  async function opened() {
    return ok(await access.open(input())).handle;
  }
  return { f, supervisor, access, token, input, query, opened };
}

const bytes = (id: number) => new Uint8Array([id, id, id]);

describe('attachWorkbookEdits', () => {
  test('control: open, read, write and read again on one ordinal counter', async () => {
    const s = start();
    const opened = ok(await s.access.open(s.input()));
    expect(opened.handle.generation).toBe(GENERATION);
    expect(opened.revision).toBe(1);
    expect(ok(await s.access.read(opened.handle, s.token, s.query(1))).revision).toBe(1);
    const written = ok(await s.access.write(opened.handle, s.token, bytes(1)));
    expect(written.revision).toBe(2);
    expect(written.summary.revision).toBe(2);
    expect(written.answer.kind).toBe('committed');
    const sent = s.supervisor.writes[0]!;
    expect(sent).toMatchObject({ tenant: 1, workbook: 2, session: 1, generation: GENERATION });
    expect([...sent.bytes]).toEqual([1, 1, 1]);
    // The read now names the new revision. The old one is refused before any submit.
    failed(await s.access.read(opened.handle, s.token, s.query(1)), 'invalid-request');
    ok(await s.access.read(opened.handle, s.token, s.query(2)));
    expect(s.supervisor.submits).toEqual([
      { request: 1, revision: 1 },
      { request: 3, revision: 2 },
    ]);
    expect(sent.request).toBe(2);
    expect(s.access.counters().edits).toMatchObject({ writesDelivered: 1, commitChecks: 1 });
    ok(await s.access.close(opened.handle));
    expect(s.supervisor.closes).toEqual([1]);
    expect(s.f.authority.counters().activeDecisions).toBe(0);
  });

  test('an open without a writer generation closes the session', async () => {
    const s = start();
    s.supervisor.generation = undefined;
    failed(await s.access.open(s.input()), 'backend-failed', 'execution');
    await tick();
    expect(s.supervisor.closes).toHaveLength(1);
    expect(s.access.counters().sessionsOpen).toBe(0);
  });

  test('a supervisor has one attachment of either kind', () => {
    const f = fixture();
    const edits = new FakeSupervisor() as unknown as WorkbookSupervisor;
    attachWorkbookEdits(f.authority, edits);
    expect(() => attachWorkbookEdits(f.authority, edits)).toThrow();
    expect(() => attachWorkbookReads(f.authority, edits)).toThrow();
    const reads = new FakeSupervisor() as unknown as WorkbookSupervisor;
    attachWorkbookReads(f.authority, reads);
    expect(() => attachWorkbookEdits(f.authority, reads)).toThrow();
  });

  test('a committed answer needs the commit check of this call and a matching summary', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.onWrite = () => ({ ok: true, answer: committed(1), summary: summary(2) });
    failed(await s.access.write(handle, s.token, bytes(1)), 'uncertain', 'execution');
    s.supervisor.onWrite = (input) => {
      input.checkCommit();
      return { ok: true, answer: committed(1), summary: summary(3) };
    };
    failed(await s.access.write(handle, s.token, bytes(1)), 'uncertain', 'execution');
    // The retry is a duplicate at the durable revision: the session settles there.
    s.supervisor.onWrite = () => ({
      ok: true,
      answer: { kind: 'duplicate', receipt: committed(1).receipt },
      summary: summary(3),
    });
    const settled = ok(await s.access.write(handle, s.token, bytes(1)));
    expect(settled.revision).toBe(3);
    ok(await s.access.read(handle, s.token, s.query(3)));
    // A duplicate later than its summary is not trusted.
    s.supervisor.onWrite = () => ({
      ok: true,
      answer: { kind: 'duplicate', receipt: committed(5).receipt },
      summary: summary(3),
    });
    failed(await s.access.write(handle, s.token, bytes(1)), 'uncertain', 'execution');
    // An answer of an unknown kind is not trusted either.
    s.supervisor.onWrite = () =>
      ({ ok: true, answer: { kind: 'prepared' }, summary: summary(3) }) as unknown as WriteResult;
    failed(await s.access.write(handle, s.token, bytes(1)), 'uncertain', 'execution');
  });

  test('a refusal moves the revision only when the processor vouches for it', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.onWrite = () => ({
      ok: true,
      answer: refusal('stale-revision', 4),
      summary: summary(4),
    });
    expect(ok(await s.access.write(handle, s.token, bytes(1))).revision).toBe(4);
    for (const [code, revision, current] of [
      ['diverged', 6, 6],
      ['disposed', 6, 6],
      ['closed', 6, 6],
      ['stale-revision', 5, 6],
    ] as const) {
      s.supervisor.onWrite = () => ({
        ok: true,
        answer: refusal(code, revision),
        summary: summary(current),
      });
      const answered = ok(await s.access.write(handle, s.token, bytes(2)));
      expect(answered.revision).toBe(4);
      expect(answered.answer).toMatchObject({ kind: 'refused', code });
    }
    ok(await s.access.read(handle, s.token, s.query(4)));
  });

  test('a write that finds no resident session restores it once and resends', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.resident = false;
    expect(ok(await s.access.write(handle, s.token, bytes(1))).revision).toBe(2);
    expect(s.supervisor.opens).toEqual([
      { session: 1, input: true },
      { session: 1, input: false },
    ]);
    expect(s.supervisor.writes.map((write) => write.request)).toEqual([1, 1]);
    // Two decisions each: the open, the write, before the restore and before the resend.
    expect(s.access.counters().stageChecks.execution).toBe(2 + 2 + 2 + 2);
  });

  test('a restore needs the same generation and no earlier revision', async () => {
    const cases: [string | undefined, number | null, boolean][] = [
      [OTHER, null, false],
      [GENERATION, 0, false],
      [GENERATION, 3, true],
    ];
    for (const [generation, revision, accepted] of cases) {
      const s = start();
      const handle = await s.opened();
      s.supervisor.resident = false;
      s.supervisor.restoreGeneration = generation;
      s.supervisor.restoreRevision = revision;
      s.supervisor.onWrite = (input) => {
        input.checkCommit();
        return { ok: true, answer: committed(3), summary: summary(4) };
      };
      const result = await s.access.write(handle, s.token, bytes(1));
      if (accepted) expect(ok(result).revision).toBe(4);
      else failed(result, 'backend-failed', 'execution');
      expect(s.supervisor.writes).toHaveLength(accepted ? 2 : 1);
    }
  });

  test('a failed restore gives its own code', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.resident = false;
    s.supervisor.restoreFails = true;
    failed(await s.access.write(handle, s.token, bytes(1)), 'capacity', 'execution');
    expect(s.supervisor.writes).toHaveLength(1);
  });

  test('a session that stays away after the restore is a worker failure', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.onWrite = null;
    const write = s.supervisor.write.bind(s.supervisor);
    s.supervisor.write = async (input) => {
      s.supervisor.resident = false;
      return write(input);
    };
    failed(await s.access.write(handle, s.token, bytes(1)), 'backend-failed', 'execution');
    expect(s.supervisor.writes).toHaveLength(2);
  });

  test('a read of an editable session restores only its own generation', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.resident = false;
    ok(await s.access.read(handle, s.token, s.query(1)));
    s.supervisor.resident = false;
    s.supervisor.restoreGeneration = OTHER;
    failed(await s.access.read(handle, s.token, s.query(1)), 'backend-failed', 'execution');
  });

  for (const begin of ['read', 'write'] as const)
    test(`a ${begin} whose restore finds another generation stops the session until its close`, async () => {
      const s = start();
      const handle = await s.opened();
      s.supervisor.resident = false;
      s.supervisor.restoreGeneration = OTHER;
      if (begin === 'read')
        failed(await s.access.read(handle, s.token, s.query(1)), 'backend-failed', 'execution');
      else failed(await s.access.write(handle, s.token, bytes(1)), 'backend-failed', 'execution');
      // The restore left a resident session, but not the one of the open: no later read, write
      // or restore reaches the supervisor.
      expect(s.supervisor.resident).toBe(true);
      const sent = () => ({
        opens: s.supervisor.opens.length,
        submits: s.supervisor.submits.length,
        writes: s.supervisor.writes.length,
      });
      const before = sent();
      failed(await s.access.read(handle, s.token, s.query(1)), 'backend-failed', 'execution');
      failed(await s.access.write(handle, s.token, bytes(2)), 'backend-failed', 'execution');
      s.supervisor.resident = false;
      failed(await s.access.read(handle, s.token, s.query(1)), 'backend-failed', 'execution');
      failed(await s.access.write(handle, s.token, bytes(3)), 'backend-failed', 'execution');
      expect(sent()).toEqual(before);
      // The close still reaches the supervisor, and a new open of the document reads again.
      ok(await s.access.close(handle));
      expect(s.supervisor.closes).toEqual([1]);
      s.supervisor.restoreGeneration = undefined;
      const next = await s.opened();
      ok(await s.access.read(next, s.token, s.query(1)));
    });

  test('the control: a restore with the generation of the open keeps the session', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.resident = false;
    ok(await s.access.read(handle, s.token, s.query(1)));
    ok(await s.access.read(handle, s.token, s.query(1)));
    expect(ok(await s.access.write(handle, s.token, bytes(1))).revision).toBe(2);
    expect(s.supervisor.opens.filter((o) => !o.input)).toHaveLength(1);
  });

  test('supervisor reasons reach the host as fixed codes', async () => {
    const s = start();
    const handle = await s.opened();
    const cases: [WriteResult, string][] = [
      [{ ok: false, reason: 'uncertain' }, 'uncertain'],
      [{ ok: false, reason: 'write-capacity' }, 'write-capacity'],
      [{ ok: false, reason: 'write-failed' }, 'backend-failed'],
      [{ ok: false, reason: 'cpu-limit' }, 'cpu-limit'],
      [{ ok: false, reason: 'memory-limit' }, 'memory-limit'],
      [{ ok: false, reason: 'cpu-budget' }, 'cpu-budget'],
      [{ ok: false, reason: 'elapsed-budget' }, 'elapsed-budget'],
      [{ ok: false, reason: 'admission', admission: 'ledger-full' }, 'ledger-full'],
      [{ ok: false, reason: 'admission' }, 'busy'],
      [{ ok: false, reason: 'session-busy' }, 'busy'],
      [{ ok: false, reason: 'input-too-large' }, 'limit-exceeded'],
      [{ ok: false, reason: 'aborted' }, 'cancelled'],
    ];
    for (const [result, code] of cases) {
      s.supervisor.onWrite = () => result;
      failed(await s.access.write(handle, s.token, bytes(1)), code as never, 'execution');
    }
  });
});
