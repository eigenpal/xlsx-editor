/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation member of the editable supervisor adapter (server task 3.7) against a synthetic
// supervisor double: the one restore at the request revision, the session signal of that restore,
// the shared transport ordinals, the busy rule beside writes, and the failure codes. No worker or
// process starts here.
import { describe, expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support.ts';
import type { CalculateRequest, CalculateResult } from '../../supervisor/calculation-types';
import type { WorkbookSupervisor } from '../../supervisor/supervisor';
import type { OpenedSession, SessionResult } from '../../supervisor/supervisor-types';
import type { WriteRequest, WriteResult } from '../../supervisor/writer-types';
import type { OpenSummary } from '../../workbook/protocol';
import type { CalculationReplySuccess } from '../../workbook-wire/calculation-reply';
import { attachWorkbookEdits } from '../supervised-edits.ts';
import { chunks, ok } from './support.ts';

const GENERATION = 'fedcba9876543210fedcba9876543210';
const OPS = ['workbook.edit', 'workbook.read', 'workbook.calculate'] as const;

const summary = (revision: number): OpenSummary => ({
  revision,
  generation: 0,
  sheets: 1,
  formulaCells: null,
  workbookStale: false,
  staleSheets: 0,
  calcMode: 'manual',
  evaluations: 0,
});

const reply = (revision: number, sequence = 1): CalculationReplySuccess => ({
  ok: true,
  revision,
  resultSequence: sequence,
  generation: GENERATION,
  writerToken: 1,
  contentDigest: 'ab'.repeat(32),
  run: 'full',
  counts: {
    current: 1,
    errors: 0,
    unsupported: 1,
    missing: 0,
    participants: 0,
    evaluations: 1,
    passes: 1,
    steps: 2,
    visits: 3,
    invalidated: 1,
    reused: 0,
    held: 0,
  },
  diagnostic: 'unsupported-formula',
});

class FakeSupervisor {
  servesResult(_session: number, _revision: number, sequence: number, writerToken?: number) {
    return this.resident && sequence === 1 && writerToken === 1;
  }
  resident = true;
  restoreRevision = 1;
  readonly opens: { input: boolean; signal: AbortSignal | undefined }[] = [];
  readonly calls: CalculateRequest[] = [];
  onCalculate: ((input: CalculateRequest) => Promise<CalculateResult> | CalculateResult) | null =
    null;
  onOpen: (() => Promise<void>) | null = null;

  async open(request: {
    input?: { chunks: AsyncIterable<Uint8Array> };
    signal?: AbortSignal;
  }): Promise<SessionResult<OpenedSession>> {
    this.opens.push({ input: request.input !== undefined, signal: request.signal });
    if (request.input !== undefined) for await (const _chunk of request.input.chunks);
    else await this.onOpen?.();
    this.resident = true;
    const revision = request.input === undefined ? this.restoreRevision : 1;
    return {
      ok: true,
      value: {
        mode: request.input === undefined ? 'restore' : 'new',
        workbook: summary(revision),
        writerGeneration: GENERATION,
      },
    };
  }

  async calculate(input: CalculateRequest): Promise<CalculateResult> {
    this.calls.push(input);
    if (!this.resident) return { ok: false, reason: 'not-resident' };
    if (this.onCalculate !== null) return this.onCalculate(input);
    return { ok: true, reply: reply(input.calculation.revision), writerToken: 1, joined: false };
  }

  async write(_input: WriteRequest): Promise<WriteResult> {
    return { ok: false, reason: 'session-busy' };
  }
  cancel(): void {}
  async closeSession() {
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
  const token = f.grant(f.a, { operations: [...OPS] });
  const open = async () =>
    ok(
      await access.open({
        token,
        tenant: f.a.tenant,
        principal: 'user-1',
        document: f.a.document,
        upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
      })
    ).handle;
  const input = (revision: number, signal?: AbortSignal) => ({
    revision,
    job: 'explicit',
    mode: 'manual',
    scope: { kind: 'workbook' },
    ...(signal === undefined ? {} : { signal }),
  });
  return { f, supervisor, access, token, open, input };
}

describe('attachWorkbookEdits: calculate adapter', () => {
  test('control: the request carries the writer generation and a new transport ordinal', async () => {
    const s = start();
    const handle = await s.open();
    const done = ok(await s.access.calculate(handle, s.token, s.input(1)));
    expect(done).toMatchObject({ revision: 1, resultSequence: 1, run: 'full', joined: false });
    expect(done.counts.unsupported).toBe(1);
    expect(done.diagnostic).toBe('unsupported-formula');
    expect(s.supervisor.calls[0]).toMatchObject({
      tenant: 1,
      workbook: 2,
      session: 1,
      request: 1,
      generation: GENERATION,
      calculation: { revision: 1, job: 'explicit', mode: 'manual', scope: { kind: 'workbook' } },
    });
    // A private host uses the launch number together with the sequence in its next view.
    expect(done.writerToken).toBe(1);
    expect(Object.keys(done)).not.toContain('contentDigest');
    expect(s.f.authority.counters().activeDecisions).toBe(0);
  });

  test('a run without a resident session restores it once, with the session signal', async () => {
    const s = start();
    const handle = await s.open();
    s.supervisor.resident = false;
    const host = new AbortController();
    s.supervisor.onOpen = async () => host.abort();
    const result = await s.access.calculate(handle, s.token, s.input(1, host.signal));
    // The host stopped its run during the restore. The restore itself was not cancelled.
    expect(result).toMatchObject({ ok: false, failure: 'cancelled' });
    const restore = s.supervisor.opens[1];
    expect(restore?.input).toBe(false);
    expect(restore?.signal?.aborted).toBe(false);
    s.supervisor.onOpen = null;
    s.supervisor.resident = false;
    ok(await s.access.calculate(handle, s.token, s.input(1)));
    expect(s.supervisor.opens).toHaveLength(3);
  });

  test('a restore at another revision runs nothing', async () => {
    const s = start();
    const handle = await s.open();
    s.supervisor.resident = false;
    s.supervisor.restoreRevision = 2;
    expect(await s.access.calculate(handle, s.token, s.input(1))).toMatchObject({
      ok: false,
      failure: 'backend-failed',
    });
    expect(s.supervisor.calls).toHaveLength(1);
  });

  test('supervisor reasons map to fixed host codes', async () => {
    const s = start();
    const handle = await s.open();
    const cases: [CalculateResult, object][] = [
      [{ ok: false, reason: 'revision-mismatch' }, { failure: 'stale-revision' }],
      [{ ok: false, reason: 'session-busy' }, { failure: 'busy' }],
      [{ ok: false, reason: 'aborted' }, { failure: 'cancelled' }],
      [{ ok: false, reason: 'preempted' }, { failure: 'preempted' }],
      [{ ok: false, reason: 'cpu-budget' }, { failure: 'cpu-budget' }],
      [
        { ok: false, reason: 'lease-lost', calculation: 'writer-token-mismatch' },
        { failure: 'lease-lost', calculation: 'writer-token-mismatch' },
      ],
      [
        { ok: false, reason: 'calculation-refused', calculation: 'unknown-sheet' },
        { failure: 'calculation-refused', calculation: 'unknown-sheet' },
      ],
      [
        { ok: false, reason: 'calculation-failed', calculation: 'unavailable' },
        { failure: 'calculation-unavailable', calculation: 'unavailable' },
      ],
      [{ ok: false, reason: 'admission', admission: 'retry-rate' }, { failure: 'retry-rate' }],
    ];
    for (const [given, expected] of cases) {
      s.supervisor.onCalculate = () => given;
      expect(await s.access.calculate(handle, s.token, s.input(1))).toMatchObject({
        ok: false,
        ...expected,
      });
    }
    expect(s.f.authority.counters().activeDecisions).toBe(0);
  });

  test('a run is refused beside a write in flight, and a host abort stops it', async () => {
    const s = start();
    const handle = await s.open();
    let release!: () => void;
    s.supervisor.write = () =>
      new Promise<WriteResult>((resolve) => {
        release = () => resolve({ ok: false, reason: 'session-busy' });
      });
    const write = s.access.write(handle, s.token, new Uint8Array([1]));
    expect(await s.access.calculate(handle, s.token, s.input(1))).toMatchObject({
      ok: false,
      failure: 'busy',
    });
    release();
    await write;
    const host = new AbortController();
    s.supervisor.onCalculate = (request) =>
      new Promise((resolve) => {
        request.signal.addEventListener('abort', () => resolve({ ok: false, reason: 'aborted' }));
        host.abort();
      });
    expect(await s.access.calculate(handle, s.token, s.input(1, host.signal))).toMatchObject({
      ok: false,
      failure: 'cancelled',
    });
  });
});
