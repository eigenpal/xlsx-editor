/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Supervised saves (server-workbook-calculation task 2.4; design section 5, "Save and recovery";
// sections 7 and 8 for delivery) against a tiny trusted supervisor double: the request that the
// supervisor gets, the grant at each stage, typed refusals with offers, revocation before
// publication and delivery, and the release of the copy on every end. No worker starts here, and
// no workbook bytes are read: the copy is a few synthetic bytes.

import { describe, expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support.ts';
import type { SaveRequest, SaveResult } from '../../supervisor/save-types';
import type { WorkbookSupervisor } from '../../supervisor/supervisor';
import type { OpenedSession, SessionResult } from '../../supervisor/supervisor-types';
import type { WriteRequest, WriteResult } from '../../supervisor/writer-types';
import type { SavedHeader } from '../../workbook-wire/save-types';
import type { OpenSummary } from '../../workbook/protocol';
import { createWorkbookEditAccess } from '../access.ts';
import type { SaveAccessResult, SavedCopy } from '../copy-types.ts';
import { CopyDeliveryError } from '../delivered-copy.ts';
import { MAX_SAVE_OUTPUT_BYTES } from '../limits.ts';
import { attachWorkbookEdits } from '../supervised-edits.ts';
import { attachWorkbookReads } from '../supervised-reads.ts';
import { chunks, ok, tick } from './support.ts';

const GENERATION = '0123456789abcdef0123456789abcdef';
const SAVE = ['workbook.edit', 'workbook.read', 'output.deliver'] as const;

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

function header(revision: number, bytes: number, extra: Partial<SavedHeader> = {}): SavedHeader {
  return {
    ok: true,
    revision,
    caches: 'current',
    incomplete: false,
    written: 2,
    unresolved: 0,
    listed: [],
    uncached: 0,
    bytes,
    sha256: 'a'.repeat(64),
    ...extra,
  };
}

/** A copy of `sizes` chunks. Each read asks the save's delivery check first, as a slot read does. */
function copyOf(request: SaveRequest, sizes: readonly number[], events: string[]) {
  let releases = 0;
  async function* read(): AsyncGenerator<Uint8Array> {
    for (let i = 0; i < sizes.length; i += 1) {
      if (!request.checkDelivery()) throw new Error('delivery refused');
      events.push(`read:${i}`);
      yield new Uint8Array(sizes[i]!).fill(i + 1);
    }
  }
  return {
    delivery: {
      chunks: read(),
      async release() {
        releases += 1;
        events.push('release');
      },
    },
    releases: () => releases,
  };
}

/** The supervisor members that the editable adapter uses, with a scripted save. */
class SaveSupervisor {
  revision = 1;
  resident = true;
  readonly events: string[] = [];
  readonly saves: SaveRequest[] = [];
  readonly copies: ReturnType<typeof copyOf>[] = [];
  /** The chunk sizes of the next copy. */
  sizes: number[] = [3, 2];
  /** Replaces the scripted save. */
  onSave: ((request: SaveRequest) => Promise<SaveResult> | SaveResult) | null = null;
  onWrite: ((input: WriteRequest) => WriteResult) | null = null;

  async open(request: {
    session: number;
    input?: { chunks: AsyncIterable<Uint8Array> };
  }): Promise<SessionResult<OpenedSession>> {
    if (request.input !== undefined) for await (const _chunk of request.input.chunks);
    this.resident = true;
    return {
      ok: true,
      value: {
        mode: request.input === undefined ? 'restore' : 'new',
        workbook: summary(this.revision),
        writerGeneration: GENERATION,
      },
    };
  }

  async save(request: SaveRequest): Promise<SaveResult> {
    this.saves.push(request);
    this.events.push('save');
    if (!this.resident) return { ok: false, reason: 'not-resident' };
    if (this.onSave !== null) return this.onSave(request);
    if (!request.checkExecution() || !request.checkPublication()) {
      return { ok: false, reason: 'aborted' };
    }
    return this.copy(request);
  }

  /** A complete copy of the current sizes. */
  copy(request: SaveRequest, extra: Partial<SavedHeader> = {}): SaveResult {
    const copy = copyOf(request, this.sizes, this.events);
    this.copies.push(copy);
    const bytes = this.sizes.reduce((a, b) => a + b, 0);
    return { ok: true, header: header(request.revision, bytes, extra), delivery: copy.delivery };
  }

  async write(input: WriteRequest): Promise<WriteResult> {
    if (this.onWrite !== null) return this.onWrite(input);
    return { ok: false, reason: 'write-failed' } as WriteResult;
  }

  submit() {
    return { ok: false, reason: 'closed', admission: 'none', residency: 'none' } as const;
  }

  cancel(): void {}
  async closeSession() {
    this.events.push('close');
    return { ok: true, value: undefined } as const;
  }
  isReleased(): boolean {
    return false;
  }
  ownerForgotten(): boolean {
    return false;
  }
}

function start(operations: readonly string[] = SAVE, options = {}) {
  const f = fixture();
  const supervisor = new SaveSupervisor();
  const access = attachWorkbookEdits(
    f.authority,
    supervisor as unknown as WorkbookSupervisor,
    options
  );
  const token = f.grant(f.a, { operations: [...operations] as never });
  async function opened() {
    const result = await access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
    });
    return ok(result).handle;
  }
  const input = (extra: Record<string, unknown> = {}) => ({
    kind: 'plain',
    unattended: false,
    revision: 1,
    maxOutputBytes: 1024,
    signal: new AbortController().signal,
    ...extra,
  });
  const decisions = () => f.authority.counters().activeDecisions;
  return { f, supervisor, access, token, opened, input, decisions };
}

function saved(result: SaveAccessResult): SavedCopy {
  if (!result.ok) throw new Error(`Expected a copy, got ${result.failure} at ${result.stage}.`);
  return result.value;
}

function refusedWith(result: SaveAccessResult, failure: string, stage?: string) {
  expect(result.ok).toBe(false);
  if (result.ok) return undefined;
  expect(result.failure).toBe(failure as never);
  if (stage !== undefined) expect(result.stage).toBe(stage as never);
  return result;
}

/** Reads the whole copy, or gives the refusal that ended it. */
async function readAll(copy: SavedCopy): Promise<Uint8Array[] | CopyDeliveryError> {
  const out: Uint8Array[] = [];
  try {
    for await (const chunk of copy.chunks) out.push(chunk);
    return out;
  } catch (error) {
    if (error instanceof CopyDeliveryError) return error;
    throw error;
  }
}

describe('supervised saves', () => {
  test('control: a plain save delivers the copy once, then releases it', async () => {
    const s = start();
    const handle = await s.opened();
    const copy = saved(await s.access.save(handle, s.token, s.input()));
    expect(copy.status).toEqual({
      revision: 1,
      caches: 'current',
      incomplete: false,
      written: 2,
      unresolved: 0,
      listed: [],
      uncached: 0,
      bytes: 5,
      sha256: 'a'.repeat(64),
    });
    // The copy holds the status, the chunks and two methods: no key, handle, grant or token.
    expect(Object.keys(copy).sort()).toEqual(['chunks', 'refusal', 'release', 'status']);
    const read = await readAll(copy);
    expect(read).toEqual([new Uint8Array([1, 1, 1]), new Uint8Array([2, 2])]);
    expect(copy.refusal()).toBeNull();
    expect(s.supervisor.copies[0]!.releases()).toBe(1);
    await copy.release();
    expect(s.supervisor.copies[0]!.releases()).toBe(1);
    expect(s.decisions()).toBe(0);
    // The request names the session, the revision and the writer generation of the open, and
    // the caller's choices. It carries no token, grant, principal or document.
    const request = s.supervisor.saves[0]!;
    expect(Object.keys(request).sort()).toEqual(
      [
        'checkDelivery',
        'checkExecution',
        'checkPublication',
        'generation',
        'kind',
        'maxOutputBytes',
        'request',
        'revision',
        'session',
        'signal',
        'tenant',
        'unattended',
        'workbook',
      ].sort()
    );
    expect(request).toMatchObject({
      revision: 1,
      generation: GENERATION,
      kind: 'plain',
      unattended: false,
      maxOutputBytes: 1024,
    });
    expect(JSON.stringify(Object.values(request))).not.toContain(s.token);
    // The checks are valid only while their stage runs.
    expect([request.checkExecution(), request.checkPublication(), request.checkDelivery()]).toEqual(
      [false, false, false]
    );
    const counters = s.access.counters();
    expect(counters.saves).toEqual({
      saves: 1,
      savesRefused: 0,
      backendSaves: 1,
      copiesDelivered: 1,
      copiesCompleted: 1,
      copiesStopped: 0,
      copiesReleased: 1,
      chunksDelivered: 2,
      bytesDelivered: 5,
      savesActive: 0,
    });
    // A save holds two decisions (`workbook.read`, `output.deliver`); each check confirms both.
    // Delivery: once after the save, then for each of the two chunks before the pull, inside the
    // slot read (the supervisor callback) and after the pull, then before and after the final
    // pull: 2 * (1 + 3 + 3 + 2) = 18, after the 2 of the open. Publication: the supervisor
    // callback and the check after the await, 2 * 2, after the 2 of the open.
    expect(counters.stageChecks.delivery).toBe(2 + 18);
    expect(counters.stageChecks.publication).toBe(2 + 4);
  });

  test('the caller input is checked before admission', async () => {
    const s = start();
    const handle = await s.opened();
    const admissions = s.access.counters().stageChecks.admission;
    const cases: [Record<string, unknown>, string][] = [
      [{ kind: 'after-calculation' }, 'invalid-request'],
      [{ unattended: 'no' }, 'invalid-request'],
      [{ revision: 0 }, 'invalid-request'],
      [{ maxOutputBytes: 0 }, 'invalid-request'],
      [{ maxOutputBytes: 1.5 }, 'invalid-request'],
      [{ maxOutputBytes: MAX_SAVE_OUTPUT_BYTES + 1 }, 'limit-exceeded'],
      [{ signal: undefined }, 'invalid-request'],
      [{ kind: 'stale-save', unattended: true }, 'unattended-stale'],
      [{ revision: 2 }, 'stale-revision'],
    ];
    for (const [extra, failure] of cases) {
      refusedWith(await s.access.save(handle, s.token, s.input(extra)), failure, 'admission');
    }
    refusedWith(await s.access.save(handle, s.token, null), 'invalid-request', 'admission');
    const aborted = new AbortController();
    aborted.abort();
    refusedWith(
      await s.access.save(handle, s.token, s.input({ signal: aborted.signal })),
      'cancelled',
      'admission'
    );
    expect(s.access.counters().stageChecks.admission).toBe(admissions);
    expect(s.supervisor.saves).toHaveLength(0);
    // The bound of 1 GiB itself is accepted.
    saved(await s.access.save(handle, s.token, s.input({ maxOutputBytes: MAX_SAVE_OUTPUT_BYTES })));
  });

  test('a save needs output.deliver, and calculate-and-save also workbook.calculate', async () => {
    const plainOnly = start(['workbook.edit', 'workbook.read']);
    const handle = await plainOnly.opened();
    refusedWith(
      await plainOnly.access.save(handle, plainOnly.token, plainOnly.input()),
      'operation-not-granted',
      'admission'
    );
    const s = start();
    const second = await s.opened();
    refusedWith(
      await s.access.save(second, s.token, s.input({ kind: 'calculate-and-save' })),
      'operation-not-granted',
      'admission'
    );
    expect(s.supervisor.saves).toHaveLength(0);
    const full = start([...SAVE, 'workbook.calculate']);
    const third = await full.opened();
    const copy = saved(
      await full.access.save(third, full.token, full.input({ kind: 'calculate-and-save' }))
    );
    expect(full.supervisor.saves[0]!.kind).toBe('calculate-and-save');
    await copy.release();
    expect(full.decisions()).toBe(0);
    // Another principal of the same tenant cannot save the session.
    const other = full.f.authority.issueGrant({
      tenant: full.f.a.tenant,
      principal: 'user-2',
      scope: { document: full.f.a.document, operations: [...SAVE] },
      expiresAt: full.f.clock.time + 60_000,
    });
    if (!other.ok) throw new Error('grant');
    refusedWith(
      await full.access.save(third, other.value.token, full.input()),
      'wrong-principal',
      'admission'
    );
  });

  test('refusals are typed, and offers are checked', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.onSave = () => ({
      ok: false,
      reason: 'calculation-required',
      offers: ['calculate-and-save', 'stale-save'],
    });
    const attended = refusedWith(
      await s.access.save(handle, s.token, s.input()),
      'calculation-required',
      'execution'
    );
    expect(attended?.offers).toEqual(['calculate-and-save', 'stale-save']);
    const unattended = refusedWith(
      await s.access.save(handle, s.token, s.input({ unattended: true })),
      'calculation-required'
    );
    // An unattended caller cannot ask for a stale save, so it is not offered one.
    expect(unattended?.offers).toEqual(['calculate-and-save']);
    s.supervisor.onSave = () =>
      ({
        ok: false,
        reason: 'calculation-required',
        offers: ['unknown', 'stale-save', 'stale-save'],
      }) as never;
    expect(
      refusedWith(await s.access.save(handle, s.token, s.input()), 'calculation-required')?.offers
    ).toEqual(['stale-save']);
    const mapped: [SaveResult, string][] = [
      [{ ok: false, reason: 'save-capacity' }, 'save-capacity'],
      [{ ok: false, reason: 'lease-lost' }, 'lease-lost'],
      [{ ok: false, reason: 'too-large' }, 'too-large'],
      [{ ok: false, reason: 'revision-mismatch' }, 'stale-revision'],
      [{ ok: false, reason: 'session-busy' }, 'busy'],
      [{ ok: false, reason: 'cpu-budget' }, 'cpu-budget'],
      [{ ok: false, reason: 'admission', admission: 'quarantined' }, 'quarantined'],
      [{ ok: false, reason: 'execution-denied' }, 'backend-failed'],
    ];
    for (const [result, failure] of mapped) {
      s.supervisor.onSave = () => result;
      const refused = refusedWith(await s.access.save(handle, s.token, s.input()), failure);
      expect(refused?.offers).toBeUndefined();
    }
    s.supervisor.onSave = () => {
      throw new Error('supervisor fault');
    };
    refusedWith(await s.access.save(handle, s.token, s.input()), 'backend-failed', 'execution');
    expect(s.decisions()).toBe(0);
    expect(s.access.counters().saves?.savesActive).toBe(0);
  });

  test('a revocation before publication refuses and releases the copy', async () => {
    const s = start();
    const handle = await s.opened();
    // A supervisor that ignores the publication check: the facade checks after the await too.
    s.supervisor.onSave = (request) => {
      expect(request.checkExecution()).toBe(true);
      s.f.authority.revokeGrant(s.token);
      expect(request.checkPublication()).toBe(false);
      return s.supervisor.copy(request);
    };
    refusedWith(await s.access.save(handle, s.token, s.input()), 'revoked', 'publication');
    expect(s.supervisor.copies[0]!.releases()).toBe(1);
    await tick();
    expect(s.decisions()).toBe(0);
    expect(s.access.counters().saves).toMatchObject({ copiesDelivered: 0, copiesReleased: 1 });
  });

  test('a revocation after the result stops the first read and releases the copy', async () => {
    const s = start();
    const handle = await s.opened();
    const copy = saved(await s.access.save(handle, s.token, s.input()));
    s.f.authority.revokeGrant(s.token);
    const read = await readAll(copy);
    expect(read).toBeInstanceOf(CopyDeliveryError);
    expect(read).toMatchObject({ failure: 'revoked', stage: 'delivery' });
    expect(copy.refusal()).toEqual({ failure: 'revoked', stage: 'delivery' });
    expect(s.supervisor.events).not.toContain('read:0');
    expect(s.supervisor.copies[0]!.releases()).toBe(1);
    expect(s.decisions()).toBe(0);
    // Every later read gives the same refusal, never a short end.
    await expect(copy.chunks[Symbol.asyncIterator]().next()).rejects.toThrow(CopyDeliveryError);
  });

  test('a revocation between chunks ends the delivery', async () => {
    const s = start();
    const handle = await s.opened();
    const copy = saved(await s.access.save(handle, s.token, s.input()));
    const iterator = copy.chunks[Symbol.asyncIterator]();
    expect((await iterator.next()).value).toEqual(new Uint8Array([1, 1, 1]));
    s.f.authority.revokeGrant(s.token);
    await expect(iterator.next()).rejects.toMatchObject({ failure: 'revoked' });
    expect(s.supervisor.copies[0]!.releases()).toBe(1);
    expect(s.access.counters().saves).toMatchObject({ copiesStopped: 1, bytesDelivered: 3 });
  });

  test('the delivery ends at a chunk error, a length mismatch or a malformed header', async () => {
    const s = start();
    const handle = await s.opened();
    // Shorter than the header.
    s.supervisor.onSave = (request) => s.supervisor.copy(request, { bytes: 6 });
    let copy = saved(await s.access.save(handle, s.token, s.input()));
    expect(await readAll(copy)).toMatchObject({ failure: 'delivery-failed' });
    // Longer than the header: refused at the first chunk past it.
    s.supervisor.onSave = (request) => s.supervisor.copy(request, { bytes: 4 });
    copy = saved(await s.access.save(handle, s.token, s.input()));
    const iterator = copy.chunks[Symbol.asyncIterator]();
    expect((await iterator.next()).done).toBe(false);
    await expect(iterator.next()).rejects.toMatchObject({ failure: 'delivery-failed' });
    // A chunk source that fails.
    s.supervisor.onSave = (request) => ({
      ok: true,
      header: header(request.revision, 5),
      delivery: {
        chunks: (async function* () {
          yield new Uint8Array(1);
          throw new Error('slot read failed');
        })(),
        release: async () => {
          s.supervisor.events.push('release');
        },
      },
    });
    copy = saved(await s.access.save(handle, s.token, s.input()));
    expect(await readAll(copy)).toMatchObject({ failure: 'delivery-failed' });
    // Headers that do not fit the request: another revision, a bound, a digest, a position.
    for (const extra of [
      { revision: 2 },
      { bytes: 2048 },
      { bytes: 0 },
      { sha256: 'A'.repeat(64) },
      { caches: 'all' },
      { listed: [{ sheet: 0, row: 0, col: 0, reason: 'free text' }] },
    ] as Partial<SavedHeader>[]) {
      s.supervisor.onSave = (request) => s.supervisor.copy(request, extra);
      refusedWith(await s.access.save(handle, s.token, s.input()), 'backend-failed', 'publication');
    }
    expect(s.supervisor.events.filter((e) => e === 'release')).toHaveLength(9);
    expect(s.decisions()).toBe(0);
    expect(s.access.counters().saves?.savesActive).toBe(0);
  });

  test('the deadline releases a copy that the host does not read', async () => {
    const s = start(SAVE, { saveLimits: { maxDeliveryMs: 5 } });
    const handle = await s.opened();
    const copy = saved(await s.access.save(handle, s.token, s.input()));
    await new Promise((done) => setTimeout(done, 20));
    expect(copy.refusal()).toEqual({ failure: 'delivery-expired', stage: 'delivery' });
    expect(s.supervisor.copies[0]!.releases()).toBe(1);
    expect(await readAll(copy)).toMatchObject({ failure: 'delivery-expired' });
    expect(s.decisions()).toBe(0);
  });

  test('a pull that never answers ends at the deadline', async () => {
    const s = start(SAVE, { saveLimits: { maxDeliveryMs: 5 } });
    const handle = await s.opened();
    let released = 0;
    s.supervisor.onSave = (request) => ({
      ok: true,
      header: header(request.revision, 5),
      delivery: {
        chunks: { [Symbol.asyncIterator]: () => ({ next: () => new Promise<never>(() => {}) }) },
        release: async () => {
          released += 1;
        },
      },
    });
    const copy = saved(await s.access.save(handle, s.token, s.input()));
    expect(await readAll(copy)).toMatchObject({ failure: 'delivery-expired' });
    expect(released).toBe(1);
  });

  test('a close, the host signal, a host release or an early break end the delivery', async () => {
    const s = start();
    let handle = await s.opened();
    let copy = saved(await s.access.save(handle, s.token, s.input()));
    expect(ok(await s.access.close(handle))).toBeUndefined();
    expect(copy.refusal()).toEqual({ failure: 'session-closed', stage: 'delivery' });
    // The copy is released before the backend session closes.
    expect(s.supervisor.events.slice(-2)).toEqual(['release', 'close']);

    handle = await s.opened();
    const host = new AbortController();
    copy = saved(await s.access.save(handle, s.token, s.input({ signal: host.signal })));
    host.abort();
    expect(copy.refusal()).toEqual({ failure: 'cancelled', stage: 'delivery' });

    copy = saved(await s.access.save(handle, s.token, s.input()));
    await copy.release();
    expect(await readAll(copy)).toMatchObject({ failure: 'cancelled' });

    copy = saved(await s.access.save(handle, s.token, s.input()));
    for await (const _chunk of copy.chunks) break;
    expect(copy.refusal()).toEqual({ failure: 'cancelled', stage: 'delivery' });
    expect(s.supervisor.copies.every((c) => c.releases() === 1)).toBe(true);
    expect(s.decisions()).toBe(0);
  });

  test('a host abort during the save reaches the supervisor signal', async () => {
    const s = start();
    const handle = await s.opened();
    const host = new AbortController();
    s.supervisor.onSave = async (request) => {
      host.abort();
      expect(request.signal.aborted).toBe(true);
      return { ok: false, reason: 'aborted' };
    };
    refusedWith(
      await s.access.save(handle, s.token, s.input({ signal: host.signal })),
      'cancelled'
    );
  });

  test('a save runs alone in its session', async () => {
    const s = start();
    const handle = await s.opened();
    let finish!: (result: SaveResult) => void;
    s.supervisor.onSave = () =>
      new Promise((done) => {
        finish = done;
      });
    const pending = s.access.save(handle, s.token, s.input());
    await tick();
    refusedWith(await s.access.save(handle, s.token, s.input()), 'busy', 'admission');
    const read = await s.access.read(handle, s.token, {
      revision: 1,
      generation: 0,
      sheet: 0,
      area: { r0: 0, c0: 0, r1: 0, c1: 0 },
      maxCells: 1,
      after: null,
    });
    expect(read).toMatchObject({ ok: false, failure: 'busy' });
    finish(s.supervisor.copy(s.supervisor.saves[0]!));
    const copy = saved(await pending);
    // In delivery: no second save of the session; a second iteration is refused.
    refusedWith(await s.access.save(handle, s.token, s.input()), 'busy', 'admission');
    const iterator = copy.chunks[Symbol.asyncIterator]();
    await expect(copy.chunks[Symbol.asyncIterator]().next()).rejects.toMatchObject({
      failure: 'busy',
    });
    const first = iterator.next();
    await expect(iterator.next()).rejects.toMatchObject({ failure: 'busy' });
    expect((await first).done).toBe(false);
    expect((await iterator.next()).done).toBe(false);
    expect((await iterator.next()).done).toBe(true);
    s.supervisor.onSave = null;
    saved(await s.access.save(handle, s.token, s.input()));
  });

  test('a save restores a missing session once, at its revision only', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.resident = false;
    const copy = saved(await s.access.save(handle, s.token, s.input()));
    // One transport ordinal for the save, sent again after the restore.
    expect(s.supervisor.saves.map((r) => r.request)).toEqual([1, 1]);
    await copy.release();
    s.supervisor.resident = false;
    s.supervisor.revision = 3;
    // A restored session at another revision takes no save: the backend refuses it.
    refusedWith(await s.access.save(handle, s.token, s.input()), 'backend-failed', 'execution');
    expect(s.supervisor.saves).toHaveLength(3);
  });

  test('an uncertain session refuses saves', async () => {
    const s = start();
    const handle = await s.opened();
    s.supervisor.onWrite = (input) => {
      input.checkCommit();
      return { ok: false, reason: 'uncertain' } as WriteResult;
    };
    const written = await s.access.write(handle, s.token, new Uint8Array([1]));
    expect(written).toMatchObject({ ok: false, failure: 'uncertain' });
    refusedWith(await s.access.save(handle, s.token, s.input()), 'uncertain', 'admission');
  });

  test('the earlier facades keep their shape', async () => {
    const f = fixture();
    const reads = attachWorkbookReads(
      f.authority,
      new SaveSupervisor() as unknown as WorkbookSupervisor
    );
    expect('save' in reads).toBe(false);
    expect(reads.counters().saves).toBeUndefined();
    const supervisor = new SaveSupervisor();
    const edits = createWorkbookEditAccess({
      host: f.authority,
      backend: {
        parseRead: () => null,
        open: async () => ({ ok: false, failure: 'refused' }),
        read: async () => ({ ok: false, failure: 'refused' }),
        close: async () => {},
        write: async () => ({ ok: false, failure: 'refused' }),
        save: () => supervisor.save({} as SaveRequest),
      } as never,
    });
    expect('save' in edits).toBe(false);
    expect(edits.counters().saves).toBeUndefined();
    expect(() =>
      attachWorkbookEdits(f.authority, new SaveSupervisor() as unknown as WorkbookSupervisor, {
        saveLimits: { maxDeliveryMs: 60_001 },
      })
    ).toThrow(RangeError);
  });
});
