/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The editable facade: open, write and the grant checks at each stage, the owned command copy,
// the session revision, and the `uncertain` end after a passing commit check.

import { describe, expect, test } from 'bun:test';
import { createWorkbookEditAccess, createWorkbookReadAccess } from '../access.ts';
import { DEFAULT_WORKBOOK_EDIT_LIMITS } from '../limits.ts';
import { WRITE_INPUT_MAX_BYTES } from '../../workbook-wire/write.ts';
import { HOUR } from '../../authority/__tests__/support.ts';
import { FakeBackend, chunks, deferred, failed, ok, setup, tick } from './support.ts';
import {
  EDIT,
  FakeEditBackend,
  GENERATION,
  command,
  editSetup,
  type EditSetup,
} from './edit-support.ts';

describe('editable open', () => {
  test('control: the handle carries the writer generation, after two admissions', async () => {
    const s = editSetup();
    const opened = ok(await s.access.open(s.input()));
    expect(opened.handle.generation).toBe(GENERATION);
    expect(opened.revision).toBe(7);
    const counters = s.access.counters();
    expect(counters.stageChecks).toEqual({
      admission: 2,
      // Two decisions: each check of the read-only open runs twice.
      staging: 14,
      execution: 2,
      publication: 2,
      delivery: 2,
    });
    expect(counters.edits).toEqual({
      writes: 0,
      writesRefused: 0,
      writesDelivered: 0,
      writesUncertain: 0,
      writesAborted: 0,
      backendWrites: 0,
      commitChecks: 0,
      writesPending: 0,
    });
    s.expectSettled();
  });

  test('an open needs workbook.edit and workbook.read', async () => {
    for (const operations of [['workbook.read'], ['workbook.edit']] as const) {
      const s = editSetup();
      const token = s.f.grant(s.f.a, { operations: [...operations] });
      failed(await s.access.open(s.input({ token })), 'operation-not-granted', 'admission');
      expect(s.backend.opens).toHaveLength(0);
      s.expectSettled();
    }
  });

  test('a generation that is not 32 lowercase hex closes the session', async () => {
    const bad = [undefined, '', GENERATION.toUpperCase(), GENERATION.slice(1), `${GENERATION}0`, 7];
    for (const generation of bad) {
      const s = editSetup();
      s.backend.generation = generation;
      failed(await s.access.open(s.input()), 'backend-failed', 'publication');
      expect(s.backend.closes).toHaveLength(1);
      expect(s.access.counters().sessionsOpen).toBe(0);
      s.expectSettled();
    }
  });

  test('a throwing generation getter is a malformed reply', async () => {
    const s = editSetup();
    const open = s.backend.open.bind(s.backend);
    s.backend.open = async (...args) => {
      const reply = await open(...args);
      return Object.defineProperty({ ...reply }, 'generation', {
        get() {
          throw new Error('synthetic getter');
        },
      });
    };
    failed(await s.access.open(s.input()), 'backend-failed', 'publication');
    s.expectSettled();
  });

  test('a read-only facade ignores a backend generation', async () => {
    const f = editSetup().f;
    const access = createWorkbookReadAccess({ host: f.authority, backend: new FakeEditBackend() });
    const token = f.grant(f.a, {});
    const opened = ok(
      await access.open({
        token,
        tenant: f.a.tenant,
        principal: 'user-1',
        document: f.a.document,
        upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
      })
    );
    expect(opened.handle.generation).not.toBe(GENERATION);
    expect(opened.handle.generation.startsWith('gen_')).toBe(true);
  });

  test('a read-only facade keeps its shape and its generation source', async () => {
    const s = setup();
    expect('write' in s.access).toBe(false);
    const opened = ok(await s.access.open(s.input()));
    expect(opened.handle.generation.startsWith('gen_')).toBe(true);
    const counters = s.access.counters();
    expect('edits' in counters).toBe(false);
    expect(counters.refusals.uncertain).toBe(0);
    expect(counters.refusals['write-capacity']).toBe(0);
    expect(Object.isFrozen(s.access)).toBe(true);
  });

  test('an edit backend needs a write method, and edit limits only go down', () => {
    const f = editSetup().f;
    expect(() =>
      createWorkbookEditAccess({ host: f.authority, backend: new FakeBackend() as never })
    ).toThrow(TypeError);
    for (const editLimits of [
      { maxWriteBytes: WRITE_INPUT_MAX_BYTES + 1 },
      { maxWritesTotal: 0 },
    ]) {
      expect(() =>
        createWorkbookEditAccess({ host: f.authority, backend: new FakeEditBackend(), editLimits })
      ).toThrow(RangeError);
    }
    // One backend has one facade, of either kind.
    const backend = new FakeEditBackend();
    createWorkbookReadAccess({ host: f.authority, backend });
    expect(() => createWorkbookEditAccess({ host: f.authority, backend })).toThrow(TypeError);
  });

  test('the design write size is the command limit', () => {
    expect(DEFAULT_WORKBOOK_EDIT_LIMITS.maxWriteBytes).toBe(WRITE_INPUT_MAX_BYTES);
  });
});

describe('write', () => {
  test('control: a write delivers its answer and moves the session revision', async () => {
    const s = editSetup();
    const handle = await s.opened();
    const before = s.access.counters().stageChecks;
    const result = ok(await s.access.write(handle, s.token, command(1)));
    expect(result).toEqual({
      revision: 8,
      answer: { kind: 'committed', request: 1 },
      summary: { bytes: 8 },
    });
    expect(Object.isFrozen(result)).toBe(true);
    const after = s.access.counters().stageChecks;
    // Two decisions at each stage. The commit check is one more publication check.
    expect(after.admission - before.admission).toBe(2);
    expect(after.staging - before.staging).toBe(2);
    expect(after.execution - before.execution).toBe(2);
    expect(after.publication - before.publication).toBe(4);
    expect(after.delivery - before.delivery).toBe(2);
    const call = s.backend.writes[0]!;
    expect(call.request.generation).toBe(GENERATION);
    expect(call.request.revision).toBe(7);
    expect(Object.isFrozen(call.request)).toBe(true);
    // A read now uses the new revision, and a second write builds on it.
    ok(await s.access.read(handle, s.token, { row: 1 }));
    expect(s.backend.parsedRevisions).toEqual([8]);
    ok(await s.access.write(handle, s.token, command(2)));
    expect(s.backend.writes[1]!.request.revision).toBe(8);
    expect(s.access.counters().edits).toMatchObject({
      writes: 2,
      writesDelivered: 2,
      backendWrites: 2,
      commitChecks: 2,
      writesRefused: 0,
    });
    // Each check is valid only while its write is in flight, and then checks nothing.
    const checks = s.access.counters().stageChecks;
    expect(call.checkCommit()).toBe(false);
    expect(call.checkExecution()).toBe(false);
    expect(s.access.counters().stageChecks).toEqual(checks);
    s.expectSettled();
  });

  test('the backend gets an owned copy of the command', async () => {
    const s = editSetup();
    const handle = await s.opened();
    const bytes = command(5, 8);
    const pending = s.access.write(handle, s.token, bytes);
    bytes.fill(9);
    ok(await pending);
    const received = s.backend.writes[0]!.request.bytes;
    expect([...received]).toEqual([5, 5, 5, 5, 5, 5, 5, 5]);
    expect(received).not.toBe(bytes);
    // A view of a larger buffer gives only its own bytes.
    const buffer = new Uint8Array(16).fill(3);
    buffer.set([6, 6], 4);
    ok(await s.access.write(handle, s.token, buffer.subarray(4, 6)));
    expect([...s.backend.writes[1]!.request.bytes]).toEqual([6, 6]);
  });

  test('a command that is not bytes, empty, detached or too large is refused', async () => {
    const s = editSetup({ editLimits: { maxWriteBytes: 8 } });
    const handle = await s.opened();
    const detached = command(1);
    structuredClone(detached.buffer, { transfer: [detached.buffer] });
    // An own length property is not the length.
    const lying = command(1, 9);
    Object.defineProperty(lying, 'length', { value: 1 });
    const hollow = Object.create(Uint8Array.prototype) as Uint8Array;
    for (const input of [
      null,
      'text',
      [1, 2],
      new Uint16Array(2),
      new DataView(new ArrayBuffer(2)),
      new Uint8Array(0),
      detached,
      hollow,
    ]) {
      failed(await s.access.write(handle, s.token, input), 'invalid-request', 'admission');
    }
    failed(await s.access.write(handle, s.token, command(1, 9)), 'limit-exceeded', 'admission');
    failed(await s.access.write(handle, s.token, lying), 'limit-exceeded', 'admission');
    ok(await s.access.write(handle, s.token, command(1, 8)));
    expect(s.backend.writes.at(-1)!.request.bytes).toHaveLength(8);
    expect(s.access.counters().edits).toMatchObject({
      writes: 11,
      writesRefused: 10,
      backendWrites: 1,
    });
    expect(s.access.counters().refusals['invalid-request']).toBe(8);
    s.expectSettled();
  });

  test('a session that the backend released is refused before any write', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.releasedSessions.add(1);
    failed(await s.access.write(handle, s.token, command(1)), 'session-released', 'admission');
    expect(s.backend.writes).toHaveLength(0);
    expect(s.access.counters().sessionsOpen).toBe(0);
  });

  test('unknown, copied and closed handles are refused', async () => {
    const s = editSetup();
    const handle = await s.opened();
    failed(
      await s.access.write({ ...handle }, s.token, command(1)),
      'unknown-session',
      'admission'
    );
    failed(await s.access.write(null as never, s.token, command(1)), 'unknown-session');
    ok(await s.access.close(handle));
    failed(await s.access.write(handle, s.token, command(1)), 'session-closed', 'admission');
    expect(s.backend.writes).toHaveLength(0);
  });

  test('a write needs workbook.edit and workbook.read of the session owner', async () => {
    const s = editSetup();
    const handle = await s.opened();
    for (const operations of [['workbook.read'], ['workbook.edit']] as const) {
      const token = s.f.grant(s.f.a, { operations: [...operations] });
      failed(await s.access.write(handle, token, command(1)), 'operation-not-granted', 'admission');
    }
    const other = s.f.authority.issueGrant({
      tenant: s.f.a.tenant,
      principal: 'user-2',
      scope: { document: s.f.a.document, operations: [...EDIT] },
      expiresAt: s.f.clock.time + 1000,
    });
    if (!other.ok) throw new Error('grant');
    failed(
      await s.access.write(handle, other.value.token, command(1)),
      'wrong-principal',
      'admission'
    );
    s.f.authority.revokeGrant(s.token);
    failed(await s.access.write(handle, s.token, command(1)), 'revoked', 'admission');
    expect(s.backend.writes).toHaveLength(0);
    s.expectSettled();
  });

  test('a refusal before the commit check is definite, not uncertain', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.beforeCommit = () => s.f.authority.revokeGrant(s.token);
    failed(await s.access.write(handle, s.token, command(1)), 'revoked', 'publication');
    expect(s.backend.committed).toBe(0);
    expect(s.access.counters().edits).toMatchObject({ commitChecks: 0, writesUncertain: 0 });
    // The session is not uncertain: a read with a new grant passes.
    const token = s.f.grant(s.f.a, { operations: [...EDIT] });
    ok(await s.access.read(handle, token, { row: 1 }));
    s.expectSettled();
  });

  test('an execution check that fails during the write stops it', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.writeRetries = 2;
    ok(await s.access.write(handle, s.token, command(1)));
    s.backend.writeRetries = 1;
    const execution = s.access.counters().stageChecks.execution;
    // Admission and the first execution check passed. Revoke before the retry.
    s.backend.beforeRetry = () => s.f.authority.revokeGrant(s.token);
    failed(await s.access.write(handle, s.token, command(2)), 'revoked', 'execution');
    // Two decisions at the check before the call; the first decision refuses at the retry.
    expect(s.access.counters().stageChecks.execution - execution).toBe(3);
    expect(s.backend.committed).toBe(8);
    expect(s.access.counters().edits?.writesUncertain).toBe(0);
    s.expectSettled();
  });

  test('a refusal after the commit check is uncertain, and blocks reads until a retry', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.afterCommit = () => s.f.authority.revokeGrant(s.token);
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain', 'publication');
    expect(s.backend.committed).toBe(8);
    s.backend.afterCommit = null;
    const token = s.f.grant(s.f.a, { operations: [...EDIT] });
    failed(await s.access.read(handle, token, { row: 1 }), 'uncertain', 'admission');
    // The retry of the same command is a duplicate at the durable revision.
    s.backend.commits = false;
    s.backend.writeReply = (call) => ({
      ok: true,
      epoch: 1,
      revision: 8,
      answer: { kind: 'duplicate', request: call.request.bytes[0]! },
      summary: { bytes: 8 },
    });
    const retried = ok(await s.access.write(handle, token, command(1)));
    expect(retried.revision).toBe(8);
    expect(s.backend.writes[1]!.request.revision).toBe(7);
    ok(await s.access.read(handle, token, { row: 1 }));
    expect(s.backend.parsedRevisions).toEqual([8]);
    expect(s.access.counters().edits).toMatchObject({ writesUncertain: 1, writesDelivered: 1 });
    expect(s.access.counters().refusals.uncertain).toBe(2);
    s.expectSettled();
  });

  test('a backend failure is uncertain only after a commit check or when the backend says so', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.commits = false;
    for (const [failure, expected] of [
      ['busy', 'busy'],
      ['write-capacity', 'write-capacity'],
      ['cpu-limit', 'cpu-limit'],
      ['worker', 'backend-failed'],
      ['free text', 'backend-failed'],
    ] as const) {
      s.backend.writeReply = () => ({ ok: false, failure });
      failed(await s.access.write(handle, s.token, command(1)), expected as never, 'execution');
      expect(s.access.counters().edits?.writesUncertain).toBe(0);
    }
    s.backend.writeReply = () => ({ ok: false, failure: 'uncertain' });
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain', 'execution');
    expect(s.access.counters().edits?.writesUncertain).toBe(1);
    // After a passing commit check every failure is uncertain.
    s.backend.commits = true;
    s.backend.writeReply = () => ({ ok: false, failure: 'busy' });
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain', 'execution');
    s.backend.writeFault = true;
    failed(await s.access.write(handle, s.token, command(1)), 'backend-failed', 'execution');
    expect(s.access.counters().edits?.writesUncertain).toBe(2);
    s.expectSettled();
  });

  test('a malformed reply is backend-failed, or uncertain after a commit check', async () => {
    const malformed = [
      undefined,
      { ok: true, epoch: -1, revision: 8, answer: {}, summary: {} },
      Object.assign(Object.create({ answer: {} }) as object, {
        ok: true,
        epoch: 1,
        revision: 8,
        summary: {},
      }),
      null,
      { ok: true },
      { ok: true, epoch: 1, revision: 8, answer: {} },
      { ok: true, epoch: 1, revision: 8, summary: {} },
      { ok: true, epoch: 1, revision: 8, answer: undefined, summary: {} },
      { ok: true, epoch: 1, revision: -1, answer: {}, summary: {} },
      { ok: true, epoch: 1, revision: '8', answer: {}, summary: {} },
      { ok: 'yes', epoch: 1, revision: 8, answer: {}, summary: {} },
      Object.defineProperty({ ok: true, epoch: 1, revision: 8, summary: {} }, 'answer', {
        get() {
          throw new Error('synthetic getter');
        },
        enumerable: true,
      }),
    ];
    for (const commits of [false, true]) {
      const s = editSetup();
      const handle = await s.opened();
      s.backend.commits = commits;
      for (const reply of malformed) {
        s.backend.writeReply = () => reply;
        failed(
          await s.access.write(handle, s.token, command(1)),
          commits ? 'uncertain' : 'backend-failed',
          'execution'
        );
      }
      s.expectSettled();
    }
  });

  test('another epoch or an earlier revision is not this session', async () => {
    for (const commits of [false, true]) {
      const s = editSetup();
      const handle = await s.opened();
      s.backend.commits = commits;
      for (const [epoch, revision] of [
        [2, 8],
        [1, 6],
      ]) {
        s.backend.writeReply = () => ({
          ok: true,
          epoch,
          revision,
          answer: { kind: 'duplicate', request: 1 },
          summary: { bytes: 0 },
        });
        failed(
          await s.access.write(handle, s.token, command(1)),
          commits ? 'uncertain' : 'session-reloaded',
          'publication'
        );
      }
      s.expectSettled();
    }
  });

  test('only a refusal for room at the known revision settles an uncertain write', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.commits = false;
    s.backend.writeReply = () => ({ ok: false, failure: 'uncertain' });
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain');
    // No revision, a later or an earlier one, a value that is not a count, or another failure
    // proves nothing about the uncertain write.
    for (const reply of [
      { ok: false, failure: 'write-capacity' },
      { ok: false, failure: 'write-capacity', revision: 8 },
      { ok: false, failure: 'write-capacity', revision: 6 },
      { ok: false, failure: 'write-capacity', revision: '7' },
      { ok: false, failure: 'busy', revision: 7 },
      { ok: false, failure: 'worker', revision: 7 },
    ]) {
      s.backend.writeReply = () => reply;
      // Without the proof a refusal for room is not definite: the host must keep the bytes.
      const expected = { busy: 'busy', worker: 'backend-failed' }[reply.failure] ?? 'uncertain';
      failed(await s.access.write(handle, s.token, command(1)), expected as never, 'execution');
      failed(await s.access.read(handle, s.token, { row: 1 }), 'uncertain');
    }
    // A refusal after a passing commit check is itself uncertain.
    s.backend.commits = true;
    s.backend.writeReply = () => ({ ok: false, failure: 'write-capacity', revision: 7 });
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain');
    failed(await s.access.read(handle, s.token, { row: 1 }), 'uncertain');
    s.backend.commits = false;
    failed(await s.access.write(handle, s.token, command(1)), 'write-capacity');
    ok(await s.access.read(handle, s.token, { row: 1 }));
    expect(s.backend.parsedRevisions).toEqual([7]);
    // A durable revision that the host does not know makes a settled session uncertain.
    s.backend.writeReply = () => ({ ok: false, failure: 'write-capacity', revision: 8 });
    failed(await s.access.write(handle, s.token, command(2)), 'uncertain', 'execution');
    failed(await s.access.read(handle, s.token, { row: 1 }), 'uncertain');
    s.expectSettled();
  });

  test('a revision that the worker does not vouch for keeps the session state', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.writeReply = () => ({ ok: false, failure: 'uncertain' });
    s.backend.commits = false;
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain');
    s.backend.writeReply = () => ({
      ok: true,
      epoch: 1,
      revision: null,
      answer: { kind: 'refused', request: 2 },
      summary: { bytes: 0 },
    });
    const answered = ok(await s.access.write(handle, s.token, command(2)));
    expect(answered.revision).toBe(7);
    // Still uncertain: the answer named no current revision.
    failed(await s.access.read(handle, s.token, { row: 1 }), 'uncertain');
    s.backend.writeReply = () => ({
      ok: true,
      epoch: 1,
      revision: 9,
      answer: { kind: 'refused', request: 3 },
      summary: { bytes: 9 },
    });
    expect(ok(await s.access.write(handle, s.token, command(3))).revision).toBe(9);
    s.backend.revision = 9;
    ok(await s.access.read(handle, s.token, { row: 1 }));
    expect(s.backend.parsedRevisions).toEqual([9]);
  });

  type Change = [string, (s: EditSetup) => void, string];
  const changes: Change[] = [
    ['revoked', (s) => s.f.authority.revokeGrant(s.token), 'revoked'],
    ['expired', (s) => s.f.clock.advance(HOUR + 1), 'expired'],
    [
      'narrowed',
      (s) => {
        const changed = s.f.authority.changeScope(s.token, {
          document: s.f.a.document,
          operations: ['workbook.edit'],
        });
        expect(changed.ok).toBe(true);
      },
      'operation-not-granted',
    ],
  ];
  for (const [name, change, code] of changes) {
    test(`${name} while the backend writes: definite before a commit, uncertain after`, async () => {
      const s = editSetup();
      const handle = await s.opened();
      s.backend.commits = false;
      s.backend.holdWrite = deferred();
      const writing = s.access.write(handle, s.token, command(1));
      await tick();
      change(s);
      s.backend.holdWrite.resolve();
      failed(await writing, code as never, 'publication');
      expect(s.access.counters().edits?.writesUncertain).toBe(0);
      s.expectSettled();

      const t = editSetup();
      const opened = await t.opened();
      t.backend.afterCommit = () => change(t);
      failed(await t.access.write(opened, t.token, command(1)), 'uncertain', 'publication');
      expect(t.access.counters().edits?.writesUncertain).toBe(1);
      t.expectSettled();
    });
  }
});
