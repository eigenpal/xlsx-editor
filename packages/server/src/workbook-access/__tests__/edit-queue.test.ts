/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The write queue of an editable session: arrival order, no read beside a write, bounded size,
// and an answer or a typed refusal for each queued write, also through a close or a dispose.

import { describe, expect, test } from 'bun:test';
import { deferred, failed, ok, tick } from './support.ts';
import { command, editSetup } from './edit-support.ts';

describe('write queue', () => {
  test('writes of a session run one at a time, in arrival order', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.holdWrite = deferred();
    const first = s.access.write(handle, s.token, command(1));
    const second = s.access.write(handle, s.token, command(2));
    const third = s.access.write(handle, s.token, command(3));
    await tick();
    expect(s.backend.log.filter((line) => line.startsWith('write'))).toEqual(['write:1:1']);
    expect(s.access.counters().edits?.writesPending).toBe(3);
    // A read beside a queued write is refused before any backend work.
    failed(await s.access.read(handle, s.token, { row: 1 }), 'busy', 'admission');
    const hold = s.backend.holdWrite;
    s.backend.holdWrite = null;
    hold.resolve();
    const results = [ok(await first), ok(await second), ok(await third)];
    expect(results.map((result) => result.revision)).toEqual([8, 9, 10]);
    expect(s.backend.log.filter((line) => line.startsWith('wr'))).toEqual([
      'write:1:1',
      'wrote:1:1',
      'write:1:2',
      'wrote:1:2',
      'write:1:3',
      'wrote:1:3',
    ]);
    expect(s.backend.writes.map((call) => call.request.revision)).toEqual([7, 8, 9]);
    expect(s.backend.reads).toHaveLength(0);
    ok(await s.access.read(handle, s.token, { row: 1 }));
    s.expectSettled();
  });

  test('a write waits for the reads in flight', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.holdRead = deferred();
    const reading = s.access.read(handle, s.token, { row: 1 });
    const writing = s.access.write(handle, s.token, command(1));
    await tick();
    expect(s.backend.writes).toHaveLength(0);
    s.backend.holdRead.resolve();
    expect(ok(await reading).revision).toBe(7);
    expect(ok(await writing).revision).toBe(8);
    expect(s.backend.log.slice(-4)).toEqual(['read:1', 'replied:1', 'write:1:1', 'wrote:1:1']);
  });

  test('a full queue refuses at admission, per session and for the facade', async () => {
    const s = editSetup({ editLimits: { maxWritesPerSession: 2, maxWritesTotal: 3 } });
    const handle = await s.opened();
    s.backend.holdWrite = deferred();
    const held = [
      s.access.write(handle, s.token, command(1)),
      s.access.write(handle, s.token, command(2)),
    ];
    failed(await s.access.write(handle, s.token, command(3)), 'busy', 'admission');
    // A second session takes the last facade slot.
    const tokenB = s.f.grant(s.f.b, { operations: ['workbook.edit', 'workbook.read'] });
    const openedB = ok(
      await s.access.open(
        s.input({ token: tokenB, tenant: s.f.b.tenant, document: s.f.b.document })
      )
    );
    held.push(s.access.write(openedB.handle, tokenB, command(4)));
    failed(await s.access.write(openedB.handle, tokenB, command(5)), 'busy', 'admission');
    expect(s.access.counters().edits).toMatchObject({ writesPending: 3, writesRefused: 2 });
    s.backend.holdWrite.resolve();
    s.backend.holdWrite = null;
    for (const result of await Promise.all(held)) ok(result);
    // Sessions do not wait for each other: the write of B ran beside the first write of A.
    expect(s.backend.writes.map((call) => call.request.bytes[0])).toEqual([1, 4, 2]);
    s.expectSettled();
  });

  test('a close ends the queue: no write is dropped, none commits after the close', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.holdWrite = deferred();
    const first = s.access.write(handle, s.token, command(1));
    const second = s.access.write(handle, s.token, command(2));
    await tick();
    const closing = s.access.close(handle);
    // The held write sees the abort. Its commit check refuses, so nothing is uncertain.
    failed(await first, 'session-closed', 'publication');
    failed(await second, 'session-closed', 'admission');
    ok(await closing);
    expect(s.backend.committed).toBe(0);
    expect(s.backend.writes).toHaveLength(1);
    expect(s.access.counters().edits).toMatchObject({
      writesAborted: 2,
      writesUncertain: 0,
      writesPending: 0,
    });
    expect(s.backend.log.at(-1)).toBe('close:1');
    s.expectSettled();
  });

  test('a close after the commit check is uncertain', async () => {
    const s = editSetup();
    const handle = await s.opened();
    let closing: Promise<unknown> | null = null;
    s.backend.afterCommit = () => {
      closing = s.access.close(handle);
    };
    failed(await s.access.write(handle, s.token, command(1)), 'uncertain', 'publication');
    ok((await closing!) as never);
    expect(s.access.counters().edits).toMatchObject({ writesAborted: 1, writesUncertain: 1 });
    s.expectSettled();
  });

  test('a dispose settles every queued write', async () => {
    const s = editSetup();
    const handle = await s.opened();
    s.backend.holdWrite = deferred();
    const writes = [1, 2, 3].map((id) => s.access.write(handle, s.token, command(id)));
    await tick();
    expect((await s.access.dispose()).retained).toBe(0);
    for (const result of await Promise.all(writes)) failed(result, 'session-closed');
    failed(await s.access.write(handle, s.token, command(4)), 'session-closed', 'admission');
    s.expectSettled();
  });

  test('a write from inside a backend callback waits, and a read from inside is busy', async () => {
    const s = editSetup();
    const handle = await s.opened();
    let nested: Promise<unknown> | null = null;
    let nestedRead: Promise<unknown> | null = null;
    s.backend.beforeCommit = () => {
      s.backend.beforeCommit = null;
      nested = s.access.write(handle, s.token, command(2));
      nestedRead = s.access.read(handle, s.token, { row: 1 });
    };
    expect(ok(await s.access.write(handle, s.token, command(1))).revision).toBe(8);
    failed((await nestedRead!) as never, 'busy', 'admission');
    expect(ok((await nested!) as never)).toMatchObject({ revision: 9 });
    expect(s.backend.writes.map((call) => call.request.bytes[0])).toEqual([1, 2]);
    s.expectSettled();
  });

  test('a write from inside a gate callback is queued behind the write that runs it', async () => {
    const s = editSetup();
    const handle = await s.opened();
    let nested: Promise<unknown> | null = null;
    const now = s.f.clock.now.bind(s.f.clock);
    s.f.clock.now = () => {
      if (nested === null && s.backend.writes.length === 1) {
        nested = s.access.write(handle, s.token, command(2));
      }
      return now();
    };
    ok(await s.access.write(handle, s.token, command(1)));
    expect(nested).not.toBeNull();
    ok((await nested!) as never);
    expect(s.backend.writes.map((call) => call.request.bytes[0])).toEqual([1, 2]);
    s.expectSettled();
  });
});
