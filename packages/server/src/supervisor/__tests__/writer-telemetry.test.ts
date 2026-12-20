/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The writer events of the supervisor telemetry (server diagnostics, "Account for each boundary",
// writer and save rows; task 8.2). Each writer counter moves with exactly one event, before the
// sink runs, so a sink that throws or is absent changes no count but `observerFailures`.
import { describe, expect, test } from 'bun:test';
import { type SupervisorEvent, SupervisorTelemetry } from '../telemetry';

const EVENTS: readonly SupervisorEvent[] = [
  {
    kind: 'journal-appended',
    writer: 1,
    action: 1,
    job: 1,
    origin: 1,
    command: 'edit',
    outcome: 'accepted',
    history: 'added',
    atMs: 1,
    worker: 1,
    revision: 2,
    sequence: 1,
    bytes: 40,
  },
  {
    kind: 'writer-answered',
    writer: 1,
    action: 1,
    job: 1,
    origin: 1,
    atMs: 1,
    worker: 1,
    command: 'edit',
    answer: 'committed',
    outcome: 'accepted',
    revision: 2,
    history: 'added',
    code: 'none',
  },
  {
    kind: 'writer-answered',
    writer: 1,
    action: 2,
    job: 2,
    origin: 2,
    atMs: 2,
    worker: 1,
    command: 'undo',
    answer: 'committed',
    outcome: 'no-op',
    revision: 2,
    history: 'cleared',
    code: 'none',
  },
  {
    kind: 'writer-answered',
    writer: 1,
    action: 3,
    job: 3,
    origin: 1,
    atMs: 2,
    worker: 1,
    command: 'edit',
    answer: 'duplicate',
    outcome: 'none',
    revision: 2,
    history: 'none',
    code: 'none',
  },
  {
    kind: 'writer-answered',
    writer: 1,
    action: 4,
    job: 4,
    origin: null,
    atMs: 3,
    worker: 1,
    command: 'none',
    answer: 'refused',
    outcome: 'none',
    revision: 2,
    history: 'none',
    code: 'request-reused',
  },
  {
    kind: 'save-ended',
    writer: 1,
    action: 5,
    atMs: 4,
    outcome: 'saved',
    revision: 2,
    bytes: 900,
    caches: 'none',
  },
  {
    kind: 'save-ended',
    writer: 1,
    action: 6,
    atMs: 4,
    outcome: 'too-large',
    revision: null,
    bytes: null,
    caches: null,
  },
  {
    kind: 'writer-replayed',
    writer: 1,
    atMs: 5,
    worker: 2,
    mode: 'recover',
    revision: 2,
    commands: 3,
  },
];

const WRITER_COUNTS = {
  journalAppends: 1,
  writesAccepted: 1,
  writesNoOp: 1,
  writesDuplicate: 1,
  writesRefused: 1,
  saves: 2,
  savesSaved: 1,
  replays: 1,
  replayedCommands: 3,
};

const snapshot = (t: SupervisorTelemetry) =>
  t.snapshot({ residents: 0, activeOperations: 0, jobs: 0, unconfirmedReclaims: 0 });

describe('the writer events of the supervisor telemetry', () => {
  test('each counter moves with its event, and the sink receives each event as it is', () => {
    const seen: SupervisorEvent[] = [];
    const t = new SupervisorTelemetry((e) => seen.push(e));
    for (const e of EVENTS) t.emit(e);
    expect(seen).toEqual([...EVENTS]);
    expect(snapshot(t).events).toMatchObject({ ...WRITER_COUNTS, observerFailures: 0 });
  });

  test('a sink that throws, or no sink, leaves every writer count the same', () => {
    const throwing = new SupervisorTelemetry(() => {
      throw new Error('observer');
    });
    const none = new SupervisorTelemetry(undefined);
    for (const e of EVENTS) {
      throwing.emit(e);
      none.emit(e);
    }
    expect(snapshot(throwing).events).toMatchObject({
      ...WRITER_COUNTS,
      observerFailures: EVENTS.length,
    });
    expect(snapshot(none).events).toMatchObject({ ...WRITER_COUNTS, observerFailures: 0 });
  });

  test('a sink that emits again from inside its call is counted once for each event', () => {
    let depth = 0;
    const t: SupervisorTelemetry = new SupervisorTelemetry((e) => {
      if (depth > 0 || e.kind !== 'journal-appended') return;
      depth += 1;
      t.emit({ ...e, sequence: e.sequence + 1 });
      depth -= 1;
    });
    t.emit(EVENTS[0]!);
    expect(snapshot(t).events.journalAppends).toBe(2);
  });
});
