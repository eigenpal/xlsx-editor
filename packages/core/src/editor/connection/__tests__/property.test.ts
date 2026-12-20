// Property checks of the controller against the model writer and channel: delayed and lost
// messages, input while offline, cancellation at any time, busy replies, foreign writes, slow
// readers and other opens of the workbook (generation changes). Each run is seeded and bounded.
//
// After every step: at most eight pending inputs and 512 KiB, at most four held pages, no send
// while the channel is down, no settled input sent again, each input applied at most once and
// settled at most once, and a confirmed input applied. After a fair drain: every input settled
// exactly once, and no input settled as refused or cancelled was applied.

import { describe, expect, test } from 'bun:test';
import { mulberry32, World } from './model.ts';

const VIEW = { top: 0, left: 0, bottom: 9, right: 4 };

interface Mix {
  readonly steps: number;
  readonly reopen: number;
  readonly drop: number;
  readonly weather: { busy: number; foreign: number; repeatPage: number };
}

function run(seed: number, mix: Mix) {
  const rand = mulberry32(seed);
  const w = new World(rand);
  w.weather = mix.weather;
  w.step(() => w.c.setView('Items', VIEW));
  w.step(() => w.c.connect());
  for (let i = 0; i < mix.steps; i += 1) {
    const r = rand();
    if (r < 0.2) w.step(() => w.submit());
    else if (r < 0.42) w.step(() => w.deliverToHost());
    else if (r < 0.64) w.step(() => w.deliverToClient());
    else if (r < 0.7) w.step(() => w.scheduler.advance(500 + Math.floor(rand() * 9_000)));
    else if (r < 0.75) {
      // The oldest pending input is often in flight; any other id can be queued, kept or gone.
      const ids = [...w.submitted.keys()];
      const id = rand() < 0.5 ? w.c.pending()[0]?.inputId : ids[Math.floor(rand() * ids.length)];
      if (id !== undefined) w.step(() => w.c.cancel(id));
    } else if (r < 0.75 + mix.drop) w.step(() => (w.up ? w.channelDown() : w.channelUp()));
    else if (r < 0.75 + mix.drop + mix.reopen) {
      w.host.reopen();
      if (rand() < 0.5) w.step(() => w.channelDown());
    } else if (r < 0.83) w.step(() => (rand() < 0.5 ? w.c.pauseViews() : w.c.resumeViews()));
    else if (r < 0.86) w.step(() => w.foreignWrite());
    else if (r < 0.88) {
      const phase = w.c.status().phase;
      if (phase === 'failed' || phase === 'resync-required') w.step(() => w.c.resync());
    } else if (r < 0.9) w.step(() => w.c.calculate());
    else if (r < 0.91) w.step(() => w.c.discardQueued());
    else if (r < 0.93)
      w.step(() => w.c.setView('Items', { ...VIEW, top: Math.floor(rand() * 50), bottom: 60 }));
    else w.step(() => w.deliverToClient());
  }
  const drained = w.drain(4_000);
  w.finalChecks();
  return { w, drained };
}

const SEEDS = Array.from({ length: 40 }, (_, i) => 1_000 + i * 7);

describe('properties of the controller under a delayed channel', () => {
  test('delayed input, lost channels and busy replies: every bound and ticket holds', () => {
    for (const seed of SEEDS) {
      const { w, drained } = run(seed, {
        steps: 500,
        reopen: 0,
        drop: 0.04,
        weather: { busy: 0.3, foreign: 0.02, repeatPage: 0.05 },
      });
      expect({ seed, faults: w.faults }).toEqual({ seed, faults: [] });
      expect(drained).toBeLessThan(4_000);
      expect(w.maxSendsPerStep).toBeLessThanOrEqual(8);
    }
  });

  test('generation changes keep old input for correction and never replay it', () => {
    let changed = 0;
    for (const seed of SEEDS) {
      const { w } = run(seed + 1, {
        steps: 500,
        reopen: 0.02,
        drop: 0.02,
        weather: { busy: 0.15, foreign: 0.01, repeatPage: 0 },
      });
      expect({ seed, faults: w.faults }).toEqual({ seed, faults: [] });
      changed += [...w.settled.values()].filter((s) => s.reason === 'generation-changed').length;
      expect(w.c.status().generation).toBe(w.host.generation);
    }
    // The runs reach the case that they check.
    expect(changed).toBeGreaterThan(0);
  });

  test('the runs reach cancellation, refusals and resends', () => {
    const outcomes = new Map<string, number>();
    for (const seed of SEEDS.slice(0, 10)) {
      const { w } = run(seed, {
        steps: 500,
        reopen: 0.01,
        drop: 0.03,
        weather: { busy: 0.3, foreign: 0.02, repeatPage: 0 },
      });
      for (const s of w.settled.values()) {
        const key = `${s.outcome}${s.cancelRequested ? '+cancel' : ''}`;
        outcomes.set(key, (outcomes.get(key) ?? 0) + 1);
      }
      const events = new Set(w.c.trace().records.map((r) => r.event));
      expect(events.size).toBeGreaterThan(3);
    }
    for (const key of ['confirmed', 'cancelled', 'kept', 'confirmed+cancel'])
      expect(outcomes.get(key) ?? 0).toBeGreaterThan(0);
  });
});

describe('bounded pending progress', () => {
  test('a fair channel settles every input; the pending bound holds and the steps stay linear', () => {
    const rand = mulberry32(42);
    const w = new World(rand);
    w.step(() => w.c.setView('Items', VIEW));
    w.step(() => w.c.connect());
    const INPUTS = 200;
    let steps = 0;
    let refused = 0;
    let maxPending = 0;
    while (w.submitted.size < INPUTS && steps < INPUTS * 40) {
      steps += 1;
      const before = w.submitted.size;
      // The editor offers input as fast as intake takes it; a full queue refuses, never drops.
      w.step(() => w.submit());
      if (w.submitted.size === before) refused += 1;
      maxPending = Math.max(maxPending, w.c.status().pending);
      for (let i = 0; i < 1 + Math.floor(rand() * 3); i += 1) {
        w.step(() => w.deliverToHost());
        w.step(() => w.deliverToClient());
      }
    }
    expect(w.submitted.size).toBe(INPUTS);
    expect(steps).toBeLessThan(INPUTS * 40);
    expect(refused).toBeGreaterThan(0);
    expect(maxPending).toBe(8);
    const drained = w.drain(INPUTS * 20);
    w.finalChecks();
    expect(w.faults).toEqual([]);
    expect(drained).toBeLessThan(INPUTS * 20);
    expect(w.settled.size).toBe(INPUTS);
    expect(w.c.status()).toMatchObject({ pending: 0, pendingBytes: 0, phase: 'online' });
    // Every fifth input is a store refusal at the model writer; every other one is confirmed.
    const confirmed = [...w.settled.values()].filter((s) => s.outcome === 'confirmed').length;
    expect(confirmed).toBe(INPUTS - INPUTS / 5);
  });

  test('a disposed session settles each waiting ticket once and sends no more', () => {
    for (const seed of SEEDS.slice(0, 10)) {
      const rand = mulberry32(seed);
      const w = new World(rand);
      w.step(() => w.c.connect());
      for (let i = 0; i < 60; i += 1) {
        const r = rand();
        if (r < 0.4) w.step(() => w.submit());
        else if (r < 0.7) w.step(() => w.deliverToHost());
        else w.step(() => w.deliverToClient());
      }
      const waiting = w.c.status().pending;
      const settledBefore = w.settled.size;
      w.step(() => {
        w.c.dispose();
        w.disposed = true;
      });
      const disposed = [...w.settled.values()].filter((s) => s.outcome === 'disposed').length;
      expect(disposed).toBe(waiting);
      expect(w.settled.size).toBe(settledBefore + waiting);
      w.step(() => w.scheduler.advance(120_000));
      while (w.toHost.length > 0) w.step(() => w.deliverToHost());
      while (w.toClient.length > 0) w.step(() => w.deliverToClient());
      expect(w.scheduler.timers.size).toBe(0);
      expect(w.faults).toEqual([]);
    }
  });
});
