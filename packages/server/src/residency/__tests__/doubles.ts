/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Trusted test doubles for the residency tests: a tiny in-memory region store with fault controls,
// a tiny profile and recording lifecycle hooks. Nothing here runs a process or touches a real file.
import { createHash } from 'node:crypto';
import type {
  CheckpointContext,
  CheckpointOutcome,
  ExitContext,
  ExitOutcome,
  HandoffContext,
  HandoffOutcome,
  LaunchContext,
  LaunchOutcome,
  ResidencyHooks,
} from '../hooks.ts';
import { resolveResidencyProfile, type ResidencyProfile } from '../limits.ts';
import { ResidencyManager, type ResidencyEvent } from '../manager.ts';
import { checkRange, layoutFor, type RegionLayout, type RegionStore } from '../region-store.ts';
import { StorageLedger } from '../storage-ledger.ts';

/** The design layout scaled down: 4 KiB active, 1 KiB idle, 4 KiB save, 16 KiB total. */
export function tinyProfile(lower: Record<string, number> = {}): ResidencyProfile {
  const r = resolveResidencyProfile({
    activeStorageBytes: 4096,
    idleStorageBytes: 1024,
    saveSlotBytes: 4096,
    totalStorageBytes: 16384,
    ioChunkBytes: 256,
    idleWorkerTimeoutMs: 1000,
    idleRetentionMs: 5000,
    ...lower,
  });
  if (!r.ok) throw new Error(`profile ${r.field}`);
  return r.profile;
}

/** At most 64 KiB, so a test cannot allocate a large buffer through this double. */
export class MemoryRegionStore implements RegionStore {
  readonly layout: RegionLayout;
  readonly bytes: Uint8Array;
  /** Fault controls. */
  failWritesAfterBytes = -1;
  failZero = false;
  writeDelay: Promise<void> | null = null;
  writtenBytes = 0;
  syncs = 0;

  constructor(layout: RegionLayout) {
    if (layout.totalBytes > 64 * 1024) throw new RangeError('test store too large');
    this.layout = layout;
    this.bytes = new Uint8Array(layout.totalBytes);
  }

  async write(region: number, offset: number, data: Uint8Array): Promise<void> {
    const r = checkRange(this.layout, region, offset, data.byteLength);
    if (this.writeDelay !== null) await this.writeDelay;
    if (
      this.failWritesAfterBytes >= 0 &&
      this.writtenBytes + data.byteLength > this.failWritesAfterBytes
    ) {
      throw new Error('injected write failure');
    }
    this.bytes.set(data, r.start + offset);
    this.writtenBytes += data.byteLength;
  }

  async read(region: number, offset: number, into: Uint8Array): Promise<void> {
    const r = checkRange(this.layout, region, offset, into.byteLength);
    into.set(this.bytes.subarray(r.start + offset, r.start + offset + into.byteLength));
  }

  async zero(region: number, length: number): Promise<void> {
    const r = checkRange(this.layout, region, 0, length);
    if (this.failZero) throw new Error('injected zero failure');
    this.bytes.fill(0, r.start, r.start + length);
  }

  async sync(): Promise<void> {
    this.syncs++;
  }

  /** True when every byte of the region is zero. */
  regionIsZero(region: number): boolean {
    const r = this.layout.regions[region];
    return this.bytes.subarray(r.start, r.start + r.length).every((b) => b === 0);
  }
}

export const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

type Call =
  | { hook: 'launch'; mode: LaunchContext['mode']; session: number; checkpointBytes: number | null }
  | { hook: 'checkpoint'; session: number }
  | { hook: 'exit'; session: number; reason: ExitContext['reason'] }
  | { hook: 'handoff'; session: number; reason: HandoffContext['reason'] };

/**
 * Recording hooks. Each launch writes a small synthetic input, each checkpoint appends a synthetic
 * checkpoint and reports its true digest. Tests override one behavior at a time.
 */
export class FakeHooks implements ResidencyHooks {
  readonly calls: Call[] = [];
  /** The latest launch number per session, as the isolation owner would keep it. */
  readonly launches = new Map<number, number>();
  launchOutcome: () => LaunchOutcome = () => ({ kind: 'launched', isolationVerified: true });
  exitOutcome: () => ExitOutcome = () => ({ kind: 'reclaimed' });
  handoffOutcome: () => HandoffOutcome = () => ({ kind: 'handed-off' });
  /** Replaces the checkpoint result. Receives the honest result. */
  checkpointFilter: (honest: CheckpointOutcome) => CheckpointOutcome = (x) => x;
  checkpointBytes = 300;
  revision = 3;
  /** Synthetic bytes seen at the last restore launch. */
  restored: Uint8Array | null = null;
  onCheckpoint: (() => void) | null = null;

  async launch(c: LaunchContext): Promise<LaunchOutcome> {
    this.launches.set(c.session, c.launch);
    this.calls.push({
      hook: 'launch',
      mode: c.mode,
      session: c.session,
      checkpointBytes: c.checkpoint?.extent.length ?? null,
    });
    if (c.mode === 'new') {
      const r = await c.storage.append(new Uint8Array(64).fill(7));
      if (!r.ok) throw new Error(r.reason);
    }
    if (c.mode === 'restore' && c.checkpoint !== null) {
      const { offset, length } = c.checkpoint.extent;
      const out = new Uint8Array(length);
      for (let at = 0; at < length; at += 256) {
        const r = await c.storage.read(offset + at, Math.min(256, length - at));
        if (!r.ok) throw new Error(r.reason);
        out.set(r.value, at);
      }
      this.restored = out;
    }
    return this.launchOutcome();
  }

  async checkpoint(c: CheckpointContext): Promise<CheckpointOutcome> {
    this.calls.push({ hook: 'checkpoint', session: c.session });
    this.onCheckpoint?.();
    const data = new Uint8Array(this.checkpointBytes);
    for (let i = 0; i < data.length; i++) data[i] = (i * 31 + c.session) & 0xff;
    let offset = -1;
    for (let at = 0; at < data.length; at += 256) {
      const r = await c.storage.append(data.subarray(at, Math.min(at + 256, data.length)));
      if (!r.ok) return { kind: 'failed' };
      if (offset < 0) offset = r.value.offset;
    }
    const synced = await c.storage.sync();
    if (!synced.ok) return { kind: 'failed' };
    return this.checkpointFilter({
      kind: 'durable',
      revision: this.revision,
      replayBoundary: 1,
      extent: { offset, length: data.length },
      sha256: sha256(data),
    });
  }

  async exit(c: ExitContext): Promise<ExitOutcome> {
    this.calls.push({ hook: 'exit', session: c.session, reason: c.reason });
    return this.exitOutcome();
  }

  async handoff(c: HandoffContext): Promise<HandoffOutcome> {
    this.calls.push({ hook: 'handoff', session: c.session, reason: c.reason });
    return this.handoffOutcome();
  }

  launchOf(session: number): number {
    return this.launches.get(session) ?? 0;
  }

  count(hook: Call['hook']): number {
    return this.calls.filter((c) => c.hook === hook).length;
  }
}

export function harness(lower: Record<string, number> = {}) {
  const profile = tinyProfile(lower);
  const store = new MemoryRegionStore(layoutFor(profile));
  const ledger = new StorageLedger(store, profile.ioChunkBytes);
  const hooks = new FakeHooks();
  const clock = { ms: 0 };
  const events: ResidencyEvent[] = [];
  const manager = new ResidencyManager({
    profile,
    ledger,
    hooks,
    now: () => clock.ms,
    onEvent: (e) => events.push(e),
  });
  return { profile, store, ledger, hooks, clock, events, manager };
}

/** Distinct synthetic identities, far from any count, so a leak is visible in serialized output. */
export const key = (n: number) => ({
  tenant: 700_001 + n,
  workbook: 800_001 + n,
  session: 900_001 + n,
});
