/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Synthetic fixtures for the read-session facade: a fake backend that the test holds at each
// await, small host uploads, and the real host authority from the authority test fixture.

import { expect } from 'bun:test';
import {
  countingRandom,
  fixture,
  HOUR,
  value,
  type Fixture,
} from '../../authority/__tests__/support.ts';
import type { GrantToken } from '../../authority/identity.ts';
import type { AuthorityStage } from '../../authority/types.ts';
import { createWorkbookReadAccess, type WorkbookReadAccess } from '../access.ts';
import type { WorkbookAccessLimits } from '../limits.ts';
import type {
  AccessFailure,
  AccessResult,
  BackendKey,
  BackendOpenResult,
  BackendReadResult,
  BackendUpload,
  OpenReadInput,
  OwnerKey,
  WorkbookReadBackend,
} from '../types.ts';

export interface Summary {
  readonly bytes: number;
}
export interface ReadRequest {
  readonly row: number;
}
export interface Page {
  readonly row: number;
  readonly session: number;
}

export interface Deferred {
  readonly promise: Promise<void>;
  resolve(): void;
}

export function deferred(): Deferred {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

/** Resolves when `promise` resolves or `signal` aborts. A backend that ends late still replies. */
function settle(promise: Promise<void>, signal: AbortSignal): Promise<void> {
  return new Promise((done) => {
    if (signal.aborted) done();
    signal.addEventListener('abort', () => done(), { once: true });
    void promise.then(done);
  });
}

type Fault = 'open' | 'read' | 'parse' | 'close' | 'discard' | 'release';

export class FakeBackend implements WorkbookReadBackend<Summary, ReadRequest, Page> {
  epoch = 1;
  revision = 7;
  /** Read only the first chunk, then report success. */
  stopEarly = false;
  /** Replaces the open result, for malformed replies. */
  openReply: BackendOpenResult<Summary> | null = null;
  holdOpen: Deferred | null = null;
  holdRead: Deferred | null = null;
  readonly faults = new Set<Fault>();
  readonly log: string[] = [];
  readonly opens: BackendKey[] = [];
  readonly reads: BackendKey[] = [];
  readonly closes: BackendKey[] = [];
  readonly discarded: Page[] = [];
  readonly received: Uint8Array[] = [];
  readonly signals: AbortSignal[] = [];
  /** The session keys that `parseRead` received. */
  readonly parsedKeys: BackendKey[] = [];
  /** Recoveries before each read reply. Each one calls `checkExecution` before its retry. */
  retries = 0;
  /** Runs at each recovery, before the retry check: a test revokes or closes here. */
  onRecovery: (() => void) | null = null;
  /** The last `checkExecution` that a read received. */
  lastCheck: (() => boolean) | null = null;
  /** Launch steps of each open, after the upload. Each one calls `checkExecution` first. */
  launches = 0;
  /** Runs at each launch step, before its check: a test revokes or closes here. */
  onLaunch: (() => void) | null = null;
  /** The last `checkExecution` that an open received. */
  lastOpenCheck: (() => boolean) | null = null;

  parseRead(input: unknown, key: BackendKey): ReadRequest | null {
    this.parsedKeys.push(key);
    if (this.faults.has('parse')) throw new Error('synthetic parse fault');
    if (typeof input !== 'object' || input === null) return null;
    const row: unknown = (input as { row?: unknown }).row;
    if (typeof row !== 'number' || !Number.isSafeInteger(row) || row < 0 || row >= 1000)
      return null;
    return Object.freeze({ row });
  }

  async open(
    key: BackendKey,
    upload: BackendUpload,
    signal: AbortSignal,
    checkExecution?: () => boolean
  ): Promise<BackendOpenResult<Summary>> {
    this.log.push(`open:${key.session}`);
    this.opens.push(key);
    this.signals.push(signal);
    this.lastOpenCheck = checkExecution ?? null;
    if (this.faults.has('open')) throw new Error('synthetic open fault');
    let bytes = 0;
    for await (const chunk of upload.chunks) {
      this.received.push(chunk);
      bytes += chunk.byteLength;
      if (this.stopEarly) break;
    }
    for (let step = 0; step < this.launches; step += 1) {
      this.onLaunch?.();
      this.log.push(`launch:${key.session}`);
      // A refused step stops the open. The reason here is generic on purpose.
      if (checkExecution?.() !== true) return { ok: false, failure: 'cancelled' };
    }
    if (this.holdOpen !== null) await settle(this.holdOpen.promise, signal);
    this.log.push(`opened:${key.session}`);
    return (
      this.openReply ?? { ok: true, epoch: this.epoch, revision: this.revision, summary: { bytes } }
    );
  }

  async read(
    key: BackendKey,
    request: ReadRequest,
    signal: AbortSignal,
    checkExecution?: () => boolean
  ): Promise<BackendReadResult<Page>> {
    this.log.push(`read:${key.session}`);
    this.reads.push(key);
    this.signals.push(signal);
    this.lastCheck = checkExecution ?? null;
    if (this.faults.has('read')) throw new Error('synthetic read fault');
    const hold = this.holdRead;
    if (hold !== null) await settle(hold.promise, signal);
    for (let retry = 0; retry < this.retries; retry += 1) {
      this.onRecovery?.();
      this.log.push(`retry:${key.session}`);
      // A refused retry stops the read. The reason here is generic on purpose.
      if (checkExecution?.() !== true) return { ok: false, failure: 'cancelled' };
    }
    this.log.push(`replied:${key.session}`);
    return {
      ok: true,
      epoch: this.epoch,
      revision: this.revision,
      page: Object.freeze({ row: request.row, session: key.session }),
    };
  }

  discard(page: Page): void {
    this.discarded.push(page);
    if (this.faults.has('discard')) throw new Error('synthetic discard fault');
  }

  /** Holds each close until resolved: a close that the backend does not answer. */
  holdClose: Deferred | null = null;
  /** Session ordinals that the backend released on its own, such as by an idle expiry. */
  readonly releasedSessions = new Set<number>();
  /** The keys that `isReleased` received, in order. */
  readonly releaseChecks: BackendKey[] = [];
  /** Runs inside `isReleased`, before it answers: a test reenters the facade here. */
  onReleaseCheck: ((key: BackendKey) => void) | null = null;

  async close(key: BackendKey): Promise<void> {
    this.log.push(`close:${key.session}`);
    this.closes.push(key);
    if (this.holdClose !== null) await this.holdClose.promise;
    if (this.faults.has('close')) throw new Error('synthetic close fault');
  }

  isReleased(key: BackendKey): boolean {
    this.releaseChecks.push(key);
    this.onReleaseCheck?.(key);
    if (this.faults.has('release')) throw new Error('synthetic release check fault');
    return this.releasedSessions.has(key.session);
  }

  /** The owners that `ownerForgotten` received, in order. */
  readonly ownerChecks: OwnerKey[] = [];
  /** The answer for each owner. `null`: the backend remembers every owner. */
  forgets: ((owner: OwnerKey) => boolean) | null = null;

  ownerForgotten(owner: OwnerKey): boolean {
    this.ownerChecks.push(owner);
    // The answer as given, so the facade sees a non-boolean answer too.
    return (this.forgets?.(owner) ?? false) as boolean;
  }
}

/** A host upload of small chunks. `after(i)` runs when the consumer pulls past chunk `i`. */
export async function* chunks(
  sizes: readonly number[],
  after?: (index: number) => void
): AsyncGenerator<Uint8Array> {
  for (let i = 0; i < sizes.length; i += 1) {
    yield new Uint8Array(sizes[i]!).fill(i + 1);
    after?.(i);
  }
}

export interface Setup {
  readonly f: Fixture;
  readonly backend: FakeBackend;
  readonly access: WorkbookReadAccess<Summary, Page>;
  readonly token: GrantToken;
  input(override?: Partial<OpenReadInput>): OpenReadInput;
  /** A grant of another principal on tenant A's document. */
  otherPrincipal(): GrantToken;
  /** Every decision released, no read in flight. */
  expectSettled(): void;
}

export function setup(options: { limits?: Partial<WorkbookAccessLimits> } = {}): Setup {
  const f = fixture();
  const backend = new FakeBackend();
  const access = createWorkbookReadAccess<Summary, ReadRequest, Page>({
    host: f.authority,
    backend,
    random: countingRandom('g'),
    limits: options.limits,
  });
  const token = f.grant(f.a, {});
  return {
    f,
    backend,
    access,
    token,
    input(override = {}) {
      return {
        token,
        tenant: f.a.tenant,
        principal: 'user-1',
        document: f.a.document,
        upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
        ...override,
      };
    },
    otherPrincipal() {
      return value(
        f.authority.issueGrant({
          tenant: f.a.tenant,
          principal: 'user-2',
          scope: { document: f.a.document, operations: ['workbook.read'] },
          expiresAt: f.clock.time + HOUR,
        })
      ).token;
    },
    expectSettled() {
      expect(f.authority.counters().activeDecisions).toBe(0);
      expect(access.counters().readsInFlight).toBe(0);
    },
  };
}

export function ok<T>(result: AccessResult<T>): T {
  if (!result.ok) throw new Error(`Expected acceptance, got ${result.failure} at ${result.stage}.`);
  return result.value;
}

export function failed<T>(
  result: AccessResult<T>,
  failure: AccessFailure,
  stage?: AuthorityStage
): void {
  expect(result.ok).toBe(false);
  if (!result.ok) {
    expect(result.failure).toBe(failure);
    if (stage !== undefined) expect(result.stage).toBe(stage);
  }
}

/** Lets pending microtasks and timers run. */
export const tick = (): Promise<void> => new Promise((done) => setTimeout(done, 0));
