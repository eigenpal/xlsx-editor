/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Synthetic fixtures for the editable facade: the fake backend of the read tests with a write
// method that the test holds at each step, and grants with workbook.edit and workbook.read.

import { expect } from 'bun:test';
import { countingRandom, fixture, type Fixture } from '../../authority/__tests__/support.ts';
import type { GrantToken } from '../../authority/identity.ts';
import { createWorkbookEditAccess, type WorkbookEditAccess } from '../access.ts';
import type { WorkbookAccessLimits, WorkbookEditLimits } from '../limits.ts';
import type {
  BackendKey,
  BackendOpenResult,
  BackendUpload,
  BackendWriteRequest,
  BackendWriteResult,
  OpenReadInput,
  WorkbookEditBackend,
} from '../types.ts';
import {
  FakeBackend,
  chunks,
  deferred,
  type Deferred,
  type Page,
  type ReadRequest,
  type Summary,
} from './support.ts';

export const GENERATION = '0123456789abcdef0123456789abcdef';
export const EDIT = ['workbook.edit', 'workbook.read'] as const;

export interface Answer {
  readonly kind: 'committed' | 'duplicate' | 'refused';
  readonly request: number;
}

type WriteReply = BackendWriteResult<Answer, Summary>;

/** One write as the backend saw it. */
export interface WriteCall {
  readonly key: BackendKey;
  readonly request: BackendWriteRequest;
  readonly signal: AbortSignal;
  readonly checkExecution: () => boolean;
  readonly checkCommit: () => boolean;
}

export class FakeEditBackend
  extends FakeBackend
  implements WorkbookEditBackend<Summary, ReadRequest, Page, Answer>
{
  generation: unknown = GENERATION;
  /** The revisions that `parseRead` received. */
  readonly parsedRevisions: number[] = [];
  readonly writes: WriteCall[] = [];
  /** Holds each write before its commit check. */
  holdWrite: Deferred | null = null;
  /** Runs after the commit check passed, before the reply: a test revokes or closes here. */
  afterCommit: (() => void) | null = null;
  /** Runs before the commit check: a test revokes or closes here. */
  beforeCommit: (() => void) | null = null;
  /** Skip the commit check: a duplicate or a refusal commits nothing. */
  commits = true;
  /** Execution checks before the commit, as recoveries. */
  writeRetries = 0;
  /** Runs before each of those checks: a test revokes or closes here. */
  beforeRetry: (() => void) | null = null;
  /** Replaces the reply after the commit step. */
  writeReply: ((call: WriteCall, committed: boolean) => unknown) | null = null;
  /** The revision after each committed write. */
  committed = 0;
  writeFault = false;

  override parseRead(input: unknown, key: BackendKey, revision?: number): ReadRequest | null {
    this.parsedRevisions.push(revision ?? -1);
    return super.parseRead(input, key);
  }

  override async open(
    key: BackendKey,
    upload: BackendUpload,
    signal: AbortSignal,
    checkExecution?: () => boolean
  ): Promise<BackendOpenResult<Summary>> {
    const result = await super.open(key, upload, signal, checkExecution);
    if (!result.ok || this.openReply !== null) return result;
    return { ...result, generation: this.generation as string };
  }

  async write(
    key: BackendKey,
    request: BackendWriteRequest,
    signal: AbortSignal,
    checkExecution: () => boolean,
    checkCommit: () => boolean
  ): Promise<WriteReply> {
    const call = { key, request, signal, checkExecution, checkCommit };
    this.writes.push(call);
    this.log.push(`write:${key.session}:${request.bytes[0] ?? -1}`);
    if (this.writeFault) throw new Error('synthetic write fault');
    for (let retry = 0; retry < this.writeRetries; retry += 1) {
      this.beforeRetry?.();
      if (!checkExecution()) return { ok: false, failure: 'cancelled' };
    }
    if (this.holdWrite !== null) await settle(this.holdWrite.promise, signal);
    let committed = false;
    if (this.commits) {
      this.beforeCommit?.();
      if (!checkCommit()) return { ok: false, failure: 'cancelled' };
      committed = true;
      this.afterCommit?.();
    }
    this.log.push(`wrote:${key.session}:${request.bytes[0] ?? -1}`);
    if (this.writeReply !== null) return this.writeReply(call, committed) as WriteReply;
    const revision = committed ? request.revision + 1 : request.revision;
    if (committed) this.committed = revision;
    this.revision = revision;
    return {
      ok: true,
      epoch: this.epoch,
      revision,
      answer: { kind: committed ? 'committed' : 'duplicate', request: request.bytes[0] ?? -1 },
      summary: { bytes: revision },
    };
  }
}

/** Resolves when `promise` resolves or `signal` aborts. */
function settle(promise: Promise<void>, signal: AbortSignal): Promise<void> {
  return new Promise((done) => {
    if (signal.aborted) done();
    signal.addEventListener('abort', () => done(), { once: true });
    void promise.then(done);
  });
}

export interface EditSetup {
  readonly f: Fixture;
  readonly backend: FakeEditBackend;
  readonly access: WorkbookEditAccess<Summary, Page, Answer>;
  /** A grant of the owner with workbook.edit and workbook.read. */
  readonly token: GrantToken;
  input(override?: Partial<OpenReadInput>): OpenReadInput;
  /** Opens a session and gives its handle. */
  opened(): Promise<Parameters<WorkbookEditAccess<Summary, Page, Answer>['write']>[0]>;
  expectSettled(): void;
}

export function editSetup(
  options: {
    limits?: Partial<WorkbookAccessLimits>;
    editLimits?: Partial<WorkbookEditLimits>;
  } = {}
): EditSetup {
  const f = fixture();
  const backend = new FakeEditBackend();
  const access = createWorkbookEditAccess<Summary, ReadRequest, Page, Answer>({
    host: f.authority,
    backend,
    random: countingRandom('g'),
    limits: options.limits,
    editLimits: options.editLimits,
  });
  const token = f.grant(f.a, { operations: [...EDIT] });
  const input = (override: Partial<OpenReadInput> = {}): OpenReadInput => ({
    token,
    tenant: f.a.tenant,
    principal: 'user-1',
    document: f.a.document,
    upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
    ...override,
  });
  return {
    f,
    backend,
    access,
    token,
    input,
    async opened() {
      const result = await access.open(input());
      if (!result.ok) throw new Error(`open refused: ${result.failure}`);
      return result.value.handle;
    },
    expectSettled() {
      expect(f.authority.counters().activeDecisions).toBe(0);
      expect(access.counters().readsInFlight).toBe(0);
      expect(access.counters().edits?.writesPending).toBe(0);
    },
  };
}

/** A command whose first byte names it in the backend log. */
export const command = (id: number, length = 4): Uint8Array => new Uint8Array(length).fill(id);

export { deferred };
