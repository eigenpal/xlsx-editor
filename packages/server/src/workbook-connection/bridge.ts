/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Each bridge connects one client to one authorized session (server task 5.1, design sections 2 and 6).
 * The host handles transport and authentication. Only explicit requests start calculations.
 *
 * - Order. An overflow drops queued client messages and the channel. The bridge keeps completions.
 *   Host observations share a separate bound. On overflow they update the last queued observation.
 * - Channels. Each channel is an epoch. A view, a page acknowledgement or a view release of an
 *   ended channel does not run. A command and a calculation request still run: the next hello
 *   settles them. A denial that an ended channel did not carry goes once to the next channel.
 * - Commands. A command becomes the raw command bytes of the writer (`command-bytes.ts`), with
 *   the bound generation. The writer's receipt window decides duplicates, gaps and reuse. A
 *   definite refusal names the unchanged revision. An `uncertain` write gets no reply: a retry of
 *   the request sends the same bytes again, and a hello first retries it once, so the writer's
 *   receipt settles it. The bridge keeps the contiguous receipts that it delivered, for `opened`.
 * - Views. One view at a time. Pages are read from the facade at the view's revision and result
 *   generation (protocol version 3) only while the client has credit, one read at a time, with a
 *   read ahead of one page so that `last` is exact. Each page holds at most `pageBytes` and the
 *   client's cell bound. A proven value is `current`, never a stored one. An acknowledgement
 *   names the run of its page: one of an older run releases no credit.
 * - Results. Pages carry the latest run that the bridge announced in the session: the core client
 *   drops a page of an older run. A new result generation that a read reveals is announced as a
 *   current run; the client then asks for a new view. A run restarts a view whose last page has no
 *   acknowledgement at sequence 0, as a newer result. Results are ordered as the calculation
 *   facade orders them, by writer token, then generation. A lost one returns only with a new run.
 * - Recovery. A transient read failure is retried a bounded number of times on the host's timer.
 *   An `uncertain` session parks the view until a write is delivered. A refusal of the facade is a
 *   typed message; a lost grant is a `denied` message, after which the bridge sends nothing more.
 * - Watches. Only with `options.watches`: a separate endpoint for authorized audit clients, fed
 *   with every change that the bridge learns (`watches/attach.ts`). Without it, nothing changes.
 * - Diagnostics. `counters()` holds counts of fixed names only: no text, value, name, token or
 *   identifier of a file, a cell or a session.
 *
 * The writer token of a result generation stays in the bridge and in the facade query: it never
 * reaches the client.
 */
import {
  isToken,
  isU32,
  isNewerResult,
  isSameResult,
  newView,
  resetView,
  takePage,
  viewQuery,
  sheetOrdinal,
  type Result,
  type View,
} from './bridge-view';
import { cellBytes, connectionCell, PAGE_HEADER_BYTES } from './cells';
import { commandBytes, receiptOf } from './command-bytes';
import {
  calculationFailureOf,
  clientReasonOf,
  commandRefusalOf,
  deniedOf,
  isTransient,
  partialReasonOf,
  viewRefusalOf,
  writerRefusalOf,
} from './codes';
import {
  MAX_CREDIT,
  readClientMessage,
  type BridgeCalculationState,
  type BridgeHostMessage,
  type BridgeInvalidation,
  type BridgeReceipt,
  type BridgeRefusalCode,
  type CalculateMessage,
  type CalculationReason,
  type CommandMessage,
  type HelloMessage,
  type PageAckMessage,
  type ViewMessage,
  type ViewRefusalCode,
} from './contract';
import {
  BRIDGE_COUNTERS,
  bridgeLimits,
  type BridgeAccess,
  type BridgeCalculationRequest,
  type BridgeCalculationResult,
  type BridgeCounter,
  type BridgeCounters,
  type BridgeHandle,
  type BridgeWatchEndpoint,
  type BridgeLimits,
  type BridgeViewPage,
  type ConnectionBridge,
  type ConnectionBridgeOptions,
} from './ports';
import { ObservationQueue } from './observations';
import { attachWatches, PublicationRuns } from './watches/attach';
import type { WatchHub } from './watches/types';

// ---- State ------------------------------------------------------------------------------------

type Task = () => Promise<void> | void;

/** Only a channel step (view, acknowledgement or release) ends with its channel. */
type Origin = 'client' | 'channel' | 'host';

interface Step {
  readonly epoch: number;
  readonly origin: Origin;
  readonly run: Task;
}

/** The invalidation of the whole workbook. */
const ALL: BridgeInvalidation = Object.freeze({ scope: 'workbook' });
/** Writer refusals that settle nothing about an earlier copy of the same request. */
const UNSETTLED = new Set(['busy', 'closed', 'digest-failed']);

class Bridge implements ConnectionBridge {
  readonly #o: ConnectionBridgeOptions;
  readonly #limits: BridgeLimits;
  readonly #handle: BridgeHandle;
  readonly #generation: string;
  readonly #c: Record<BridgeCounter, number>;
  #state: 'open' | 'failed' | 'denied' | 'disposed' = 'open';
  #up = true;
  #epoch = 0;
  #queue: Step[] = [];
  readonly #observations = new ObservationQueue();
  /** Client steps in `#queue`: the flood bound counts these only. */
  #clientSteps = 0;
  #working: Promise<void> | null = null;
  #revision: number;
  #lastRequestId: number;
  #receipts: BridgeReceipt[] = [];
  /** The last write whose outcome the facade could not tell, with its exact bytes. */
  #uncertain: { requestId: number; baseRevision: number; bytes: Uint8Array } | null = null;
  #calculation: BridgeCalculationState = 'stored';
  /** The reason that belongs to `#calculation`, so a client that connects again gets it too. */
  #reason: CalculationReason | undefined;
  // A client must request this reason on each channel.
  #acceptsTextConversion = false;
  #result: Result | null = null;
  /** The newest result seen at the revision, also after it is gone: an older one never returns. */
  #newest: Result | null = null;
  /** Loss reports so far. A run that started after the last one proves the result that it names. */
  #losses = 0;
  /** The denial, and the channel epoch that carried it, or -1. */
  #denial: 'unauthorized' | 'revoked' | 'expired' | null = null;
  #deniedEpoch = -1;
  /** The latest run announced in the session: monotonic, as the client requires. */
  #lastRun = 0;
  readonly #runs = new PublicationRuns();
  #running: { run: number; revision: number; losses: number; abort: AbortController } | null = null;
  #pendingCalculation: CalculateMessage | null = null;
  #view: View | null = null;
  #lastViewId = 0;
  /** The watch hub, only when the host enabled watches. */
  readonly #hub: WatchHub | null = null;
  readonly watches?: BridgeWatchEndpoint;

  constructor(options: ConnectionBridgeOptions) {
    const s = options.session;
    if (
      s === null ||
      typeof s !== 'object' ||
      typeof s.handle?.generation !== 'string' ||
      !isU32(s.revision) ||
      s.revision < 1 ||
      !isU32(s.lastRequestId ?? 0)
    )
      throw new TypeError('bridge session');
    this.#o = options;
    this.#limits = bridgeLimits(options.limits);
    this.#handle = s.handle;
    this.#generation = s.handle.generation;
    this.#revision = s.revision;
    this.#lastRequestId = s.lastRequestId ?? 0;
    this.#c = Object.fromEntries(BRIDGE_COUNTERS.map((k) => [k, 0])) as Record<
      BridgeCounter,
      number
    >;
    // What a watch read reveals reaches the bridge as a host report, in order.
    const watches = attachWatches(options, this.#runs, (change) => this.observe(change));
    this.#hub = watches?.hub ?? null;
    if (watches) this.watches = watches.endpoint;
  }

  receive(raw: unknown): void {
    if (this.#state === 'denied') return this.#denyAgain();
    if (this.#state === 'disposed') return;
    this.#c.received += 1;
    const read = readClientMessage(raw, this.#limits.commandBytes);
    if (!read.ok) {
      this.#c.badMessages += 1;
      const command = read.command;
      // A command with a valid envelope gets a definite refusal, in order: its id stays free.
      if (command)
        this.#enqueue('client', () => {
          if (command.generation !== this.#generation)
            return this.#refuse(command.requestId, 'stale-generation');
          this.#refuse(command.requestId, read.code);
        });
      return;
    }
    const m = read.message;
    switch (m.kind) {
      case 'hello':
        return this.#enqueue('client', () => this.#hello(m));
      case 'command':
        return this.#enqueue('client', () => this.#command(m));
      case 'view':
        return this.#enqueue('channel', () => this.#startView(m));
      case 'page-ack':
        return this.#enqueue('channel', () => this.#ack(m));
      case 'calculate':
        return this.#enqueue('client', () => this.#calculate(m));
      case 'release-view':
        return this.#enqueue('channel', () => {
          if (m.generation !== this.#generation) return this.#late();
          if (this.#view?.viewId === m.viewId) this.#dropView();
        });
    }
  }

  channelUp(): void {
    if (this.#state === 'disposed') return;
    this.#up = true;
  }

  channelDown(): void {
    if (this.#state === 'disposed') return;
    this.#up = false;
    this.#acceptsTextConversion = false;
    this.#epoch += 1;
    this.#dropView();
  }

  observe(change: Parameters<ConnectionBridge['observe']>[0]): void {
    if (this.#state !== 'open') return;
    if (!isU32(change?.revision) || (change.generation !== undefined && !isU32(change.generation)))
      return;
    const run = this.#observations.add(
      change,
      this.#limits.maxQueue,
      ({ revision, invalidation, generation, writerToken }) => {
        if (this.#state !== 'open') return;
        if (revision > this.#revision) this.#moveTo(revision, true, invalidation);
        if (generation !== undefined && revision === this.#revision)
          this.#learn(generation, writerToken);
      }
    );
    if (run) this.#enqueue('host', run);
  }

  revoke(code: 'unauthorized' | 'revoked' | 'expired'): void {
    if (this.#state === 'disposed' || this.#state === 'denied') return;
    this.#deny(code === 'revoked' || code === 'expired' ? code : 'unauthorized');
  }

  dispose(): void {
    if (this.#state === 'disposed') return;
    this.#hub?.close('shutdown');
    this.#state = 'disposed';
    this.#queue = [];
    this.#clientSteps = 0;
    this.#dropView();
    this.#running?.abort.abort();
    this.#running = null;
    this.#pendingCalculation = null;
  }

  async settled(): Promise<void> {
    // Each round lets settled host callbacks enqueue their step, then waits for the drain; a
    // step can enqueue more, so loop until quiet. Watch work can enqueue a host step (`reveal`).
    for (let round = 0; round < 1_000; round += 1) {
      await this.#hub?.settled();
      for (let tick = 0; tick < 4; tick += 1) await null;
      if (!this.#working) return;
      await this.#working;
    }
  }

  counters(): BridgeCounters {
    return Object.freeze({ ...this.#c });
  }

  #enqueue(origin: Origin, run: Task, epoch = this.#epoch): void {
    if (this.#state === 'disposed') return;
    if (origin !== 'host' && this.#clientSteps >= this.#limits.maxQueue) {
      // A flood: drop the client steps that wait, keep the bridge's own, such as a completion.
      this.#c.floods += 1;
      this.#queue = this.#queue.filter((step) => step.origin === 'host');
      this.#clientSteps = 0;
      this.channelDown();
      this.#disconnect();
      return;
    }
    if (origin !== 'host') this.#clientSteps += 1;
    this.#queue.push({ epoch, origin, run });
    // The drain starts in a microtask, so `#working` is set before any task runs: a task that
    // enqueues another never starts a second drain.
    if (!this.#working) this.#working = Promise.resolve().then(() => this.#drain());
  }

  async #drain(): Promise<void> {
    try {
      while (this.#queue.length > 0 && this.#state !== 'disposed') {
        const task = this.#queue.shift()!;
        if (task.origin !== 'host') this.#clientSteps -= 1;
        // A view message of an ended channel starts no read and no timer.
        if (task.origin === 'channel' && task.epoch !== this.#epoch) {
          this.#late();
          continue;
        }
        this.#taskEpoch = task.epoch;
        try {
          await task.run();
        } catch {
          // A fault of the bridge itself: stop the session, keep the host safe.
          this.#c.faults += 1;
          if (this.#state === 'open') this.#fail();
          this.#dropView();
        }
      }
    } finally {
      this.#working = null;
    }
  }

  /** The channel epoch of the step that runs: its replies go only to that channel. */
  #taskEpoch = 0;

  /** No answer can be trusted from here on: views and watches stop. */
  #fail(): void {
    this.#state = 'failed';
    this.#hub?.close('closed');
  }

  #send(m: BridgeHostMessage): void {
    // After a denial, nothing more: the denial itself is sent before the state changes.
    if (this.#state === 'disposed' || this.#state === 'denied') return;
    if (!this.#up || this.#taskEpoch !== this.#epoch) return;
    try {
      this.#o.send(m);
    } catch {
      this.#c.sendFaults += 1;
      this.channelDown();
      this.#disconnect();
    }
  }

  #disconnect(): void {
    try {
      this.#o.disconnect?.();
    } catch {
      this.#c.faults += 1;
    }
  }

  #late(): void {
    this.#c.lateMessages += 1;
  }

  #token(): string | null {
    let token: unknown;
    try {
      token = this.#o.grant();
    } catch {
      token = null;
    }
    if (this.#state !== 'open') return null;
    if (typeof token === 'string' && token.length > 0) return token;
    this.#deny('unauthorized');
    return null;
  }

  #deny(code: 'unauthorized' | 'revoked' | 'expired'): void {
    if (this.#state === 'denied' || this.#state === 'disposed') return;
    this.#c.denied += 1;
    this.#denial = code;
    this.#hub?.revoke(code);
    const epoch = this.#epoch;
    this.#taskEpoch = epoch;
    this.#send({ kind: 'denied', code });
    // Carried only when the channel was up and the send did not end it.
    this.#deniedEpoch = this.#up && this.#epoch === epoch ? epoch : -1;
    this.#state = 'denied';
    this.#queue = [];
    this.#clientSteps = 0;
    this.#dropView();
    this.#running?.abort.abort();
    this.#pendingCalculation = null;
  }

  /**
   * A message after the denial. The channel that carried the denial gets nothing more. A later
   * channel gets the denial once, so its client does not wait for a reply that never comes.
   */
  #denyAgain(): void {
    const code = this.#denial;
    if (code === null || !this.#up || this.#deniedEpoch === this.#epoch) return;
    this.#deniedEpoch = this.#epoch;
    try {
      this.#o.send({ kind: 'denied', code });
    } catch {
      this.#c.sendFaults += 1;
      this.channelDown();
      this.#disconnect();
    }
  }

  async #hello(m: HelloMessage): Promise<void> {
    if (this.#state !== 'open' && this.#state !== 'failed') return;
    if (this.#taskEpoch === this.#epoch) this.#acceptsTextConversion = m.textConversion === true;
    // Settle an uncertain write first, with its exact bytes, once: the writer's receipt window
    // answers a committed one as a duplicate, so its receipt reaches `opened`. Still uncertain, it
    // stays unrecorded, and the client's own retry of the request sends the same bytes again.
    const u = this.#uncertain;
    if (u && this.#state === 'open') {
      await this.#write(u.requestId, u.baseRevision, u.bytes, false);
      if (this.#state !== 'open' && this.#state !== 'failed') return;
    }
    const calculationReason = clientReasonOf(this.#reason, this.#acceptsTextConversion);
    this.#send({
      kind: 'opened',
      generation: this.#generation,
      revision: this.#revision,
      lastRequestId: this.#lastRequestId,
      oldestRequestId: this.#receipts[0]?.requestId ?? 0,
      receipts: Object.freeze(this.#receipts.slice()),
      calculation: this.#calculation,
      ...(calculationReason === undefined ? {} : { calculationReason }),
    });
  }

  #refuse(requestId: number, code: BridgeRefusalCode, revision = this.#revision): void {
    this.#c.refusals += 1;
    this.#send({ kind: 'refused', generation: this.#generation, requestId, code, revision });
  }

  /** Records a delivered receipt, keeping the window contiguous and ending at the last id. */
  #record(r: BridgeReceipt): void {
    if (r.requestId <= this.#lastRequestId) return;
    if (r.requestId !== this.#lastRequestId + 1) this.#receipts = [];
    this.#receipts.push(r);
    if (this.#receipts.length > this.#limits.receiptWindow) this.#receipts.shift();
    this.#lastRequestId = r.requestId;
  }

  async #command(m: CommandMessage): Promise<void> {
    this.#c.commands += 1;
    if (this.#state !== 'open') return this.#refuse(m.requestId, 'closed');
    if (m.generation !== this.#generation) return this.#refuse(m.requestId, 'stale-generation');
    const bytes = commandBytes(
      this.#generation,
      m.requestId,
      m.baseRevision,
      m.command,
      this.#limits.commandBytes
    );
    if (bytes === null) return this.#refuse(m.requestId, 'too-large');
    await this.#write(m.requestId, m.baseRevision, bytes, true);
  }

  /**
   * One write of exact command bytes. `reply`: answer the client; a retry on a hello records the
   * outcome only, and the client reads it from `opened`.
   */
  async #write(
    requestId: number,
    baseRevision: number,
    bytes: Uint8Array,
    reply: boolean
  ): Promise<void> {
    const token = this.#token();
    if (token === null) return;
    this.#c.writes += 1;
    let result: Awaited<ReturnType<BridgeAccess['write']>>;
    try {
      result = await this.#o.access.write(this.#handle, token, bytes);
    } catch {
      // The facade cannot say whether the edit is durable: no definite answer exists.
      result = { ok: false, failure: 'uncertain' };
    }
    if (this.#state !== 'open') return;
    if (!result.ok) {
      if (result.failure === 'uncertain') {
        this.#c.uncertain += 1;
        this.#uncertain = { requestId, baseRevision, bytes };
        return;
      }
      const denied = deniedOf(result.failure);
      if (denied) return this.#deny(denied);
      if (this.#uncertain?.requestId === requestId && !reply) return;
      if (reply) this.#refuse(requestId, commandRefusalOf(result.failure));
      return;
    }
    const answer = result.value?.answer;
    if (answer?.kind === 'refused') {
      const revision = isU32(answer.revision) ? answer.revision : this.#revision;
      // A definite refusal: nothing applied. A later revision came from another path.
      if (revision > this.#revision) this.#moveTo(revision, false);
      // A busy or closed writer can still hold the first copy: it stays uncertain.
      if (this.#uncertain?.requestId === requestId && !UNSETTLED.has(answer.code))
        this.#uncertain = null;
      this.#resumeParked();
      if (reply) this.#refuse(requestId, writerRefusalOf(answer.code), revision);
      return;
    }
    const receipt =
      answer?.kind === 'committed' || answer?.kind === 'duplicate'
        ? receiptOf(answer.receipt, requestId, baseRevision)
        : null;
    if (!receipt) {
      // The writer answered another request: no answer can be trusted from here on.
      this.#c.answerFaults += 1;
      this.#fail();
      return;
    }
    if (this.#uncertain?.requestId === requestId) this.#uncertain = null;
    const duplicate = answer!.kind === 'duplicate';
    this.#c[duplicate ? 'duplicates' : 'receipts'] += 1;
    this.#record(receipt);
    const accepted = receipt.outcome === 'accepted';
    if (receipt.revision > this.#revision) this.#moveTo(receipt.revision, false);
    if (reply)
      this.#send({
        kind: 'receipt',
        generation: this.#generation,
        receipt,
        duplicate,
        // A write gives counts only: the whole workbook is invalid, in constant space (design
        // section 2, step 3).
        invalidation:
          accepted || duplicate ? { scope: 'workbook' } : { scope: 'ranges', ranges: [] },
      });
    this.#resumeParked();
  }

  /**
   * A later revision: results, runs and the view of the old one no longer apply. `notify`: tell
   * the client, for a change that no receipt or refusal of its own carries. `invalidation`: for
   * watches only.
   */
  #moveTo(revision: number, notify: boolean, invalidation?: BridgeInvalidation): void {
    if (revision <= this.#revision) return;
    this.#revision = revision;
    this.#hub?.invalidate(revision, invalidation ?? ALL);
    this.#result = null;
    this.#newest = null;
    this.#calculation = 'stale';
    this.#reason = undefined;
    this.#running?.abort.abort();
    this.#pendingCalculation = null;
    if (this.#view && this.#view.revision < revision) this.#dropView();
    if (notify) this.#invalidated();
  }

  /** The whole workbook of the current revision may have changed: the client asks again. */
  #invalidated(): void {
    const revision = this.#revision;
    this.#send({ kind: 'invalidated', generation: this.#generation, revision, invalidation: ALL });
  }

  /** A result generation of the current revision, seen on a read or reported by the host. */
  #learn(generation: number, writerToken: number | undefined, reason?: CalculationReason): void {
    if (generation === 0) {
      this.#losses += 1;
      if (this.#result === null) return;
      const lost = this.#result;
      this.#result = null;
      this.#calculation = 'stale';
      this.#reason = undefined;
      // Losing a result starts a new delivery of stored cells on both channels.
      // Retire the view so no old page can complete during that delivery.
      this.#dropView();
      if (this.#running?.revision === this.#revision && this.#running.run === this.#lastRun)
        this.#runState(this.#lastRun, 'stale');
      const runId = this.#announce(null);
      this.#hub?.result({ revision: this.#revision, generation: 0, runId, lost });
      return this.#invalidated();
    }
    if (!isToken(writerToken)) return;
    if (isSameResult(this.#result, generation, writerToken)) {
      // A read can reveal the result before its calculation returns. That read has no reason.
      if (reason !== undefined && reason !== this.#reason)
        this.#runState(this.#lastRun, 'current', reason);
      return;
    }
    if (!this.#isNewer(generation, writerToken)) return this.#late();
    this.#result = this.#newest = Object.freeze({ generation, writerToken });
    this.#calculation = 'current';
    const run = this.#announce(this.#result);
    this.#hub?.result({ revision: this.#revision, generation, writerToken, runId: run });
    this.#runState(run, 'current', reason);
  }

  /** Whether a result is newer than every result seen at the revision. */
  #isNewer(generation: number, writerToken: number): boolean {
    return isNewerResult(this.#newest, generation, writerToken);
  }

  /**
   * A new run id. A view restarts as a newer result when it is unfinished, or when the client has
   * not acknowledged its last page: the client drops pages of older runs, also held ones.
   */
  #announce(publication?: Result | null): number {
    this.#lastRun = this.#runs.next(this.#revision, publication);
    this.#c.runs += 1;
    const view = this.#view;
    if (view && (!view.done || view.sent.length > 0)) {
      if (view.restarts >= this.#limits.viewRestarts) this.#refuseView(view, 'unavailable');
      else {
        this.#c.viewRestarts += 1;
        view.restarts += 1;
        resetView(view, this.#result, this.#lastRun);
        this.#enqueue('host', () => this.#pump(view));
      }
    }
    return this.#lastRun;
  }

  #calculate(m: CalculateMessage): void {
    if (this.#state !== 'open') return;
    if (m.generation !== this.#generation || m.revision !== this.#revision) return this.#late();
    this.#c.calculations += 1;
    if (this.#running) {
      // One running and one pending run (design section 2.4): the latest request waits.
      this.#pendingCalculation = m;
      return;
    }
    this.#startCalculation(m);
  }

  #startCalculation(m: CalculateMessage): void {
    const port = this.#o.calculate;
    let scope: BridgeCalculationRequest['scope'] = { kind: 'workbook' };
    if (m.scope.kind === 'sheet') {
      const sheet = sheetOrdinal(this.#o, m.scope.sheet);
      if (this.#state !== 'open') return;
      if (sheet === null) {
        return this.#runState(this.#announce(), 'failed', 'unavailable');
      }
      scope = { kind: 'sheet', sheet };
    }
    const run = this.#announce();
    if (!port) {
      return this.#runState(run, 'unsupported');
    }
    const revision = this.#revision;
    const abort = new AbortController();
    this.#running = { run, revision, losses: this.#losses, abort };
    this.#runState(run, 'queued');
    // Sending the queued state can synchronously close or revoke the session.
    if (this.#state !== 'open' || abort.signal.aborted) return;
    const epoch = this.#epoch;
    let last: 'queued' | 'calculating' = 'queued';
    const progress = (state: 'queued' | 'calculating') => {
      if (state !== 'calculating' || last === 'calculating') return;
      last = state;
      this.#enqueue(
        'host',
        () => {
          if (
            this.#running?.run !== run ||
            run !== this.#lastRun ||
            revision !== this.#revision ||
            abort.signal.aborted
          )
            return;
          this.#runState(run, 'calculating');
        },
        epoch
      );
    };
    let pending: Promise<BridgeCalculationResult>;
    try {
      pending = Promise.resolve(port({ revision, scope }, abort.signal, progress));
    } catch {
      pending = Promise.resolve({ ok: false, state: 'failed' });
    }
    pending.then(
      (result) => this.#enqueue('host', () => this.#finishCalculation(run, revision, result)),
      () =>
        this.#enqueue('host', () =>
          this.#finishCalculation(run, revision, { ok: false, state: 'failed' })
        )
    );
  }

  #finishCalculation(run: number, revision: number, result: BridgeCalculationResult): void {
    const losses = this.#running?.losses;
    if (this.#running?.run === run) this.#running = null;
    if (this.#state !== 'open') return;
    const denial = result?.ok === false && result.code && deniedOf(result.code);
    if (denial) return this.#deny(denial);
    const current = revision === this.#revision;
    const partial = result?.ok === true ? partialReasonOf(result.code) : undefined;
    if (
      result?.ok === true &&
      current &&
      result.revision === revision &&
      isU32(result.generation) &&
      result.generation > 0 &&
      isToken(result.writerToken)
    ) {
      const { generation, writerToken } = result;
      if (run === this.#lastRun) {
        // A late loss report can drop a live result: a run that started after it restores it.
        const restored = this.#result === null && losses === this.#losses;
        const same = isSameResult(restored ? this.#newest : this.#result, generation, writerToken);
        if (same || this.#isNewer(generation, writerToken)) {
          this.#result = this.#newest = Object.freeze({ generation, writerToken });
          this.#calculation = 'current';
          // A repeated calculation can publish the same cells under a new run.
          const runId = this.#runs.advanced(run) ? this.#announce(this.#result) : run;
          this.#hub?.result({ revision, ...this.#result, runId, restored });
          this.#runState(runId, 'current', partial);
        } else {
          // The result is older than one that is gone, or it was lost during the run.
          this.#late();
          this.#runState(run, 'stale');
        }
      } else {
        // A later run id was announced meanwhile: the client drops this one, so announce anew.
        this.#learn(generation, writerToken, partial);
      }
    } else if (current && run === this.#lastRun) {
      const { state, reason } = calculationFailureOf(result);
      this.#runState(run, state, reason);
    }
    const next = this.#pendingCalculation;
    this.#pendingCalculation = null;
    if (next && next.revision === this.#revision) this.#startCalculation(next);
  }

  #runState(run: number, state: BridgeCalculationState, runReason?: CalculationReason): void {
    this.#calculation = state;
    this.#reason = runReason;
    const reason = clientReasonOf(this.#reason, this.#acceptsTextConversion);
    this.#send({
      kind: 'calculation',
      generation: this.#generation,
      revision: this.#revision,
      runId: run,
      state,
      ...(reason === undefined ? {} : { reason }),
    });
  }

  async #startView(m: ViewMessage): Promise<void> {
    if (this.#state !== 'open') return;
    if (m.generation !== this.#generation || m.viewId <= this.#lastViewId) return this.#late();
    this.#lastViewId = m.viewId;
    this.#dropView();
    this.#c.views += 1;
    if (m.revision < this.#revision) {
      // The client asked for an older revision: it asks again after this.
      return this.#invalidated();
    }
    if (m.revision > this.#revision) return this.#late();
    const r = m.range;
    const refuse = (code: ViewRefusalCode) => {
      this.#c.viewRefusals += 1;
      this.#send({
        kind: 'view-refused',
        generation: this.#generation,
        viewId: m.viewId,
        revision: this.#revision,
        code,
      });
    };
    const sheet = sheetOrdinal(this.#o, m.sheet);
    if (this.#state !== 'open') return;
    if (sheet === null) return refuse('unknown-sheet');
    if ((r.bottom - r.top + 1) * (r.right - r.left + 1) > this.#limits.maxViewCells)
      return refuse('too-large');
    const view = newView(
      {
        viewId: m.viewId,
        sheet,
        area: Object.freeze({ r0: r.top, c0: r.left, r1: r.bottom, c1: r.right }),
        revision: m.revision,
        credit: Math.min(m.credit, MAX_CREDIT),
      },
      this.#result,
      this.#lastRun
    );
    this.#view = view;
    await this.#pump(view);
  }

  #dropView(): void {
    const view = this.#view;
    if (!view) return;
    view.timer.cancel();
    view.done = true;
    this.#view = null;
  }

  #refuseView(view: View, code: ViewRefusalCode): void {
    this.#c.viewRefusals += 1;
    this.#send({
      kind: 'view-refused',
      generation: this.#generation,
      viewId: view.viewId,
      revision: view.revision,
      code,
    });
    if (this.#view === view) this.#dropView();
  }

  #resumeParked(): void {
    this.#hub?.resume();
    const view = this.#view;
    if (!view || !view.parked) return;
    view.parked = false;
    if (view.revision !== this.#revision) return this.#dropView();
    this.#enqueue('host', () => this.#pump(view));
  }

  async #ack(m: PageAckMessage): Promise<void> {
    if (m.generation !== this.#generation) return this.#late();
    const view = this.#view;
    // An acknowledgement of an older run: its page was dropped, and its credit came back with
    // the restart of the view.
    if (
      !view ||
      view.viewId !== m.viewId ||
      view.runId !== m.runId ||
      view.sent[0] !== m.sequence
    ) {
      this.#c.badAcks += 1;
      return;
    }
    this.#c.acks += 1;
    view.sent.shift();
    await this.#pump(view);
  }

  /** Sends pages while the client has credit. One read at a time; the caller awaits it. */
  async #pump(view: View): Promise<void> {
    for (let steps = 0; steps < this.#limits.maxViewReads + MAX_CREDIT + 1; steps += 1) {
      if (this.#view !== view || view.done || view.parked || view.timer.pending) return;
      if (view.sent.length >= view.credit) return;
      const drains =
        view.buffer.length <= this.#limits.pageCells &&
        PAGE_HEADER_BYTES + view.bufferBytes <= this.#limits.pageBytes;
      if (!view.exhausted && (view.buffer.length === 0 || drains)) {
        if (view.reads >= this.#limits.maxViewReads) return this.#refuseView(view, 'too-large');
        if (!(await this.#read(view))) return;
        continue;
      }
      this.#sendPage(view);
    }
  }

  #sendPage(view: View): void {
    const page = takePage(view, this.#limits);
    if (page === null) return this.#refuseView(view, 'too-large');
    const { cells, bytes, last } = page;
    const sequence = view.sequence;
    view.sequence += 1;
    view.sent.push(sequence);
    if (last) view.done = true;
    this.#c.pages += 1;
    this.#c.cells += cells.length;
    this.#c.pageBytes += bytes;
    this.#send({
      kind: 'page',
      generation: this.#generation,
      revision: view.revision,
      runId: view.runId,
      viewId: view.viewId,
      sequence,
      last,
      bytes,
      cells,
    });
  }

  /** One read of the facade. `true` when the view goes on. */
  async #read(view: View): Promise<boolean> {
    const token = this.#token();
    if (token === null) return false;
    const query = viewQuery(view, this.#limits.readCells);
    view.reads += 1;
    this.#c.reads += 1;
    let result: Awaited<ReturnType<BridgeAccess['read']>>;
    try {
      result = await this.#o.access.read(this.#handle, token, query);
    } catch {
      result = { ok: false, failure: 'backend-failed' };
    }
    if (this.#view !== view || view.done || this.#state !== 'open') return false;
    if (!result.ok) return this.#readFailed(view, result.failure);
    const page = result.value?.page;
    if (!page || typeof page !== 'object') return this.#readFailed(view, 'backend-failed');
    if (!page.ok) return this.#pageRefused(view, page);
    if (page.revision !== view.revision || page.generation !== view.generation) {
      this.#c.faults += 1;
      this.#refuseView(view, 'unavailable');
      return false;
    }
    for (const cell of page.cells) {
      const c = connectionCell(cell, this.#o.text);
      view.buffer.push(c);
      view.bufferBytes += cellBytes(c);
    }
    view.cursor = page.next;
    view.exhausted = page.next === null;
    view.retries = 0;
    return true;
  }

  #readFailed(view: View, failure: string): false {
    if (failure === 'uncertain') {
      // The session refuses reads until a write is delivered: wait for it.
      this.#c.parked += 1;
      view.parked = true;
      return false;
    }
    const denied = deniedOf(failure);
    if (denied) {
      this.#deny(denied);
      return false;
    }
    if (isTransient(failure) && view.retries < this.#limits.readRetries) {
      const delay = this.#limits.retryMs * 2 ** view.retries;
      view.retries += 1;
      this.#c.readRetries += 1;
      const epoch = this.#epoch;
      // The read is not repeated: the next pump reads from the same cursor.
      view.reads -= 1;
      view.timer.arm(this.#o.scheduler, delay, () => {
        this.#enqueue('host', () => this.#pump(view), epoch);
      });
      return false;
    }
    this.#refuseView(view, isTransient(failure) ? 'unavailable' : viewRefusalOf(failure));
    return false;
  }

  #pageRefused(view: View, page: Extract<BridgeViewPage, { ok: false }>): false {
    switch (page.refusal) {
      case 'stale-generation': {
        // Another result serves the revision: announce it; the client asks for a new view.
        const { generation, writerToken } = page;
        if (
          !isU32(generation) ||
          (generation === 0
            ? this.#result === null
            : !isToken(writerToken) || !this.#isNewer(generation, writerToken))
        ) {
          this.#c.faults += 1;
          this.#refuseView(view, 'unavailable');
          return false;
        }
        this.#dropView();
        // Apply a loss to the result this read named. Deliver discoveries after reports
        // that arrived while the facade was reading, including the loss of that result.
        if (generation === 0) this.#learn(0, undefined);
        else this.observe({ revision: view.revision, generation, writerToken });
        return false;
      }
      case 'stale-revision':
        if (isU32(page.revision) && page.revision > this.#revision) {
          this.#dropView();
          this.#moveTo(page.revision, true);
          return false;
        }
        this.#refuseView(view, 'unavailable');
        return false;
      case 'unknown-sheet':
      case 'unavailable-sheet':
        this.#refuseView(view, 'unknown-sheet');
        return false;
      case 'page-too-small':
        this.#refuseView(view, 'too-large');
        return false;
      case 'no-workbook':
        this.#refuseView(view, 'closed');
        return false;
      default:
        this.#c.faults += 1;
        this.#refuseView(view, 'unavailable');
        return false;
    }
  }
}

/** A bridge for one approved, bound session. */
export function createConnectionBridge(options: ConnectionBridgeOptions): ConnectionBridge {
  return new Bridge(options);
}
