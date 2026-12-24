// The client side of a connected workbook session (server task 5.1, private trial). A host opts
// in by creating a controller with its transport and calling `connect`; nothing is sent before.
// The controller is a deterministic state machine: the host reports every message and every
// channel change, the timers come from an injected scheduler, and the host hears the results
// through small callback ports. It holds session state outside the workbook tree and no module
// global.
//
// Rules, from the server design (sections 2 and 6):
// - One command is in flight at a time, with the next contiguous request id and the confirmed
//   revision as its base. A retry sends the identical message again; the writer answers a retry
//   of a recorded request with its receipt (`duplicate`), and the input settles once. A request
//   id takes other content only after a definite refusal, and only when no reply of an earlier
//   copy can still come.
// - Pending input is bounded to eight inputs and 512 KiB, and one command to 256 KiB. It stays
//   separate from confirmed values. On a lost channel it waits; a hello on the next channel
//   settles what the writer recorded. A request whose receipt left the window has an unknown
//   outcome: it is kept for correction, never replayed. A new generation replays no old input.
// - A cancel of an input in flight only marks it: its receipt or a definite refusal settles it.
//   A `closed` refusal is not definite: an earlier copy can be in the writer, so the input stays
//   in flight until a hello after `resync` settles it.
// - Views and calculations are bound to a revision; a late page, reply or run is dropped. The
//   host may send four pages before an acknowledgement; a slow reader holds them, and one more is
//   a flow violation. An acknowledgement names the run of its page. A newer run restarts the
//   view on the host with a full credit: held pages of older runs leave the hold unacknowledged,
//   and a late page is not held. A repeated or backward page cursor is dropped and starts
//   nothing. A typed refusal of the active view fails it (`view-refused`); the client asks again
//   only when the same request could succeed later.
// - Every loop is bounded: sends of one command, hellos after a gap, and fresh views after a gap
//   or a violation. Each message from the host causes a bounded number of sends.
//
// The host keeps the order of messages in each direction of a channel, and answers a hello only
// after every earlier message of the session, or after it dropped them with the old channel.

import type {
  CalculationReason,
  CalculationState,
  ClientMessage,
  CommandMessage,
  CommandSize,
  ConnectionCommand,
  ConnectionFault,
  ConnectionPhase,
  ConnectionPorts,
  ConnectionRange,
  ConnectionRefusalCode,
  ConnectionScheduler,
  ConnectionStatus,
  ConnectionTransport,
  HostMessage,
  OpenedMessage,
  PageMessage,
  PublishedView,
  UnconfirmedInput,
  ViewRefusalCode,
  ViewRefusedMessage,
  ViewState,
} from './types.ts';
import { hostMessage } from './validate.ts';
import { MAX_OUTSTANDING_PAGES, PageHold, ViewAssembler } from './views.ts';
import { ConnectionTrace, type TraceReport } from './trace.ts';
import { estimateCommandBytes, InputBook, type InFlight } from './inputs.ts';

export {
  MAX_COMMAND_BYTES,
  MAX_PENDING_BYTES,
  MAX_PENDING_INPUTS,
  MAX_UNCONFIRMED_INPUTS,
} from './inputs.ts';
/** The most sends of one command, the first included. */
export const MAX_SENDS = 4;
/** The time to wait for a receipt before a retry, doubled for each retry. */
export const RECEIPT_WAIT_MS = 2_000;
/** The most hellos in a row that settle a gap or a stale generation without progress. */
export const MAX_RESYNCS = 3;
/** The most fresh views in a row after a gap, a violation or an oversized view. */
export const MAX_VIEW_RESTARTS = 3;
/** The most rounds of notifications for one call, when ports call the controller again. */
const MAX_NOTIFY_ROUNDS = 16;
/** The most messages that wait while the host answers inside `send`. */
const MAX_INBOX = 64;

export type SubmitResult =
  | { readonly ok: true; readonly inputId: number }
  | { readonly ok: false; readonly code: ConnectionFault | 'disposed' };

export type CalculateResult =
  | { readonly ok: true }
  | { readonly ok: false; readonly code: 'offline' | 'disposed' | 'pending-input' };

export interface PendingInput {
  readonly inputId: number;
  readonly command: ConnectionCommand;
  readonly state: 'queued' | 'in-flight';
  readonly cancelRequested: boolean;
}

export interface ConnectionOptions {
  readonly transport: ConnectionTransport;
  readonly scheduler: ConnectionScheduler;
  readonly ports?: ConnectionPorts;
  /** The host's encoded size of a command; a conservative estimate without it. */
  readonly sizeOf?: CommandSize;
}

export class ConnectionController {
  readonly #transport: ConnectionTransport;
  readonly #scheduler: ConnectionScheduler;
  readonly #ports: ConnectionPorts;
  readonly #sizeOf: CommandSize;
  readonly #trace = new ConnectionTrace();
  readonly #views = new ViewAssembler();
  readonly #hold = new PageHold();
  readonly #inputs = new InputBook();
  readonly #listeners = new Set<() => void>();
  #phase: ConnectionPhase = 'idle';
  #channel = true;
  #generation: string | null = null;
  #revision = -1;
  #lastRequestId = 0;
  #calculation: CalculationState = 'stored';
  #calculationReason: CalculationReason | null = null;
  #latestRun = 0;
  #results = 0;
  #nextView = 1;
  #wanted: { sheet: string; range: ConnectionRange } | null = null;
  #published: PublishedView | null = null;
  #viewState: ViewState = 'none';
  #viewRefusal: ViewRefusalCode | null = null;
  #paused = false;
  #resyncs = 0;
  #viewRestarts = 0;
  #error: ConnectionRefusalCode | ConnectionFault | null = null;
  #outViews: PublishedView[] = [];
  #lastStatus = '';
  #notifying = false;
  #advanceQueue = false;
  #sending = 0;
  #inbox: unknown[] = [];

  constructor(options: ConnectionOptions) {
    this.#transport = options.transport;
    this.#scheduler = options.scheduler;
    this.#ports = options.ports ?? {};
    this.#sizeOf = options.sizeOf ?? ((c) => estimateCommandBytes(c));
  }

  // ---- Host calls -----------------------------------------------------------------------------

  /** Open the session: the host opted in. Nothing is sent before this call. */
  connect(): void {
    if (this.#phase !== 'idle') return;
    this.#phase = this.#channel ? 'connecting' : 'offline';
    if (this.#channel) this.#hello();
    this.#notify();
  }

  /** The host lost its channel: in-flight input keeps an unknown outcome until the next hello. */
  channelDown(): void {
    if (this.#phase === 'disposed') return;
    this.#offline();
    this.#notify();
  }

  #offline(): void {
    this.#channel = false;
    this.#stopTimer();
    // Discard the whole partial view, including pages that have arrived.
    // Only a new complete view can establish current results after reconnect.
    this.#releaseView();
    this.#viewState = this.#published ? 'stale' : 'none';
    if (this.#phase === 'online' || this.#phase === 'connecting') {
      this.#phase = 'offline';
      this.#trace.note('offline');
    }
  }

  /** The host has a channel again: resume the session with a hello. */
  channelUp(): void {
    if (this.#phase === 'disposed') return;
    // A new channel can have a new bridge for the same writer. Run numbers
    // belong to the bridge. View ids continue across channels, so no page
    // from a previous view can supply results for the new request.
    if (!this.#channel) this.#latestRun = 0;
    this.#channel = true;
    if (this.#phase === 'offline' || this.#phase === 'failed') {
      this.#phase = 'connecting';
      this.#resyncs = 0;
      this.#hello();
    }
    this.#notify();
  }

  /**
   * Settle the session again after `resync-required` or `failed`: a hello with the generation and
   * the last receipt. Kept inputs stay for correction; queued inputs go after the hello.
   */
  resync(): void {
    if (this.#phase !== 'resync-required' && this.#phase !== 'failed' && this.#phase !== 'offline')
      return;
    this.#resyncs = 0;
    // A user can explicitly retry an exhausted request. Keep the total sends
    // for receipt and cancellation decisions across every channel.
    const first = this.#inputs.inFlight?.input ?? this.#inputs.queued[0];
    if (first) first.attempts = 0;
    if (!this.#channel) this.#phase = 'offline';
    else {
      this.#phase = 'connecting';
      this.#hello();
    }
    this.#notify();
  }

  /** One message that the host decoded. Anything out of type or bound is dropped whole. */
  receive(raw: unknown): void {
    if (this.#phase === 'disposed' || this.#phase === 'unauthorized')
      return this.#trace.note('late');
    // A host that answers inside `send` would change the state in the middle of a step: its
    // messages wait, in order and bounded, until the step ends.
    if (this.#sending > 0 || this.#notifying) {
      if (this.#inbox.length < MAX_INBOX) this.#inbox.push(raw);
      else this.#error = 'flow-violation';
      return;
    }
    this.#take(raw);
    // Discarded deliveries have no editor work. Local actions such as a
    // cancellation can change the pending list without changing the status.
    this.#notify(true);
  }

  #take(raw: unknown): void {
    if (this.#phase === 'disposed' || this.#phase === 'unauthorized')
      return this.#trace.note('late');
    const message = hostMessage(raw);
    if (!message) this.#fault();
    else this.#dispatch(message);
  }

  /** End the session: release the view, stop every timer and settle every input `disposed`. */
  dispose(): void {
    if (this.#phase === 'disposed') return;
    const view = this.#views.request;
    const release = view && this.#generation && this.#phase === 'online' && this.#channel;
    this.#stopTimer();
    this.#phase = 'disposed';
    this.#inputs.dispose();
    this.#views.clear();
    this.#viewState = 'none';
    this.#viewRefusal = null;
    this.#hold.take();
    this.#published = null;
    if (release)
      this.#send({ kind: 'release-view', generation: this.#generation!, viewId: view.viewId });
    this.#trace.note('dispose');
    this.#notify();
    this.#listeners.clear();
  }

  // ---- Editor calls ---------------------------------------------------------------------------

  /** Queue one command. It waits while the channel is down; the queue is bounded. */
  submit(command: ConnectionCommand): SubmitResult {
    if (this.#phase === 'disposed') return { ok: false, code: 'disposed' };
    if (this.#phase === 'unauthorized') return { ok: false, code: 'unauthorized' };
    const bytes = this.#sizeOf(command);
    // The host can close the session while it measures the command.
    const { phase } = this.status();
    if (phase === 'disposed' || phase === 'unauthorized') return { ok: false, code: phase };
    const admitted = this.#inputs.admit(command, bytes);
    if (!admitted.ok) return admitted;
    this.#trace.note('input', { input: admitted.input.inputId });
    this.#pump();
    this.#notify();
    return { ok: true, inputId: admitted.input.inputId };
  }

  /**
   * Cancel an input. A queued input settles `cancelled`, and a kept one leaves the list. An input
   * in flight can have been applied: it is only marked, and its receipt or a definite refusal
   * settles it. Returns whether the input left now.
   */
  cancel(inputId: number): boolean {
    const left = this.#inputs.cancel(inputId);
    if (left) this.#trace.note('discard', { input: inputId });
    this.#notify();
    return left;
  }

  /** Cancel every input that was not sent, such as offline input that the user discards. */
  discardQueued(): number {
    const n = this.#inputs.cancelQueued();
    this.#notify();
    return n;
  }

  /** Show `range` of `sheet`: a new view, bound to the confirmed revision. */
  setView(sheet: string, range: ConnectionRange): void {
    if (this.#phase === 'disposed') return;
    this.#wanted = { sheet, range };
    this.#requestView();
    this.#notify();
  }

  /** A slow reader: hold pages, unacknowledged, within the credit of the transport. */
  pauseViews(): void {
    this.#paused = true;
  }

  /** Take the held pages in order, and acknowledge each one that the reader consumed. */
  resumeViews(): void {
    if (!this.#paused) return;
    this.#paused = false;
    for (const page of this.#hold.take()) this.#page(page);
    this.#notify();
  }

  /** Ask the writer to calculate the confirmed revision (manual mode). */
  calculate(
    scope: { kind: 'workbook' } | { kind: 'sheet'; sheet: string } = { kind: 'workbook' }
  ): CalculateResult {
    if (this.#phase === 'disposed') return { ok: false, code: 'disposed' };
    if (this.#phase !== 'online' || !this.#channel || !this.#generation)
      return { ok: false, code: 'offline' };
    if (this.#inputs.waiting !== 0) return { ok: false, code: 'pending-input' };
    const sent = this.#send({
      kind: 'calculate',
      generation: this.#generation,
      revision: this.#revision,
      scope,
    });
    this.#notify();
    return sent ? { ok: true } : { ok: false, code: 'offline' };
  }

  /** How many results the host has published here. It orders a late reply against them. */
  get results(): number {
    return this.#results;
  }

  /**
   * The writer held no result of the confirmed revision when `seen` results were published here,
   * so that result is not current. A later one can be: it stays. In both cases a new view gives
   * what the writer holds now.
   */
  withdrawResults(seen: number): void {
    if (this.#phase !== 'online' || this.#calculation !== 'current') return;
    if (seen === this.#results) this.#setCalculation('stale');
    this.#requestView();
    this.#notify();
  }

  // ---- Reads ----------------------------------------------------------------------------------

  status(): ConnectionStatus {
    return {
      phase: this.#phase,
      generation: this.#generation,
      revision: this.#revision,
      pending: this.#inputs.waiting,
      pendingBytes: this.#inputs.bytes,
      heldPages: this.#hold.size,
      calculation: this.#calculation,
      calculationReason: this.#calculationReason,
      view: this.#viewState,
      viewRefusal: this.#viewRefusal,
      error: this.#error,
    };
  }

  /** Inputs that wait for the writer, oldest first. */
  pending(): readonly PendingInput[] {
    const flying = this.#inputs.inFlight;
    const of = (i: { inputId: number; command: ConnectionCommand; cancelRequested: boolean }) => ({
      inputId: i.inputId,
      command: i.command,
      cancelRequested: i.cancelRequested,
    });
    return [
      ...(flying ? [{ ...of(flying.input), state: 'in-flight' as const }] : []),
      ...this.#inputs.queued.map((i) => ({ ...of(i), state: 'queued' as const })),
    ];
  }

  /** Inputs that the writer refused, or whose outcome is unknown, kept for correction. */
  unconfirmed(): readonly UnconfirmedInput[] {
    return [...this.#inputs.kept];
  }

  /** The last complete view, or null. It can be stale: read `status().view`. */
  view(): PublishedView | null {
    return this.#published;
  }

  trace(): TraceReport {
    return this.#trace.report();
  }

  subscribe(listener: () => void): () => void {
    if (this.#phase === 'disposed') return () => {};
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  // ---- Messages -------------------------------------------------------------------------------

  #dispatch(m: HostMessage): void {
    if (m.kind === 'denied') return this.#denied(m.code);
    if (m.kind === 'opened') return this.#opened(m);
    // Every other message belongs to the generation that the client holds.
    if (m.generation !== this.#generation) return this.#trace.note('late');
    switch (m.kind) {
      case 'receipt': {
        const flying = this.#inputs.inFlight;
        if (!flying || m.receipt.requestId !== flying.message.requestId)
          return this.#trace.note('late', { request: m.receipt.requestId });
        if (m.receipt.baseRevision !== flying.message.baseRevision) return this.#fault();
        this.#trace.note(m.duplicate ? 'duplicate' : 'receipt', {
          input: flying.input.inputId,
          request: m.receipt.requestId,
          revision: m.receipt.revision,
        });
        this.#confirm(flying, m.receipt.revision, m.receipt.outcome === 'accepted');
        return this.#pump();
      }
      case 'refused':
        return this.#refused(m.requestId, m.code, m.revision);
      case 'invalidated':
        if (m.revision < this.#revision) return this.#trace.note('late', { revision: m.revision });
        this.#revision = m.revision;
        this.#setCalculation('stale');
        return this.#requestView();
      case 'calculation':
        if (m.revision !== this.#revision || m.runId < this.#latestRun)
          return this.#trace.note('late', { revision: m.revision, run: m.runId });
        this.#latestRun = m.runId;
        // The host restarted an unacknowledged view for this run: older held pages are obsolete.
        this.#dropHeld(m.runId);
        this.#setCalculation(m.state, m.reason ?? null);
        this.#trace.note('calculation', { revision: m.revision, run: m.runId });
        // A new result: the shown view is stale until its pages arrive.
        if (m.state === 'current') {
          this.#results += 1;
          this.#requestView();
        }
        return;
      case 'page':
        return this.#arrive(m);
      case 'view-refused':
        return this.#viewRefused(m);
    }
  }

  /**
   * The host refused the active view: it sends no more pages of it, and holds nothing for it.
   * A refusal that the same request would get again (`unknown-sheet`, `too-large`, `forbidden`)
   * forgets the range; any other leaves it for the next revision or open to ask again.
   */
  #viewRefused(m: ViewRefusedMessage): void {
    const req = this.#views.request;
    if (!req || m.viewId !== req.viewId) return this.#trace.note('late', { view: m.viewId });
    this.#views.clear();
    this.#hold.take();
    this.#viewState = 'failed';
    this.#viewRefusal = m.code;
    this.#error = 'view-refused';
    if (m.code === 'unknown-sheet' || m.code === 'too-large' || m.code === 'forbidden')
      this.#wanted = null;
    this.#trace.note('fault', { view: m.viewId });
  }

  #setCalculation(state: CalculationState, reason: CalculationReason | null = null): void {
    this.#calculation = state;
    this.#calculationReason = reason;
  }

  #opened(m: OpenedMessage): void {
    if (this.#phase !== 'connecting') return this.#trace.note('late');
    // Within one generation the writer never goes back: an older state is a late reply.
    if (
      m.generation === this.#generation &&
      (m.revision < this.#revision || m.lastRequestId < this.#lastRequestId)
    )
      return this.#trace.note('late', { revision: m.revision });
    if (this.#generation !== null && m.generation !== this.#generation) {
      // Another open of the workbook: no old input applies to it.
      this.#stopTimer();
      this.#inputs.keepAll('generation-changed');
      this.#error = 'generation-changed';
    }
    if (m.generation !== this.#generation) this.#latestRun = 0;
    this.#generation = m.generation;
    this.#revision = m.revision;
    this.#lastRequestId = m.lastRequestId;
    this.#setCalculation(m.calculation, m.calculationReason ?? null);
    this.#phase = 'online';
    this.#trace.note('online', { revision: m.revision });
    const flying = this.#inputs.inFlight;
    if (flying) {
      const id = flying.message.requestId;
      const receipt = m.receipts.find((r) => r.requestId === id);
      if (receipt && receipt.baseRevision === flying.message.baseRevision) {
        // The writer recorded the request before the channel went down: settle it once.
        this.#trace.note('recovered', { input: flying.input.inputId, request: id });
        // The hello already supplied the latest revision, request window
        // and calculation state. This receipt only settles a pending input.
        this.#settleReceipt(receipt.revision, receipt.outcome === 'accepted');
      } else if (id <= m.lastRequestId) {
        // Its receipt left the window, or another client took the id: the outcome is unknown.
        this.#stopTimer();
        this.#inputs.settleInFlight('kept', 'request-expired');
        this.#phase = 'resync-required';
        this.#error = 'request-expired';
      } else if (id === m.lastRequestId + 1 && flying.message.baseRevision === m.revision) {
        // Not recorded: send the identical message again, also when a cancel was asked; a copy
        // of it can still be on its way, and the request id cannot carry other content.
        this.#resend(flying);
      } else {
        // Not recorded, and its base moved: the user decides.
        this.#stopTimer();
        this.#inputs.settleInFlight('kept', 'stale-revision');
      }
    }
    this.#requestView();
    this.#pump();
  }

  #refused(requestId: number, code: ConnectionRefusalCode, revision: number): void {
    const flying = this.#inputs.inFlight;
    if (!flying || requestId !== flying.message.requestId)
      return this.#trace.note('late', { request: requestId });
    this.#trace.note('refused', { input: flying.input.inputId, request: requestId, revision });
    this.#stopTimer();
    if (code === 'busy') {
      // Nothing applied. A cancelled input that went once settles now; any other goes again,
      // the same, because another copy of it can still reach the writer.
      if (flying.input.cancelRequested && flying.input.sends === 1) {
        this.#inputs.settleInFlight('cancelled');
        return this.#pump();
      }
      return this.#later(flying);
    }
    this.#error = code;
    switch (code) {
      case 'request-gap':
      case 'stale-generation':
        // The client's view of the session is wrong: settle it with a hello, input first again.
        this.#inputs.land();
        return this.#resyncAfterGap();
      case 'request-expired':
        this.#inputs.settleInFlight('kept', code);
        this.#phase = 'resync-required';
        return;
      case 'forbidden':
        this.#inputs.settleInFlight('kept', code);
        return this.#denied(code);
      case 'request-reused':
        this.#inputs.settleInFlight('kept', code);
        this.#phase = 'failed';
        return;
      case 'closed':
        // The session closed, and an earlier copy can still be in the writer: the input stays
        // in flight, unsettled, and its request id is not given to another input. A hello after
        // `resync` settles it from the writer's receipts, or sends it again, the same.
        this.#phase = 'resync-required';
        return;
      case 'stale-revision':
        this.#revision = revision;
        this.#setCalculation('stale');
        this.#inputs.settleInFlight('kept', code);
        this.#requestView();
        return this.#next(flying);
      default:
        this.#inputs.settleInFlight('kept', code);
        return this.#next(flying);
    }
  }

  /**
   * The request id is free again after a definite refusal. When more copies of the refused
   * message were sent, their replies can still come, and each names the same request id: a
   * hello goes first, and the writer answers it after every earlier message of the channel.
   * Only then does the next input take the id, so no reply is taken for another input.
   */
  #next(refused: InFlight): void {
    if (refused.input.sends <= 1) return this.#pump();
    this.#phase = 'connecting';
    this.#hello();
  }

  /** A page arrives: a paused reader holds it within the credit, else the reader takes it. */
  #arrive(m: PageMessage): void {
    const req = this.#views.request;
    if (this.#paused && req && m.viewId === req.viewId) {
      const latest = m.revision === this.#revision ? this.#latestRun : 0;
      // A late page takes no credit: the host gave it back when it restarted the view.
      if (m.revision < req.revision || m.runId < latest)
        return this.#trace.note('late', { view: m.viewId, run: m.runId });
      this.#dropHeld(m.runId);
      if (this.#hold.hold(m)) return this.#trace.note('page', { view: m.viewId, run: m.runId });
      this.#hold.take();
      return this.#restartView('flow-violation');
    }
    this.#page(m);
  }

  #page(m: PageMessage): void {
    const outcome = this.#views.accept(m, m.revision === this.#revision ? this.#latestRun : 0);
    const fields = { view: m.viewId, revision: m.revision, run: m.runId };
    switch (outcome.kind) {
      case 'late':
      case 'duplicate':
        return this.#trace.note('late', fields);
      case 'partial':
        this.#trace.note('page', fields);
        return this.#ack(m);
      case 'published':
        // A view of an older revision than the confirmed one is stale as soon as it lands.
        this.#published = outcome.view;
        this.#outViews.push(outcome.view);
        this.#viewState = m.revision === this.#revision ? 'current' : 'stale';
        this.#viewRestarts = 0;
        this.#trace.note('publish', fields);
        return this.#ack(m);
      case 'gap':
        this.#trace.note('gap', fields);
        return this.#restartView('view-gap');
      case 'too-large':
        this.#trace.note('fault', fields);
        return this.#restartView('view-too-large');
      case 'bad':
        this.#fault();
        return this.#restartView('bad-message');
    }
  }

  /** Drop held pages of runs older than `runId`, unacknowledged. */
  #dropHeld(runId: number): void {
    const dropped = this.#hold.dropBefore(runId);
    if (dropped > 0) this.#trace.note('late', { run: runId });
  }

  #denied(code: 'unauthorized' | 'revoked' | 'expired' | 'forbidden'): void {
    this.#stopTimer();
    // Discard held and queued deliveries without acknowledging a closed grant.
    this.#hold.take();
    this.#views.clear();
    this.#outViews.length = 0;
    this.#published = null;
    this.#viewState = 'none';
    this.#viewRefusal = null;
    this.#phase = 'unauthorized';
    this.#error = code;
    this.#trace.note('fault');
  }

  // ---- Steps ----------------------------------------------------------------------------------

  #settleReceipt(revision: number, accepted: boolean): void {
    const flying = this.#inputs.inFlight!;
    this.#stopTimer();
    this.#inputs.settleInFlight(accepted ? 'confirmed' : 'no-op', null, {
      baseRevision: flying.message.baseRevision,
      revision,
    });
    this.#resyncs = 0;
  }

  #confirm(flying: InFlight, revision: number, accepted: boolean): void {
    this.#settleReceipt(revision, accepted);
    this.#lastRequestId = flying.message.requestId;
    if (revision < this.#revision) return;
    this.#revision = revision;
    if (accepted) {
      this.#setCalculation('stale');
      this.#requestView();
    }
  }

  /** Reconcile receipts and the mirror before issuing a new command. */
  #pump(): void {
    this.#advanceQueue = true;
  }

  #sendNext(): void {
    if (this.#phase !== 'online' || !this.#channel || this.#inputs.inFlight) return;
    const generation = this.#generation;
    if (!generation) return;
    const flying = this.#inputs.fly((input): CommandMessage =>
      Object.freeze({
        kind: 'command',
        generation,
        requestId: this.#lastRequestId + 1,
        baseRevision: this.#revision,
        command: input.command,
      })
    );
    if (flying) this.#resend(flying);
  }

  #resend(flying: InFlight): void {
    if (flying.input.attempts >= MAX_SENDS) return this.#exhausted(flying);
    flying.input.sends += 1;
    flying.input.attempts += 1;
    const fields = { input: flying.input.inputId, request: flying.message.requestId };
    this.#trace.note(flying.input.sends === 1 ? 'send' : 'retry', {
      ...fields,
      attempt: flying.input.sends,
    });
    this.#send(flying.message);
    if (this.#phase === 'online' && this.#channel && this.#inputs.inFlight === flying)
      this.#wait(flying, RECEIPT_WAIT_MS * 2 ** (flying.input.attempts - 1));
  }

  /** Wait for a receipt; after the wait, retry the same message, a bounded number of times. */
  #wait(flying: InFlight, ms: number): void {
    this.#stopTimer();
    // The host can reuse handles. Only the current callback owns this wait.
    const timer = { handle: undefined as unknown };
    flying.timer = timer;
    timer.handle = this.#scheduler.setTimeout(() => {
      if (flying.timer !== timer) return;
      flying.timer = undefined;
      if (this.#inputs.inFlight !== flying || this.#phase !== 'online' || !this.#channel) return;
      this.#resend(flying);
      this.#notify();
    }, ms);
  }

  /** A busy writer: send the same message after a wait, within the same bound. */
  #later(flying: InFlight): void {
    if (flying.input.attempts >= MAX_SENDS) return this.#exhausted(flying);
    this.#wait(flying, RECEIPT_WAIT_MS);
  }

  /** The sends are spent and the outcome is unknown: a hello after `resync` settles it. */
  #exhausted(flying: InFlight): void {
    this.#phase = 'failed';
    this.#error = 'retry-exhausted';
    this.#trace.note('fault', { input: flying.input.inputId });
  }

  #resyncAfterGap(): void {
    this.#resyncs += 1;
    if (this.#resyncs > MAX_RESYNCS) {
      this.#phase = 'failed';
      this.#error = 'resync-exhausted';
      return this.#trace.note('fault');
    }
    this.#phase = 'connecting';
    this.#hello();
  }

  /** A fresh view after the confirmed revision or the wanted range changed. */
  #requestView(): void {
    this.#viewRestarts = 0;
    if (this.#published) this.#viewState = 'stale';
    this.#sendView();
  }

  /** A fresh view after a gap, a violation or an oversized view: a bounded number in a row. */
  #restartView(code: ConnectionFault): void {
    this.#error = code;
    this.#viewRestarts += 1;
    if (this.#viewRestarts > MAX_VIEW_RESTARTS) {
      this.#releaseView();
      this.#viewState = 'failed';
      return this.#trace.note('fault');
    }
    this.#sendView();
  }

  #sendView(): void {
    const wanted = this.#wanted;
    if (!wanted || this.#phase !== 'online' || !this.#channel || !this.#generation) return;
    this.#releaseView();
    if (!this.#channel || this.#phase !== 'online') return;
    const viewId = this.#nextView++;
    this.#views.start({
      viewId,
      sheet: wanted.sheet,
      range: wanted.range,
      revision: this.#revision,
    });
    if (!this.#published) this.#viewState = 'loading';
    else if (this.#viewState === 'failed') this.#viewState = 'stale';
    this.#viewRefusal = null;
    this.#trace.note('view', { view: viewId, revision: this.#revision });
    this.#send({
      kind: 'view',
      generation: this.#generation,
      revision: this.#revision,
      viewId,
      sheet: wanted.sheet,
      range: wanted.range,
      credit: MAX_OUTSTANDING_PAGES,
    });
  }

  #releaseView(): void {
    const old = this.#views.request;
    this.#hold.take();
    this.#views.clear();
    if (old && this.#generation && this.#channel)
      this.#send({ kind: 'release-view', generation: this.#generation, viewId: old.viewId });
  }

  #ack(m: PageMessage): void {
    if (!this.#generation || !this.#channel) return;
    this.#send({
      kind: 'page-ack',
      generation: this.#generation,
      viewId: m.viewId,
      runId: m.runId,
      sequence: m.sequence,
    });
  }

  #hello(): void {
    this.#send({
      kind: 'hello',
      generation: this.#generation,
      lastRequestId: this.#lastRequestId,
      textConversion: true,
    });
  }

  #fault(): void {
    this.#error = 'bad-message';
    this.#trace.note('fault');
  }

  #stopTimer(): void {
    const flying = this.#inputs.inFlight;
    if (flying?.timer !== undefined) {
      const timer = flying.timer;
      flying.timer = undefined;
      this.#scheduler.clearTimeout(timer.handle);
    }
  }

  #send(message: ClientMessage): boolean {
    this.#sending += 1;
    try {
      this.#transport.send(message);
      return true;
    } catch {
      // The writer may already have the bytes. Keep any command in flight
      // until a new hello resolves its outcome.
      if (this.#phase !== 'disposed') this.#offline();
      return false;
    } finally {
      this.#sending -= 1;
    }
  }

  /**
   * Tell the host what changed, after the state change finished: settlements and published
   * views in order, the status when it changed, then the listeners. A port that calls the
   * controller again only adds to what this loop drains, in a bounded number of rounds; the
   * next call delivers what is left.
   */
  #notify(inbound = false): void {
    if (this.#notifying) return;
    this.#notifying = true;
    try {
      for (let round = 0; round < MAX_NOTIFY_ROUNDS; round += 1) {
        // Messages that the host gave inside `send` come first, in order.
        for (let n = 0; n < MAX_INBOX && this.#inbox.length > 0; n += 1)
          this.#take(this.#inbox.shift());
        const settled = this.#inputs.drain();
        const views = this.#outViews.splice(0);
        const status = this.status();
        const key = JSON.stringify(status);
        const changed = key !== this.#lastStatus;
        const quiet = settled.length === 0 && views.length === 0 && !changed;
        if ((inbound || round > 0) && quiet && this.#inbox.length === 0 && !this.#advanceQueue)
          break;
        for (const s of settled) this.#ports.settled?.(s);
        for (const v of views) this.#ports.view?.(v);
        if (changed) {
          this.#lastStatus = key;
          this.#ports.status?.(status);
        }
        if (this.#advanceQueue && !this.#inbox.length) {
          this.#advanceQueue = false;
          this.#sendNext();
        }
        for (const listener of [...this.#listeners]) listener();
      }
    } finally {
      this.#notifying = false;
    }
  }
}
