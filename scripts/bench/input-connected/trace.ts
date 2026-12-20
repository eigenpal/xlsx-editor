// Join one synthetic client, transport and writer. The executor and the client share
// performance.now(). The supervisor's test clock has a different origin and rate.
// Keep only run-local ordinals and work counts. No labels come from the workbook.
import type { SupervisorCloseReport } from '../../../packages/server/src/supervisor/supervisor-types';
import type { JobRecord } from '../../../packages/server/src/admission/controller-types';
import { linkJobs } from './join';
import { createHash } from 'node:crypto';
import { hostMessage } from '../../../packages/core/src/editor/connection/validate';
import { strict as assert } from 'node:assert';
import type {
  ClientMessage,
  HostMessage,
} from '../../../packages/core/src/editor/connection/types';
import type { SupervisorEvent } from '../../../packages/server/src/supervisor/telemetry';
import type {
  WorkbookHandlerContext,
  HandlerReply,
} from '../../../packages/server/src/supervisor/capsule';
import { decodeRequest } from '../../../packages/server/src/supervisor/metadata';
import { decodeCalculationReply } from '../../../packages/server/src/workbook-wire/calculation-reply';

type Call = 'calculate' | 'write' | 'view';
type Step =
  'arrive' | 'admit' | 'execute' | 'publish' | 'reply' | 'current' | 'encode' | 'decode' | 'layout';
interface Dispatch {
  kind: Call;
  action: number;
  revision: number;
  id: number;
  sent: number;
}
export interface Attempt extends Dispatch {
  op: number;
  attempt: number;
  entered: number;
  left: number;
  replyBytes: number;
  result: { sequence: number; evaluated: number; reused: number; invalidated: number } | null;
}

type Delivery =
  | { kind: 'receipt'; request: number; revision: number }
  | { kind: 'current'; run: number; revision: number }
  | {
      kind: 'page';
      view: number;
      revision: number;
      run: number;
      sequence: number;
      cells: number;
      bytes: number;
    }
  | { kind: 'ack' | 'held' | 'rejected'; view: number; run: number; sequence: number };

export class Trace {
  // The collector reads this once for its origin, after the session is ready.
  #start: number | undefined;
  readonly clock = () => {
    const now = performance.now();
    this.#start ??= now;
    return now;
  };
  #generation?: string;
  #failure?: Error;
  // Transport callbacks run outside the awaited exercise. Surface the first
  // synchronous observation error in its wait loop, through the usual close path.
  capture(observe: () => void) {
    if (this.#failure) return;
    try {
      observe();
    } catch (e) {
      this.#failure = e instanceof Error ? e : new Error('failed delivery');
    }
  }
  check() {
    if (this.#failure) throw this.#failure;
  }
  #cleanup?: SupervisorCloseReport;
  closed(result: SupervisorCloseReport) {
    const {
      residents,
      jobsCancelled,
      unverifiedCleanups,
      sessionsRetained,
      retainedStorageBytes,
      heldSlots,
    } = result;
    this.#cleanup = {
      residents,
      jobsCancelled,
      unverifiedCleanups,
      sessionsRetained,
      retainedStorageBytes,
      heldSlots,
    };
    this.#generation = undefined;
  }
  readonly #sent: Dispatch[] = [];
  readonly #attempts: Attempt[] = [];
  readonly #deliveries: (Delivery & { at: number })[] = [];
  readonly #frames: {
    sequence: number;
    kind: string;
    id: number;
    generation: number;
    revision: number;
    run: number | null;
    page: number | null;
    last: boolean | null;
    at: number;
    decoded: number | null;
  }[] = [];
  readonly #expected: string[] = [];
  #decoded = 0;
  #nextRequest = 0;
  #loss = 0;
  // This trace covers three manual requests, two accepted inputs and eight one-page views.
  // Stop retaining events on overflow. A partial record cannot certify the case.
  #record<T>(list: T[], item: T) {
    if (list.length >= 64) this.#loss++;
    else list.push(item);
  }
  #time() {
    assert(this.#start !== undefined, 'action clock not started');
    return performance.now() - this.#start;
  }

  // Set for exactly one manual request in this serial workload.
  boundary?: (stage: Step, count?: number) => void;

  send(m: ClientMessage, action: number) {
    if (m.kind !== 'hello')
      assert(this.#generation && m.generation === this.#generation, 'different client generation');
    const sent = this.#time();
    switch (m.kind) {
      case 'view':
        this.#record(this.#sent, {
          kind: 'view',
          id: m.viewId,
          action,
          revision: m.revision,
          sent,
        });
        break;
      case 'command':
        this.#record(this.#sent, {
          kind: 'write',
          id: m.requestId,
          action,
          revision: m.baseRevision,
          sent,
        });
        break;
      case 'calculate':
        this.#record(this.#sent, {
          kind: 'calculate',
          id: ++this.#nextRequest,
          action,
          revision: m.revision,
          sent,
        });
        break;
      case 'page-ack':
        this.delivery({ kind: 'ack', view: m.viewId, run: m.runId, sequence: m.sequence });
        break;
    }
  }
  delivery(event: Delivery) {
    this.#record(this.#deliveries, { ...event, at: this.#time() });
  }
  #identity(m: HostMessage) {
    const generation = 1;
    assert(
      'generation' in m && this.#generation && this.#generation === m.generation,
      'different server generation'
    );
    const serial = { generation, run: null, page: null, last: null };
    switch (m.kind) {
      case 'opened':
        return { ...serial, kind: m.kind, id: 0, revision: m.revision };
      case 'page':
        return {
          ...serial,
          kind: m.kind,
          id: m.viewId,
          revision: m.revision,
          run: m.runId,
          page: m.sequence,
          last: m.last,
        };
      case 'receipt':
        assert(
          !m.duplicate && m.receipt.baseRevision === m.receipt.revision - 1,
          'unexpected edit'
        );
        return { ...serial, kind: m.kind, id: m.receipt.requestId, revision: m.receipt.revision };
      case 'calculation':
        return { ...serial, kind: m.state, id: m.runId, revision: m.revision, run: m.runId };
      default:
        throw Error('unexpected frame');
    }
  }
  // Compare the entire normalized frame privately, including receipt content
  // and cell values. Neither the message nor its fingerprint enters the report.
  #fingerprint(message: HostMessage) {
    const normalized = hostMessage(message);
    assert(normalized, 'invalid frame');
    return createHash('sha256').update(JSON.stringify(normalized)).digest('hex');
  }
  encoded(sequence: number, m: HostMessage) {
    this.#record(this.#expected, this.#fingerprint(m));
    if (m.kind === 'opened' && this.#frames.length === 0) this.#generation = m.generation;
    if (m.kind === 'page') this.boundary?.('encode');
    this.#record(this.#frames, { sequence, ...this.#identity(m), at: this.#time(), decoded: null });
  }
  receive(m: HostMessage) {
    assert(this.#expected[this.#decoded] === this.#fingerprint(m), 'changed frame');
    this.#expected[this.#decoded] = '';
    const frame = this.#frames[this.#decoded++];
    assert(frame, 'missing encoded frame');
    const { at, decoded, sequence, ...key } = frame;
    assert(sequence === this.#decoded && decoded === null && at >= 0, 'unmatched frame');
    assert.deepEqual(key, this.#identity(m), 'delivery identity');
    frame.decoded = this.#time();
    if (m.kind === 'receipt')
      this.delivery({
        kind: 'receipt',
        request: m.receipt.requestId,
        revision: m.receipt.revision,
      });
    if (m.kind === 'calculation' && m.state === 'current')
      this.delivery({ kind: 'current', run: m.runId, revision: m.revision });
    if (m.kind === 'page')
      this.delivery({
        kind: 'page',
        view: m.viewId,
        revision: m.revision,
        run: m.runId,
        sequence: m.sequence,
        cells: m.cells.length,
        bytes: m.bytes,
      });
  }
  // The trusted channel admits these actions in send order. Verify this against the
  // request metadata inside the worker, then join the supervisor by operation ID.
  enter(ctx: WorkbookHandlerContext) {
    const m = decodeRequest(ctx.body.metadata);
    const sent = this.#sent[this.#attempts.length];
    assert(
      m && sent && sent.kind === m.command && sent.revision === m.revision,
      'unexpected dispatch'
    );
    const attempt: Attempt = {
      ...sent,
      op: m.op,
      attempt: m.attempt,
      entered: this.#time(),
      left: -1,
      replyBytes: 0,
      result: null,
    };
    this.#record(this.#attempts, attempt);
    return (out: HandlerReply) => {
      attempt.left = this.#time();
      assert(out.ok, 'handler refusal');
      attempt.replyBytes = out.bytes.byteLength;
      if (attempt.kind === 'calculate') {
        const r = decodeCalculationReply(out.bytes);
        assert(r?.ok, 'missing result generation');
        attempt.result = {
          sequence: r.resultSequence,
          evaluated: r.counts.evaluations,
          reused: r.counts.reused,
          invalidated: r.counts.invalidated,
        };
        this.boundary?.('publish', r.counts.evaluations);
      }
    };
  }
  finish(events: readonly SupervisorEvent[], jobs: readonly JobRecord[]) {
    assert.equal(jobs.length, this.#attempts.length);
    assert.equal(this.#loss, 0, 'dropped events');
    assert.equal(this.#sent.length, this.#attempts.length, 'missing operation');
    this.check();
    assert(this.#cleanup, 'missing cleanup');
    const operations = linkJobs(events, jobs, this.#attempts);
    return {
      operations,
      frames: this.#frames,
      deliveries: this.#deliveries,
      cleanup: this.#cleanup,
      retired: events.filter((e) => e.kind === 'worker-retired').length,
      loss: this.#loss,
    };
  }
}
export type JoinedTrace = ReturnType<Trace['finish']>;
