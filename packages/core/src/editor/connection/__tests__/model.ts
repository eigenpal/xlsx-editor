// A small model of the writer and of the channel, for property checks of the controller. It
// follows the server design (sections 2 and 6), and it is no server: one session, a receipt
// window, a busy writer, deterministic refusals at a fixed base, foreign writes, another open of
// the workbook, and view pages within the client's credit.
//
// The channel keeps the order of messages in each direction and delays them for any number of
// steps. A lost channel loses every message to the client and a suffix of the messages to the
// host; the rest reach the host before anything of the next channel. Replies to them are lost.

import { ConnectionController } from '../controller.ts';
import type {
  ClientMessage,
  ConnectionCommand,
  HostMessage,
  InputSettlement,
  PageMessage,
} from '../types.ts';
import { DIGEST, ManualScheduler } from './harness.ts';

/** A seeded generator of numbers in [0, 1). */
export function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4_294_967_296;
  };
}

export const generationOf = (n: number) => String(n).padStart(32, 'g');

/** The tag of an input: the number that its one op writes. */
export const tagOf = (command: ConnectionCommand) =>
  command.kind === 'edit' &&
  command.ops[0]?.op === 'setCellValue' &&
  command.ops[0].value.type === 'number'
    ? command.ops[0].value.value
    : -1;

export const tagged = (tag: number): ConnectionCommand => ({
  kind: 'edit',
  ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: tag } }],
  selectionBefore: null,
  selectionAfter: null,
});

interface Recorded {
  requestId: number;
  baseRevision: number;
  revision: number;
  content: string;
}

interface HostView {
  viewId: number;
  pages: PageMessage[];
  sent: number;
  outstanding: number;
  credit: number;
}

export interface Weather {
  busy: number;
  foreign: number;
  repeatPage: number;
}

export class ModelHost {
  generationIndex = 1;
  generation = generationOf(1);
  revision = 0;
  lastRequestId = 0;
  receipts: Recorded[] = [];
  view: HostView | null = null;
  /** Applications of each tag, over every generation. */
  readonly applied = new Map<number, number>();
  readonly window: number;

  constructor(
    readonly rand: () => number,
    window = 4
  ) {
    this.window = window;
  }

  reopen(): void {
    this.generationIndex += 1;
    this.generation = generationOf(this.generationIndex);
    this.revision = 0;
    this.lastRequestId = 0;
    this.receipts = [];
    this.view = null;
  }

  /** A write of another client: a new revision and an invalidation. */
  foreignWrite(): HostMessage[] {
    this.revision += 1;
    return [
      {
        kind: 'invalidated',
        generation: this.generation,
        revision: this.revision,
        invalidation: { scope: 'workbook' },
      },
    ];
  }

  handle(m: ClientMessage, weather: Weather): HostMessage[] {
    switch (m.kind) {
      case 'hello':
        return [this.#opened()];
      case 'command':
        return this.#command(m, weather);
      case 'view': {
        if (m.generation !== this.generation) return [];
        const count = 1 + Math.floor(this.rand() * 3);
        const pages: PageMessage[] = [];
        for (let s = 0; s < count; s += 1)
          pages.push({
            kind: 'page',
            generation: this.generation,
            revision: this.revision,
            runId: 0,
            viewId: m.viewId,
            sequence: s,
            last: s === count - 1,
            bytes: 1 + Math.floor(this.rand() * 256 * 1024),
            cells: [{ row: m.range.top, col: m.range.left, text: String(s), state: 'stored' }],
          });
        this.view = { viewId: m.viewId, pages, sent: 0, outstanding: 0, credit: m.credit };
        return this.#pages(weather);
      }
      case 'page-ack': {
        const view = this.view;
        if (!view || m.generation !== this.generation || m.viewId !== view.viewId) return [];
        view.outstanding -= 1;
        if (view.outstanding < 0) throw new Error('an acknowledgement of no page');
        return this.#pages(weather);
      }
      case 'release-view':
        if (this.view?.viewId === m.viewId) this.view = null;
        return [];
      case 'calculate':
        return [];
    }
  }

  #pages(weather: Weather): HostMessage[] {
    const view = this.view;
    if (!view) return [];
    const out: HostMessage[] = [];
    while (view.sent < view.pages.length && view.outstanding < view.credit) {
      out.push(view.pages[view.sent]!);
      view.sent += 1;
      view.outstanding += 1;
    }
    // A host that sends a page again breaks the credit: the client must stay bounded.
    if (view.sent > 0 && this.rand() < weather.repeatPage) out.push(view.pages[view.sent - 1]!);
    return out;
  }

  #opened(): HostMessage {
    const receipts = this.receipts.map((r) => this.#receipt(r));
    return {
      kind: 'opened',
      generation: this.generation,
      revision: this.revision,
      lastRequestId: this.lastRequestId,
      oldestRequestId: receipts[0]?.requestId ?? 0,
      receipts,
      calculation: 'stored',
    };
  }

  #receipt(r: Recorded) {
    return {
      requestId: r.requestId,
      baseRevision: r.baseRevision,
      revision: r.revision,
      outcome: 'accepted' as const,
      contentDigest: DIGEST,
    };
  }

  #refuse(requestId: number, code: string): HostMessage {
    return {
      kind: 'refused',
      generation: this.generation,
      requestId,
      code,
      revision: this.revision,
    } as HostMessage;
  }

  #command(m: Extract<ClientMessage, { kind: 'command' }>, weather: Weather): HostMessage[] {
    if (m.generation !== this.generation) return [this.#refuse(m.requestId, 'stale-generation')];
    const content = JSON.stringify(m.command);
    if (m.requestId <= this.lastRequestId) {
      const r = this.receipts.find((x) => x.requestId === m.requestId);
      if (!r) return [this.#refuse(m.requestId, 'request-expired')];
      if (r.content !== content || r.baseRevision !== m.baseRevision)
        return [this.#refuse(m.requestId, 'request-reused')];
      return [this.#reply(r, true)];
    }
    if (m.requestId > this.lastRequestId + 1) return [this.#refuse(m.requestId, 'request-gap')];
    if (this.rand() < weather.busy) return [this.#refuse(m.requestId, 'busy')];
    if (m.baseRevision !== this.revision) return [this.#refuse(m.requestId, 'stale-revision')];
    // A store refusal follows from the content at a fixed base: every copy gets the same one.
    const tag = tagOf(m.command);
    if (tag % 5 === 0) return [this.#refuse(m.requestId, 'store-refused')];
    this.applied.set(tag, (this.applied.get(tag) ?? 0) + 1);
    const r: Recorded = {
      requestId: m.requestId,
      baseRevision: this.revision,
      revision: this.revision + 1,
      content,
    };
    this.revision += 1;
    this.lastRequestId = m.requestId;
    this.receipts.push(r);
    if (this.receipts.length > this.window) this.receipts.shift();
    return [this.#reply(r, false)];
  }

  #reply(r: Recorded, duplicate: boolean): HostMessage {
    return {
      kind: 'receipt',
      generation: this.generation,
      duplicate,
      receipt: this.#receipt(r),
      invalidation: { scope: 'workbook' },
    };
  }
}

/** Reasons after which the writer can have applied an input. */
const UNKNOWN = new Set(['request-expired', 'retry-exhausted', 'generation-changed']);

/** The controller, the host and the channel between them, with the checks of every step. */
export class World {
  readonly scheduler = new ManualScheduler();
  readonly host: ModelHost;
  readonly c: ConnectionController;
  readonly toHost: { epoch: number; m: ClientMessage }[] = [];
  readonly toClient: { epoch: number; m: HostMessage }[] = [];
  readonly settled = new Map<number, InputSettlement>();
  readonly submitted = new Map<number, number>();
  readonly faults: string[] = [];
  weather: Weather = { busy: 0, foreign: 0, repeatPage: 0 };
  epoch = 0;
  up = true;
  disposed = false;
  maxSendsPerStep = 0;
  #tag = 1;
  #sentThisStep = 0;

  constructor(readonly rand: () => number) {
    this.host = new ModelHost(rand);
    this.c = new ConnectionController({
      transport: { send: (m) => this.#send(m) },
      scheduler: this.scheduler,
      ports: { settled: (s) => this.#settled(s) },
    });
  }

  #fault(code: string): void {
    if (this.faults.length < 8) this.faults.push(code);
  }

  #send(m: ClientMessage): void {
    this.#sentThisStep += 1;
    if (this.disposed) this.#fault('send-after-dispose');
    if (!this.up) this.#fault('send-while-down');
    if (m.kind === 'command' && this.settled.has(tagOf(m.command)))
      this.#fault('settled-input-sent');
    this.toHost.push({ epoch: this.epoch, m });
  }

  #settled(s: InputSettlement): void {
    const tag = this.submitted.get(s.inputId);
    if (tag === undefined) return this.#fault('unknown-ticket');
    if (this.settled.has(tag)) this.#fault('settled-twice');
    this.settled.set(tag, s);
    const applied = this.host.applied.get(tag) ?? 0;
    if ((s.outcome === 'confirmed' || s.outcome === 'no-op') && applied !== 1)
      this.#fault('confirmed-not-applied');
  }

  /** One step, and the checks that hold after every step. */
  step(action: () => void): void {
    this.#sentThisStep = 0;
    action();
    this.maxSendsPerStep = Math.max(this.maxSendsPerStep, this.#sentThisStep);
    const status = this.c.status();
    if (status.pending > 8) this.#fault('pending-inputs');
    if (status.pendingBytes > 512 * 1024) this.#fault('pending-bytes');
    if (status.heldPages > 4) this.#fault('held-pages');
    for (const n of this.host.applied.values()) if (n > 1) this.#fault('applied-twice');
    if (this.host.view && this.host.view.outstanding > this.host.view.credit)
      this.#fault('host-past-credit');
  }

  submit(): void {
    const tag = this.#tag;
    const r = this.c.submit(tagged(tag));
    if (r.ok) {
      this.submitted.set(r.inputId, tag);
      this.#tag += 1;
    }
  }

  deliverToHost(): void {
    const next = this.toHost.shift();
    if (!next) return;
    const replies = this.host.handle(next.m, this.weather);
    // Replies on a lost channel are lost.
    if (next.epoch === this.epoch && this.up)
      for (const m of replies) this.toClient.push({ epoch: this.epoch, m });
  }

  deliverToClient(): void {
    const next = this.toClient.shift();
    if (next) this.c.receive(next.m);
  }

  foreignWrite(): void {
    const replies = this.host.foreignWrite();
    if (this.up) for (const m of replies) this.toClient.push({ epoch: this.epoch, m });
  }

  channelDown(): void {
    if (!this.up) return;
    this.up = false;
    this.toClient.length = 0;
    // A suffix of the messages to the host is lost; the rest still arrive, before the next channel.
    const keep = Math.floor(this.rand() * (this.toHost.length + 1));
    this.toHost.length = keep;
    this.epoch += 1;
    this.c.channelDown();
  }

  channelUp(): void {
    if (this.up) return;
    this.up = true;
    this.c.channelUp();
  }

  /** The checks after a fair drain: every message delivered and every input settled. */
  finalChecks(): void {
    if (this.c.status().pending !== 0) this.#fault('pending-after-drain');
    for (const [, tag] of this.submitted) {
      const s = this.settled.get(tag);
      if (!s) {
        this.#fault('never-settled');
        continue;
      }
      const applied = this.host.applied.get(tag) ?? 0;
      const definite =
        s.outcome === 'cancelled' || (s.outcome === 'kept' && !UNKNOWN.has(s.reason ?? ''));
      if (definite && applied !== 0) this.#fault('refused-but-applied');
    }
  }

  /** A fair channel: no loss, no busy writer, every message delivered, the user resyncs. */
  drain(limit: number): number {
    this.weather = { busy: 0, foreign: 0, repeatPage: 0 };
    this.step(() => this.channelUp());
    this.step(() => this.c.resumeViews());
    let steps = 0;
    while (steps < limit) {
      const phase = this.c.status().phase;
      const quiet = this.toHost.length === 0 && this.toClient.length === 0;
      if (quiet && this.c.status().pending === 0 && phase === 'online') return steps;
      steps += 1;
      if (phase === 'failed' || phase === 'resync-required') this.step(() => this.c.resync());
      else if (this.toHost.length > 0) this.step(() => this.deliverToHost());
      else if (this.toClient.length > 0) this.step(() => this.deliverToClient());
      else this.step(() => this.scheduler.advance(30_000));
    }
    return steps;
  }
}
