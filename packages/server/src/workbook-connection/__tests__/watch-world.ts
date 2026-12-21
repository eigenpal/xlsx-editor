/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The host bridge with its opt-in watch endpoint, the trusted facade model of the bridge tests
// (`harness.ts`) and an in-memory audit client, with JSON text on the audit wire in both
// directions. The audit client checks the order of what it receives, acknowledges pages,
// subscribes again after each `watch-ready`, and keeps only the current delivery of each watch.
// No worker, no file, no evaluation, no network.
import { expect } from 'bun:test';
import { createConnectionBridge } from '../bridge';
import type { BridgeCell, BridgeHostMessage, BridgeRange } from '../contract';
import type { BridgeCalculate, BridgeLimits } from '../ports';
import type { AuditCheck, AuditDecision, WatchHostMessage, WatchLimits } from '../watches/types';
import { FakeAccess, HANDLE, ManualScheduler, TOKEN } from './harness';

export interface WatchSpec {
  readonly sheet: string;
  readonly range: BridgeRange;
  readonly credit?: number;
}

interface Held {
  readonly id: number;
  version: number;
  run: number;
  revision: number;
  next: number;
  /** A page of the current delivery was lost: the rest of it is ignored until a resync. */
  gap: boolean;
  stale: boolean;
  pages: BridgeCell[][];
  done: ReadonlyMap<string, string> | null;
}

/** The audit client: subscribes, checks order, acknowledges, and subscribes again on a channel. */
export class AuditClient {
  channel = 0;
  autoAck = true;
  /** Lose the next page that arrives, as on a gap of the transport. */
  loseNext = false;
  readonly log: WatchHostMessage[] = [];
  readonly endings: string[] = [];
  readonly #specs = new Map<string, WatchSpec>();
  readonly #names = new Map<number, string>();
  readonly #held = new Map<string, Held>();
  readonly #acks: object[] = [];
  #nextId = 1;

  constructor(private readonly send: (m: object) => void) {}

  watch(name: string, spec: WatchSpec): void {
    this.#specs.set(name, spec);
    this.#subscribe(name);
  }

  unwatch(name: string): void {
    const held = this.#held.get(name);
    this.#specs.delete(name);
    if (held) this.send({ kind: 'unwatch', watchId: held.id });
  }

  resync(name: string): void {
    const held = this.#held.get(name)!;
    held.gap = false;
    this.send({ kind: 'watch-resync', watchId: held.id, version: held.version });
  }

  ackAll(): void {
    for (const ack of this.#acks.splice(0)) this.send(ack);
  }

  /** The values of the last complete delivery: `row,col` to `text/state`. */
  values(name: string): Record<string, string> {
    return Object.fromEntries(this.#held.get(name)?.done ?? []);
  }

  held(name: string): Readonly<Held> | undefined {
    return this.#held.get(name);
  }

  #subscribe(name: string): void {
    const spec = this.#specs.get(name)!;
    const id = this.#nextId;
    this.#nextId += 1;
    this.#names.set(id, name);
    this.#held.set(name, {
      id,
      version: 0,
      run: 0,
      revision: 0,
      next: 0,
      gap: false,
      stale: false,
      pages: [],
      done: null,
    });
    this.send({
      kind: 'watch',
      watchId: id,
      sheet: spec.sheet,
      range: spec.range,
      credit: spec.credit ?? 4,
    });
  }

  receive(m: WatchHostMessage): void {
    this.log.push(m);
    if (m.kind === 'watch-ready') {
      // A new channel: every earlier watch is gone. Subscribe again, with ids from 1.
      expect(m.channel).toBeGreaterThan(this.channel);
      this.channel = m.channel;
      this.#nextId = 1;
      this.#names.clear();
      this.#held.clear();
      this.#acks.length = 0;
      for (const name of this.#specs.keys()) this.#subscribe(name);
      return;
    }
    expect(m.channel).toBe(this.channel);
    if (m.kind === 'watch-denied' || m.kind === 'watch-closed') {
      this.endings.push(`${m.kind}:${m.code}`);
      return;
    }
    const name = this.#names.get(m.watchId);
    expect(name).toBeDefined();
    const held = this.#held.get(name!)!;
    expect(held.id).toBe(m.watchId);
    switch (m.kind) {
      case 'watch-refused':
      case 'watch-removed':
        this.endings.push(m.kind === 'watch-refused' ? `${m.kind}:${m.code}` : m.kind);
        this.#held.delete(name!);
        return;
      case 'watch-stale':
        expect(m.version).toBe(held.version);
        expect(m.revision).toBeGreaterThanOrEqual(held.revision);
        held.stale = true;
        return;
      case 'watch-page': {
        // Versions, revisions and runs never fall; pages of one delivery are contiguous.
        expect(m.version).toBeGreaterThanOrEqual(held.version);
        if (m.version > held.version) {
          expect(m.sequence).toBe(0);
          expect(m.revision).toBeGreaterThanOrEqual(held.revision);
          expect(m.runId).toBeGreaterThanOrEqual(held.run);
          held.version = m.version;
          held.pages = [];
          held.next = 0;
          held.gap = false;
        } else {
          expect(m.revision).toBe(held.revision);
          expect(m.runId).toBe(held.run);
        }
        held.revision = m.revision;
        held.run = m.runId;
        if (this.loseNext) {
          this.loseNext = false;
          held.gap = true;
          return;
        }
        if (held.gap) return;
        expect(m.sequence).toBe(held.next);
        held.next += 1;
        held.pages.push([...m.cells]);
        const ack = {
          kind: 'watch-ack',
          watchId: m.watchId,
          version: m.version,
          sequence: m.sequence,
        };
        if (this.autoAck) this.send(ack);
        else this.#acks.push(ack);
        if (m.last) {
          held.done = new Map(
            held.pages.flat().map((c) => [`${c.row},${c.col}`, `${c.text}/${c.state}`])
          );
          held.stale = false;
        }
        return;
      }
    }
  }
}

export interface WorldOptions {
  readonly calculate?: BridgeCalculate;
  readonly limits?: Partial<BridgeLimits>;
  readonly watchLimits?: Partial<WatchLimits>;
  /** Without watches: the bridge as every existing caller makes it. */
  readonly watches?: boolean;
}

/** The bridge, the facade model, the editor channel's messages and the audit client. */
export function world(options: WorldOptions = {}) {
  const access = new FakeAccess();
  const scheduler = new ManualScheduler();
  /** Messages to the editor client. */
  const sent: BridgeHostMessage[] = [];
  /** Messages on the audit wire, as text, before the audit client takes them. */
  const wire: string[] = [];
  const audits: AuditCheck[] = [];
  const box = {
    grant: TOKEN as string | null,
    audit: 'allow' as AuditDecision | ((check: AuditCheck) => AuditDecision),
    failSend: false,
    disconnects: 0,
  };
  const bridge = createConnectionBridge({
    session: { handle: HANDLE, revision: 1 },
    access,
    grant: () => box.grant,
    sheetOrdinal: (name) => (name === 'Items' ? 0 : name === 'Other' ? 1 : null),
    ...(options.calculate ? { calculate: options.calculate } : {}),
    send: (m) => sent.push(structuredClone(m)),
    scheduler,
    ...(options.limits ? { limits: options.limits } : {}),
    ...(options.watches === false
      ? {}
      : {
          watches: {
            audit: (check: AuditCheck) => {
              audits.push(check);
              return typeof box.audit === 'function' ? box.audit(check) : box.audit;
            },
            send: (m: WatchHostMessage) => {
              if (box.failSend) throw new Error('audit channel fault');
              wire.push(JSON.stringify(m));
            },
            disconnect: () => {
              box.disconnects += 1;
            },
            ...(options.watchLimits ? { limits: options.watchLimits } : {}),
          },
        }),
  });
  const client = new AuditClient((m) => bridge.watches!.receive(JSON.parse(JSON.stringify(m))));
  /** Every message that reached the audit client, as text. */
  const delivered: string[] = [];

  /** Runs the bridge and the audit wire until both are quiet. */
  async function flush(): Promise<void> {
    for (let round = 0; round < 256; round += 1) {
      await bridge.settled();
      if (wire.length === 0) return;
      for (const text of wire.splice(0)) {
        delivered.push(text);
        client.receive(JSON.parse(text) as WatchHostMessage);
      }
    }
    throw new Error('the audit wire never went quiet');
  }

  async function editor(m: unknown): Promise<void> {
    bridge.receive(m);
    await flush();
  }

  const kinds = (from = 0) => client.log.slice(from).map((m) => m.kind);
  return {
    access,
    scheduler,
    sent,
    wire,
    audits,
    box,
    bridge,
    client,
    delivered,
    flush,
    editor,
    kinds,
  };
}

export type World = ReturnType<typeof world>;

/** B2:D4 of Items: quantities, prices and the formula totals. */
export const TOTALS: WatchSpec = {
  sheet: 'Items',
  range: { top: 1, left: 1, bottom: 3, right: 3 },
};
/** A1:C1 of Items: the header row, which no edit of the cases changes. */
export const HEADER: WatchSpec = {
  sheet: 'Items',
  range: { top: 0, left: 0, bottom: 0, right: 2 },
};
