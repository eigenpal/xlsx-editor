// A deterministic host for the connection controller: a transport that records each message, a
// scheduler that runs timers only when a test advances it, ports that record what the host hears,
// and builders of host messages.

import { ConnectionController, type ConnectionOptions } from '../controller.ts';
import type {
  ClientMessage,
  CommandMessage,
  ConnectionCell,
  ConnectionCommand,
  ConnectionScheduler,
  ConnectionStatus,
  HostMessage,
  InputSettlement,
  PublishedView,
  ViewMessage,
} from '../types.ts';

export const GEN = 'a'.repeat(32);
export const GEN2 = 'b'.repeat(32);
export const DIGEST = 'd'.repeat(64);

export class ManualScheduler implements ConnectionScheduler {
  #now = 0;
  #next = 1;
  readonly timers = new Map<number, { at: number; run: () => void }>();
  setTimeout(run: () => void, ms: number): unknown {
    const id = this.#next++;
    this.timers.set(id, { at: this.#now + ms, run });
    return id;
  }
  clearTimeout(handle: unknown): void {
    this.timers.delete(handle as number);
  }
  /** Run every timer due within `ms`, in time order. */
  advance(ms: number): void {
    const end = this.#now + ms;
    for (;;) {
      const due = [...this.timers.entries()]
        .filter(([, t]) => t.at <= end)
        .sort((a, b) => a[1].at - b[1].at);
      const first = due[0];
      if (!first) break;
      this.timers.delete(first[0]);
      this.#now = first[1].at;
      first[1].run();
    }
    this.#now = end;
  }
}

export function setup(options: Pick<ConnectionOptions, 'sizeOf'> = {}) {
  const sent: ClientMessage[] = [];
  const settled: InputSettlement[] = [];
  const views: PublishedView[] = [];
  const statuses: ConnectionStatus[] = [];
  const scheduler = new ManualScheduler();
  const c = new ConnectionController({
    transport: { send: (m) => sent.push(m) },
    scheduler,
    ports: {
      settled: (s) => settled.push(s),
      view: (v) => views.push(v),
      status: (s) => statuses.push(s),
    },
    ...options,
  });
  const of = <K extends ClientMessage['kind']>(kind: K) =>
    sent.filter((m): m is Extract<ClientMessage, { kind: K }> => m.kind === kind);
  const lastCommand = () => of('command').at(-1) as CommandMessage;
  const lastView = () => of('view').at(-1) as ViewMessage;
  return { c, sent, settled, views, statuses, scheduler, of, lastCommand, lastView };
}

export const edit = (ref: string, value: number): Extract<ConnectionCommand, { kind: 'edit' }> => ({
  kind: 'edit',
  ops: [{ op: 'setCellValue', sheet: 'Items', ref, value: { type: 'number', value } }],
  selectionBefore: null,
  selectionAfter: null,
});

export const opened = (
  revision: number,
  lastRequestId = 0,
  receipts: { requestId: number; baseRevision: number }[] = [],
  generation = GEN,
  oldestRequestId = receipts[0]?.requestId ?? 0
): HostMessage => ({
  kind: 'opened',
  generation,
  revision,
  lastRequestId,
  oldestRequestId,
  receipts: receipts.map((r) => ({
    ...r,
    revision: r.baseRevision + 1,
    outcome: 'accepted' as const,
    contentDigest: DIGEST,
  })),
  calculation: 'stored',
});

export const receipt = (
  requestId: number,
  baseRevision: number,
  duplicate = false,
  outcome: 'accepted' | 'no-op' = 'accepted'
): HostMessage => ({
  kind: 'receipt',
  generation: GEN,
  duplicate,
  receipt: {
    requestId,
    baseRevision,
    revision: outcome === 'accepted' ? baseRevision + 1 : baseRevision,
    outcome,
    contentDigest: DIGEST,
  },
  invalidation: { scope: 'workbook' },
});

export const page = (
  viewId: number,
  revision: number,
  runId: number,
  sequence: number,
  last: boolean,
  cells: ConnectionCell[] = [],
  bytes = 64
): HostMessage => ({
  kind: 'page',
  generation: GEN,
  revision,
  runId,
  viewId,
  sequence,
  last,
  bytes,
  cells,
});

export const cell = (
  row: number,
  col: number,
  text: string,
  state: ConnectionCell['state'] = 'current'
) => ({
  row,
  col,
  text,
  state,
});
