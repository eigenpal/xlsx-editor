/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A trusted, in-process model of the supervised edit facade of one session, for the bridge tests:
// a receipt window, deterministic refusals, an `uncertain` commit, result generations with a
// writer token, and checked view pages with opaque cursors (protocol version 3). It is no
// supervisor: no worker, no file, no evaluation. Values are the manual quantity case of the
// acceptance plan (section 2): B2 2 → 4 gives D2 20 and D4 41 after one explicit calculation.
import type { ViewCell } from '../../workbook/protocol';
import { createConnectionBridge } from '../bridge';
import type { BridgeHostMessage } from '../contract';
import type {
  BridgeAccess,
  BridgeAccessResult,
  BridgeCalculate,
  BridgeCursor,
  BridgeLimits,
  BridgeViewPage,
  BridgeViewQuery,
  BridgeWriterAnswer,
  ConnectionBridge,
} from '../ports';

export const GEN = 'a1b2c3d4e5f60718293a4b5c6d7e8f90';
export const HANDLE = Object.freeze({ session: 's-1', generation: GEN });
export const TOKEN = 'grant-token-not-for-clients';
export const DIGEST = 'd'.repeat(64);

export class ManualScheduler {
  #now = 0;
  #timers: { at: number; run: () => void; id: number }[] = [];
  #id = 0;
  setTimeout(run: () => void, ms: number): unknown {
    this.#id += 1;
    this.#timers.push({ at: this.#now + ms, run, id: this.#id });
    return this.#id;
  }
  clearTimeout(handle: unknown): void {
    this.#timers = this.#timers.filter((t) => t.id !== handle);
  }
  get pending(): number {
    return this.#timers.length;
  }
  advance(ms: number): void {
    this.#now += ms;
    for (;;) {
      const due = this.#timers.filter((t) => t.at <= this.#now).sort((a, b) => a.at - b.at)[0];
      if (!due) return;
      this.#timers = this.#timers.filter((t) => t !== due);
      due.run();
    }
  }
}

const n = (row: number, col: number, value: number, formula = false): ViewCell => ({
  row,
  col,
  value: { kind: 'number', value },
  formula,
  stale: false,
  origin: 'stored',
});
const s = (row: number, col: number, value: string): ViewCell => ({
  row,
  col,
  value: { kind: 'string', value },
  formula: false,
  stale: false,
  origin: 'stored',
});

/** The Items sheet at a revision: totals as stored, stale after an edit, proven after a run. */
export function items(b2: number, totals: 'stored' | 'stale' | 'proven'): ViewCell[] {
  const d = (row: number, stored: number, proven: number): ViewCell =>
    totals === 'proven'
      ? { ...n(row, 3, proven, true), origin: 'proven' }
      : { ...n(row, 3, stored, true), stale: totals === 'stale' };
  return [
    s(0, 0, 'Item'),
    s(0, 1, 'Qty'),
    s(0, 2, 'Price'),
    s(0, 3, 'Total'),
    s(1, 0, 'A'),
    n(1, 1, b2),
    n(1, 2, 5),
    d(1, 10, b2 * 5),
    s(2, 0, 'B'),
    n(2, 1, 3),
    n(2, 2, 7),
    d(2, 21, 21),
    d(3, 31, b2 * 5 + 21),
  ];
}

type Failure = { readonly ok: false; readonly failure: string };

/** The facade model. Each script entry replaces the next answer of its kind. */
export class FakeAccess implements BridgeAccess {
  revision = 1;
  lastRequestId = 0;
  readonly records = new Map<number, { content: string; receipt: BridgeWriterAnswer }>();
  /** The result generation that serves each revision, with its writer token. */
  readonly served = new Map<number, { generation: number; writerToken: number }>();
  /** Cells of a revision and generation. */
  cells: (revision: number, generation: number) => readonly ViewCell[] = (revision, generation) =>
    items(revision === 1 ? 2 : 4, revision === 1 ? 'stored' : generation > 0 ? 'proven' : 'stale');
  readonly reads: BridgeViewQuery[] = [];
  readonly writes: Uint8Array[] = [];
  readonly tokens: string[] = [];
  readScript: (Failure | 'pass')[] = [];
  /** A read waits for this gate when it is set. */
  gate: Promise<void> | null = null;
  /** Facade calls in flight now, and the most at once. */
  inflight = 0;
  maxInflight = 0;
  writeScript: ('uncertain-commit' | 'uncertain' | Failure)[] = [];
  readonly #cursors = new WeakMap<object, number>();

  async read(
    handle: typeof HANDLE,
    token: string,
    q: BridgeViewQuery
  ): Promise<BridgeAccessResult<{ revision: number; page: BridgeViewPage }>> {
    this.reads.push(q);
    this.tokens.push(token);
    this.inflight += 1;
    this.maxInflight = Math.max(this.maxInflight, this.inflight);
    try {
      if (this.gate) await this.gate;
      return this.#read(handle, q);
    } finally {
      this.inflight -= 1;
    }
  }

  #read(
    handle: typeof HANDLE,
    q: BridgeViewQuery
  ): BridgeAccessResult<{ revision: number; page: BridgeViewPage }> {
    if (handle !== HANDLE) return { ok: false, failure: 'unknown-session' };
    const scripted = this.readScript.shift();
    if (scripted && scripted !== 'pass') return scripted;
    const page = (p: BridgeViewPage) => ({
      ok: true as const,
      value: { revision: this.revision, page: p },
    });
    if (q.revision !== this.revision)
      return page({ ok: false, refusal: 'stale-revision', revision: this.revision });
    const serve = this.served.get(q.revision);
    const generation = serve?.generation ?? 0;
    if (q.generation !== generation || (generation > 0 && q.writerToken !== serve!.writerToken))
      return page({
        ok: false,
        refusal: 'stale-generation',
        revision: q.revision,
        generation,
        ...(generation > 0 ? { writerToken: serve!.writerToken } : {}),
      });
    if (q.sheet !== 0) return page({ ok: false, refusal: 'unknown-sheet', revision: q.revision });
    const inside = this.cells(q.revision, generation).filter(
      (c) => c.row >= q.area.r0 && c.row <= q.area.r1 && c.col >= q.area.c0 && c.col <= q.area.c1
    );
    const start = q.after === null ? 0 : this.#cursors.get(q.after);
    if (start === undefined)
      return page({ ok: false, refusal: 'stale-cursor', revision: q.revision });
    const cells = inside.slice(start, start + q.maxCells);
    const end = start + cells.length;
    const sequence = q.after === null ? 0 : q.after.sequence;
    let next: BridgeCursor | null = null;
    if (end < inside.length) {
      const at = inside[end]!;
      next = Object.freeze({
        revision: q.revision,
        generation,
        ...(generation > 0 ? { writerToken: serve!.writerToken } : {}),
        sheet: q.sheet,
        area: q.area,
        row: at.row,
        col: at.col,
        sequence: sequence + 1,
      });
      this.#cursors.set(next, end);
    }
    return page({
      ok: true,
      revision: q.revision,
      generation,
      ...(generation > 0 ? { writerToken: serve!.writerToken } : {}),
      sheet: q.sheet,
      sequence,
      cells,
      next,
    });
  }

  async write(
    handle: typeof HANDLE,
    token: string,
    bytes: Uint8Array
  ): Promise<BridgeAccessResult<{ revision: number; answer: BridgeWriterAnswer }>> {
    this.writes.push(bytes);
    this.tokens.push(token);
    this.inflight += 1;
    this.maxInflight = Math.max(this.maxInflight, this.inflight);
    await null;
    this.inflight -= 1;
    if (handle !== HANDLE) return { ok: false, failure: 'unknown-session' };
    const scripted = this.writeScript.shift();
    if (scripted !== undefined && typeof scripted === 'object') return scripted;
    if (scripted === 'uncertain') return { ok: false, failure: 'uncertain' };
    const body = JSON.parse(new TextDecoder().decode(bytes)) as {
      requestId: number;
      baseRevision: number;
      generation: string;
    };
    const { requestId, baseRevision, generation, ...rest } = body;
    const content = JSON.stringify({ baseRevision, ...rest });
    const answer = (a: BridgeWriterAnswer) =>
      scripted === 'uncertain-commit'
        ? ({ ok: false, failure: 'uncertain' } as const)
        : ({ ok: true, value: { revision: this.revision, answer: a } } as const);
    const refuse = (code: string) => ({
      ok: true as const,
      value: {
        revision: this.revision,
        answer: { kind: 'refused' as const, code, revision: this.revision },
      },
    });
    if (generation !== GEN) return refuse('stale-generation');
    if (requestId <= this.lastRequestId) {
      const r = this.records.get(requestId);
      if (!r) return refuse('request-expired');
      if (r.content !== content) return refuse('request-reused');
      const receipt = (r.receipt as Extract<BridgeWriterAnswer, { kind: 'committed' }>).receipt;
      return answer({ kind: 'duplicate', receipt });
    }
    if (requestId !== this.lastRequestId + 1) return refuse('request-gap');
    if (baseRevision !== this.revision) return refuse('stale-revision');
    const receipt = {
      requestId,
      baseRevision,
      revision: baseRevision + 1,
      outcome: 'accepted' as const,
      contentDigest: DIGEST,
    };
    this.revision += 1;
    this.lastRequestId = requestId;
    const committed: BridgeWriterAnswer = { kind: 'committed', receipt };
    this.records.set(requestId, { content, receipt: committed });
    return answer(committed);
  }
}

export interface Setup {
  readonly access: FakeAccess;
  readonly scheduler: ManualScheduler;
  readonly sent: BridgeHostMessage[];
  readonly bridge: ConnectionBridge;
  readonly calls: { calculate: number; disconnect: number };
  grant: string | null;
  /** Receives a message and waits until the bridge is quiet. */
  send(m: unknown): Promise<void>;
  of<K extends BridgeHostMessage['kind']>(kind: K): Extract<BridgeHostMessage, { kind: K }>[];
  clear(): void;
}

export function setup(
  options: { calculate?: BridgeCalculate; limits?: Partial<BridgeLimits> } = {}
): Setup {
  const access = new FakeAccess();
  const scheduler = new ManualScheduler();
  const sent: BridgeHostMessage[] = [];
  const calls = { calculate: 0, disconnect: 0 };
  const box: { grant: string | null } = { grant: TOKEN };
  const calculate: BridgeCalculate | undefined = options.calculate
    ? (req, signal, progress) => {
        calls.calculate += 1;
        return options.calculate!(req, signal, progress);
      }
    : undefined;
  const bridge = createConnectionBridge({
    session: { handle: HANDLE, revision: 1 },
    access,
    grant: () => box.grant,
    sheetOrdinal: (name) => (name === 'Items' ? 0 : name === 'Other' ? 1 : null),
    ...(calculate ? { calculate } : {}),
    send: (m) => sent.push(structuredClone(m)),
    disconnect: () => {
      calls.disconnect += 1;
    },
    scheduler,
    ...(options.limits ? { limits: options.limits } : {}),
  });
  const result: Setup = {
    access,
    scheduler,
    sent,
    bridge,
    calls,
    get grant() {
      return box.grant;
    },
    set grant(v) {
      box.grant = v;
    },
    async send(m) {
      bridge.receive(m);
      await bridge.settled();
    },
    of: (kind) => sent.filter((m) => m.kind === kind) as never,
    clear: () => {
      sent.length = 0;
    },
  };
  return result;
}

export const AREA = { top: 0, left: 0, bottom: 3, right: 3 };
export const hello = (lastRequestId = 0) => ({ kind: 'hello', generation: GEN, lastRequestId });
export const edit = (requestId: number, baseRevision: number, value = 4) => ({
  kind: 'command',
  generation: GEN,
  requestId,
  baseRevision,
  command: {
    kind: 'edit',
    ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value } }],
    selectionBefore: null,
    selectionAfter: null,
  },
});
export const view = (
  viewId: number,
  revision: number,
  credit = 4,
  sheet = 'Items',
  range = AREA
) => ({
  kind: 'view',
  generation: GEN,
  revision,
  viewId,
  sheet,
  range,
  credit,
});
export const ack = (viewId: number, sequence: number, runId = 0) => ({
  kind: 'page-ack',
  generation: GEN,
  viewId,
  runId,
  sequence,
});
export const calculate = (revision: number) => ({
  kind: 'calculate',
  generation: GEN,
  revision,
  scope: { kind: 'workbook' },
});
