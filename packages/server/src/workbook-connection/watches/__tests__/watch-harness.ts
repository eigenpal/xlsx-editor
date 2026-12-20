/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A trusted, in-process model of the supervised read facade of one session, for the watch tests:
// sheets of view cells, a revision, a result generation with a writer token, checked view pages
// with exact cursors (protocol version 3), held replies, and queued failures. It is no
// supervisor: no worker, no file, no evaluation, no network.
import type { ViewCell } from '../../../workbook/protocol';
import { ManualScheduler } from '../../__tests__/harness';
import type {
  BridgeAccessResult,
  BridgeCursor,
  BridgeViewPage,
  BridgeViewQuery,
} from '../../ports';
import { createWatchHub } from '../hub';
import type {
  AuditCheck,
  AuditDecision,
  WatchHostMessage,
  WatchHub,
  WatchHubOptions,
  WatchLimits,
  WatchPageMessage,
} from '../types';

export { ManualScheduler };

export const GEN = 'a1b2c3d4e5f60718293a4b5c6d7e8f90';
export const HANDLE = Object.freeze({ session: 's-1', generation: GEN });
export const TOKEN = 'grant-token-not-for-clients';
export const SHEETS: ReadonlyMap<string, number> = new Map([
  ['Items', 0],
  ['Notes', 1],
]);

export const num = (row: number, col: number, value: number, extra: Partial<ViewCell> = {}) =>
  Object.freeze({
    row,
    col,
    value: { kind: 'number', value },
    formula: false,
    stale: false,
    origin: 'stored',
    ...extra,
  }) as ViewCell;

export const text = (row: number, col: number, value: string) =>
  Object.freeze({
    row,
    col,
    value: { kind: 'string', value },
    formula: false,
    stale: false,
    origin: 'stored',
  }) as ViewCell;

type Reply = BridgeAccessResult<{ readonly revision: number; readonly page: BridgeViewPage }>;

/** The facade of one session: its sheets at one revision and one result generation. */
export class FakeFacade {
  revision = 1;
  generation = 0;
  writerToken: number | undefined = undefined;
  readonly sheets = new Map<number, ViewCell[]>();
  readonly queries: BridgeViewQuery[] = [];
  readonly tokens: string[] = [];
  /** Failures of the next reads, in order: an access failure or a page refusal. */
  readonly failures: (string | Extract<BridgeViewPage, { ok: false }>)[] = [];
  /** Pages of the next reads that replace the computed page, in order. */
  readonly forged: BridgeViewPage[] = [];
  /** When set, each reply waits until `release` is called. */
  hold = false;
  #held: (() => void)[] = [];

  get held(): number {
    return this.#held.length;
  }

  /** Releases the held replies, oldest first. */
  release(count = this.#held.length): void {
    for (const run of this.#held.splice(0, count)) run();
  }

  read = (handle: unknown, token: string, query: BridgeViewQuery): Promise<Reply> => {
    if (handle !== HANDLE) throw new Error('handle copied');
    this.queries.push(query);
    this.tokens.push(token);
    // The reply is computed now, from the state at the call, and may arrive later.
    const reply = this.#reply(query);
    if (!this.hold) return Promise.resolve(reply);
    return new Promise((resolve) => this.#held.push(() => resolve(reply)));
  };

  #reply(query: BridgeViewQuery): Reply {
    const failure = this.failures.shift();
    if (typeof failure === 'string') return { ok: false, failure };
    if (failure) return { ok: true, value: { revision: this.revision, page: failure } };
    const forged = this.forged.shift();
    if (forged) return { ok: true, value: { revision: this.revision, page: forged } };
    if (query.revision !== this.revision)
      return {
        ok: true,
        value: {
          revision: this.revision,
          page: { ok: false, refusal: 'stale-revision', revision: this.revision },
        },
      };
    if (query.generation !== this.generation || query.writerToken !== this.writerToken)
      return {
        ok: true,
        value: {
          revision: this.revision,
          page: {
            ok: false,
            refusal: 'stale-generation',
            revision: this.revision,
            generation: this.generation,
            ...(this.writerToken === undefined ? {} : { writerToken: this.writerToken }),
          },
        },
      };
    const cells = this.sheets.get(query.sheet);
    if (!cells)
      return {
        ok: true,
        value: {
          revision: this.revision,
          page: { ok: false, refusal: 'unknown-sheet', revision: this.revision },
        },
      };
    const a = query.area;
    const from = query.after ?? { row: a.r0, col: a.c0, sequence: 0 };
    const inside = cells.filter(
      (c) =>
        c.row >= a.r0 &&
        c.row <= a.r1 &&
        c.col >= a.c0 &&
        c.col <= a.c1 &&
        (c.row > from.row || (c.row === from.row && c.col >= from.col))
    );
    const listed = inside.slice(0, query.maxCells);
    const lastCell = listed.at(-1);
    let next: BridgeCursor | null = null;
    if (inside.length > listed.length && lastCell) {
      const wrap = lastCell.col >= a.c1;
      next = {
        revision: this.revision,
        generation: this.generation,
        ...(this.writerToken === undefined ? {} : { writerToken: this.writerToken }),
        sheet: query.sheet,
        area: a,
        row: wrap ? lastCell.row + 1 : lastCell.row,
        col: wrap ? a.c0 : lastCell.col + 1,
        sequence: from.sequence + 1,
      };
    }
    return {
      ok: true,
      value: {
        revision: this.revision,
        page: {
          ok: true,
          revision: this.revision,
          generation: this.generation,
          ...(this.writerToken === undefined ? {} : { writerToken: this.writerToken }),
          sheet: query.sheet,
          sequence: from.sequence,
          cells: Object.freeze(listed),
          next,
        },
      },
    };
  }
}

export interface Setup {
  readonly hub: WatchHub;
  readonly facade: FakeFacade;
  readonly scheduler: ManualScheduler;
  readonly sent: WatchHostMessage[];
  readonly audits: AuditCheck[];
  /** The decision of the next audit checks; a function decides per check. */
  audit: AuditDecision | ((check: AuditCheck) => AuditDecision);
  grant: string | null;
  /** Throws on the next send when set. */
  failSend: boolean;
}

/** A hub over a fake facade with the Items sheet, its channel up. */
export function setup(
  options: {
    limits?: Partial<WatchLimits>;
    cells?: ViewCell[];
    reveal?: WatchHubOptions['reveal'];
    disconnect?: WatchHubOptions['disconnect'];
    send?: WatchHubOptions['send'];
  } = {}
): Setup {
  const facade = new FakeFacade();
  facade.sheets.set(0, options.cells ?? [num(0, 0, 1), num(0, 1, 2), num(1, 0, 3), num(2, 2, 9)]);
  facade.sheets.set(1, []);
  const scheduler = new ManualScheduler();
  const sent: WatchHostMessage[] = [];
  const audits: AuditCheck[] = [];
  const s = {
    facade,
    scheduler,
    sent,
    audits,
    audit: 'allow',
    grant: TOKEN,
    failSend: false,
  } as unknown as Setup & { hub: WatchHub };
  s.hub = createWatchHub({
    session: { handle: HANDLE, revision: 1 },
    access: facade,
    grant: () => s.grant,
    audit: (check) => {
      audits.push(check);
      return typeof s.audit === 'function' ? s.audit(check) : s.audit;
    },
    sheetOrdinal: (name) => SHEETS.get(name) ?? null,
    send: (m) => {
      if (s.failSend) throw new Error('channel fault');
      sent.push(m);
      options.send?.(m);
    },
    scheduler,
    ...(options.limits ? { limits: options.limits } : {}),
    ...(options.reveal ? { reveal: options.reveal } : {}),
    ...(options.disconnect ? { disconnect: options.disconnect } : {}),
  });
  s.hub.channelUp();
  // The first message of each channel; the cases below start after it.
  if (sent.length !== 1 || sent[0]!.kind !== 'watch-ready') throw new Error('no watch-ready');
  sent.length = 0;
  return s;
}

/** A watch request. */
export const watch = (
  watchId: number,
  range: { top: number; left: number; bottom: number; right: number },
  extra: { sheet?: string; credit?: number; replaces?: number } = {}
) => ({
  kind: 'watch',
  watchId,
  sheet: extra.sheet ?? 'Items',
  range,
  credit: extra.credit ?? 4,
  ...(extra.replaces === undefined ? {} : { replaces: extra.replaces }),
});

export const A1_C3 = { top: 0, left: 0, bottom: 2, right: 2 };

/** The pages of the sent messages, optionally of one watch. */
export const pages = (sent: readonly WatchHostMessage[], watchId?: number) =>
  sent.filter(
    (m): m is WatchPageMessage =>
      m.kind === 'watch-page' && (watchId === undefined || m.watchId === watchId)
  );

/** Lets started host callbacks and replies run: for a test whose read is held, unlike `settled`. */
export async function flush(): Promise<void> {
  for (let tick = 0; tick < 50; tick += 1) await null;
}

/** Acknowledges every page sent and not yet acknowledged, in order, until quiet. */
export async function ackAll(s: Setup): Promise<void> {
  const acked = new Set<WatchPageMessage>();
  for (let round = 0; round < 100; round += 1) {
    await s.hub.settled();
    const open = pages(s.sent).filter((p) => !acked.has(p));
    if (open.length === 0) return;
    for (const p of open) {
      acked.add(p);
      s.hub.receive({
        kind: 'watch-ack',
        watchId: p.watchId,
        version: p.version,
        sequence: p.sequence,
      });
    }
  }
}

/** The cells of the last complete delivery of a watch, as `row,col=text/state`. */
export function delivered(sent: readonly WatchHostMessage[], watchId: number): string[] | null {
  const all = pages(sent, watchId);
  const last = all.filter((p) => p.last).at(-1);
  if (!last) return null;
  return all
    .filter((p) => p.version === last.version)
    .flatMap((p) => p.cells.map((c) => `${c.row},${c.col}=${c.text}/${c.state}`));
}
