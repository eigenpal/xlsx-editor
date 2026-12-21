/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The opt-in watch endpoint of a host bridge (server task 5.1; design sections 2 and 4). It makes
 * the watch hub (`hub.ts`) on the bridge's own session, facade, grant, sheet map, timer and cell
 * text, with the host's separate audit decision and audit channel (`BridgeWatchOptions`). The
 * bridge feeds the hub each revision, result, lost result, resume, denial and end that it learns.
 * What a read of the hub reveals goes back to the bridge as a host report (`observe`), in the
 * bridge's own order. Without the option there is no hub and no endpoint.
 */
import type { BridgeWatchEndpoint, ConnectionBridgeOptions } from '../ports';
import { createWatchHub } from './hub';
import type { WatchHub, WatchResult } from './types';

export interface WatchAttachment {
  readonly hub: WatchHub;
  readonly endpoint: BridgeWatchEndpoint;
}

/**
 * The hub and its endpoint for the host, or `null` when the host did not enable watches. The
 * bridge makes it in its constructor, when its session is the one of `options`. `observe` is the
 * bridge's host report.
 */
export function attachWatches(
  options: ConnectionBridgeOptions,
  runs: PublicationRuns,
  observe: (change: WatchResult) => void
): WatchAttachment | null {
  const w = options.watches;
  if (w === undefined) return null;
  if (w === null || typeof w !== 'object') throw new TypeError('bridge watches');
  const hub = createWatchHub({
    session: { handle: options.session.handle, revision: options.session.revision },
    access: options.access,
    grant: options.grant,
    audit: w.audit,
    sheetOrdinal: options.sheetOrdinal,
    send: w.send,
    ...(w.disconnect ? { disconnect: w.disconnect } : {}),
    reveal: observe,
    reserve: (change) => runs.discover(change),
    scheduler: options.scheduler,
    ...(w.limits ? { limits: w.limits } : {}),
    ...(options.text ? { text: options.text } : {}),
  });
  const endpoint: BridgeWatchEndpoint = Object.freeze({
    receive: (raw: unknown) => hub.receive(raw),
    channelUp: () => hub.channelUp(),
    channelDown: () => hub.channelDown(),
    counters: () => hub.counters(),
  });
  return { hub, endpoint };
}

/**
 * Each independent reader can discover a new result first. Reserve its number before a watch
 * can publish a page. An editor report can be delayed or several reports can combine. Only a
 * report for that same publication can take its reserved number. Keep one reservation.
 */
export class PublicationRuns {
  #serial = 0;
  #discovery: WatchResult | undefined;

  discover(change: WatchResult): number {
    this.#discovery = change;
    return ++this.#serial;
  }

  next(revision: number, result?: { generation: number; writerToken: number } | null): number {
    const seen = this.#discovery;
    this.#discovery = undefined;
    if (
      result !== undefined &&
      seen?.revision === revision &&
      seen.generation === (result?.generation ?? 0) &&
      seen.writerToken === result?.writerToken
    )
      return this.#serial;
    return ++this.#serial;
  }

  advanced(run: number): boolean {
    return run < this.#serial;
  }
}
