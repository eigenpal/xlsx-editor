// A count can match even when a producer or one of its consumers is missing.
// Verify the direct links in order, before comparing the quantity windows.
import type { TraceRecord } from './trace.ts';
import { READ_REQUESTS, type RequestCode } from './vocabulary.ts';

/** First handoff missing from a complete, contiguous calculation trace. */
export function missingHandoff(records: readonly TraceRecord[]): number | null {
  const requests = new Map<number, TraceRecord>();
  const receipts = new Map<number, TraceRecord>();
  const replies = new Map<number, TraceRecord>();
  const outstanding = new Map<number, number>();
  const joined = new Set<number>();
  const delivered = new Set<number>();
  const invalidations = new Map<number, number>();
  const resolved = new Set<number>();
  const publications = new Map<number, TraceRecord>();

  for (const [seq, r] of records.entries()) {
    if (r.seq !== seq || r.causes.some((c) => !Number.isSafeInteger(c) || c < 0 || c >= seq))
      return seq;
    const causes = r.causes.map((c) => records[c]!);
    const request = requests.get(r.request!);
    switch (r.kind) {
      case 'receipt':
        if (r.code === 'accepted') receipts.set(r.revision!, r);
        break;
      case 'graph': {
        const receipt = receipts.get(r.revision!);
        if ((r.code === 'patch' || receipt) && (!receipt || !causes.includes(receipt))) return seq;
        break;
      }
      case 'invalidate':
        invalidations.set(r.revision!, seq);
        // Eviction, volatility and a lost proof need no graph update.
        if (
          !['eviction', 'volatile', 'lost-proof'].includes(r.code) &&
          !causes.some((c) => c.kind === 'graph' && c.revision === r.revision)
        )
          return seq;
        break;
      case 'request':
        if (request) return seq;
        if (READ_REQUESTS.includes(r.code as RequestCode)) {
          if (
            !causes.some(
              (c) =>
                (c.kind === 'publish' && c.code === 'accepted') ||
                c.kind === 'prepared' ||
                c.kind === 'invalidate'
            )
          )
            return seq;
        } else if (
          !causes.some(
            (c) => c.kind === 'invalidate' || (r.code === 'retry' && c.kind === 'request')
          )
        )
          return seq;
        requests.set(r.request!, r);
        outstanding.set(r.request!, seq);
        break;
      case 'join': {
        if (joined.has(r.request!) || delivered.has(r.request!)) return seq;
        joined.add(r.request!);
        const source = r.code === 'proven-result' ? 'publish' : 'prepared';
        if (
          !request ||
          !causes.some(
            (c) =>
              c.kind === source &&
              (source !== 'publish' || c.code === 'accepted') &&
              request.causes.includes(c.seq)
          )
        )
          return seq;
        break;
      }
      case 'prepared': {
        if (!request || !causes.includes(request)) return seq;
        if (request.code === 'explicit') {
          const dirty = invalidations.get(r.revision!);
          if (dirty === undefined || !request.causes.includes(dirty)) return request.seq;
        }
        if (!READ_REQUESTS.includes(request.code as RequestCode)) outstanding.delete(r.request!);
        break;
      }
      case 'reply':
      case 'reply-failure': {
        const run = causes.find((c) => c.kind === 'prepared' && c.request === r.request);
        if (!run || replies.has(run.seq) || resolved.has(run.seq)) return seq;
        replies.set(run.seq, r);
        break;
      }
      case 'publish': {
        const origins = new Set<number>();
        for (const c of causes) {
          if (c.request !== r.request) return seq;
          if (c.kind === 'prepared') origins.add(c.seq);
          else if (c.kind === 'reply' || c.kind === 'reply-failure') {
            for (const parent of c.causes)
              if (records[parent]!.kind === 'prepared') origins.add(parent);
          } else return seq;
        }
        if (origins.size !== 1) return seq;
        const prepared = [...origins][0]!;
        const reply = replies.get(prepared);
        if (resolved.has(prepared) || (reply && !causes.includes(reply))) return seq;
        resolved.add(prepared);
        if (r.code === 'accepted') {
          if (
            r.generation === null ||
            publications.has(r.generation) ||
            (reply && (reply.kind !== 'reply' || r.generation !== reply.generation))
          )
            return seq;
          publications.set(r.generation, r);
        }
        break;
      }
      case 'read': {
        if (!request || r.action !== request.action || delivered.has(r.request!)) return seq;
        delivered.add(r.request!);
        outstanding.delete(r.request!);
        if (r.code !== 'proven') break;
        const pub = publications.get(r.generation!);
        if (!pub) return seq;
        if (pub.request === r.request && causes.includes(pub)) break;
        if (
          !causes.includes(request) ||
          !causes.some(
            (c) =>
              c.kind === 'join' &&
              c.request === r.request &&
              c.code === 'proven-result' &&
              c.causes.includes(pub.seq)
          )
        )
          return seq;
        break;
      }
    }
  }
  return outstanding.values().next().value ?? null;
}
