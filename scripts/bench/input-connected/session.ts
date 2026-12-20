// Connect the production loopback host and transport through bounded in-memory request streams.
// The supervisor uses the production writer handlers and a test executor. It serves only a
// generated quantity workbook. One gate holds the second calculation at its handler entry.
import { supervisorClean } from '../../server-calculation/evidence';
import type { Trace } from './trace';
import { createHash } from 'node:crypto';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { fixture } from '../../../packages/server/src/authority/__tests__/support';
import { calculationWriterHost } from '../../../packages/server/src/supervisor/__tests__/calculation-writer-host';
import { input } from '../../../packages/server/src/supervisor/__tests__/writer-host';
import { attachWorkbookEdits } from '../../../packages/server/src/workbook-access/supervised-edits';
import { ManualScheduler } from '../../../packages/server/src/workbook-connection/__tests__/harness';
import { buildXlsx, c, row } from '../../fixtures/builder';
import { createLoopbackTransport } from '../../server-connected/transport/browser-transport';
import {
  createConnectedHost,
  type ConnectedHost,
} from '../../server-connected/transport/host-server';
import { ROUTES, type LoopbackLimits } from '../../server-connected/transport/protocol';
import {
  AUTHORITY,
  ORIGIN,
  FakeRequest,
  FakeResponse,
} from '../../server-connected/transport/__tests__/memory';

export const distant = {
  near: { ref: 'D500', row: 499, col: 3 },
  sparse: { ref: 'D500000', row: 499999, col: 3 },
  edge: { ref: 'XFD1048576', row: 1048575, col: 16383 },
};
export type Variant = keyof typeof distant;

// x:calcPr (CT_CalcPr, ECMA-376 Part 1, 18.2.2) with manual calculation (ST_CalcMode, 18.18.4).
// x:dimension (CT_SheetDimension, 18.3.1.35) names an extent with only 14 cells (x:c, CT_Cell,
// 18.3.1.4). The three x:f (CT_CellFormula, 18.3.1.40) carry stored x:v (ST_Xstring, 18.3.1.96).
export function quantity(variant: Variant) {
  const end = distant[variant];
  return buildXlsx({
    calcPr: 'calcMode="manual"',
    sheets: [
      {
        name: 'Items',
        dimension: 'A1:' + end.ref,
        rows:
          row(1, [c('A1', 'Item'), c('B1', 'Quantity'), c('C1', 'Price'), c('D1', 'Total')]) +
          row(2, [c('A2', 'A'), c('B2', 2), c('C2', 5), c('D2', 10, { f: 'B2*C2' })]) +
          row(3, [c('A3', 'B'), c('B3', 3), c('C3', 7), c('D3', 21, { f: 'B3*C3' })]) +
          row(4, [c('D4', 31, { f: 'SUM(D2:D3)' })]) +
          row(end.row + 1, [c(end.ref, 91)]),
      },
    ],
  });
}

interface Hold {
  resume?: (ok: boolean) => void;
}
// A test can retain an unresolved promise after close. Attach only the emptyable
// handle here, outside the scope that owns the session, response and editor.
function waitForDelivery(gate: Promise<void>, hold: Hold) {
  void gate.then(
    () => hold.resume?.(true),
    () => hold.resume?.(false)
  );
}

function exchange(endpoint: ConnectedHost, trace?: Trace) {
  // A finished HTTP response can still wait at the injected client delivery gate.
  // Stop it explicitly on close, even if its owner never opens the gate.
  const deliveries = new Set<Hold>();
  const transfer = {
    requests: 0,
    sendBytes: 0,
    replyBytes: 0,
    pending: 0,
    get held() {
      return deliveries.size;
    },
    dropNext: false,
    holdNext: null as Promise<void> | null,
  };
  const fetch = (async (input: RequestInfo | URL, init: RequestInit = {}) => {
    if (++transfer.requests > 128 || init.signal?.aborted) throw new Error('request bound');
    const url = new URL(String(input));
    const data = Buffer.from(typeof init.body === 'string' ? init.body : '');
    if (url.pathname === ROUTES.send) transfer.sendBytes += data.byteLength;
    const req = new FakeRequest(init.method ?? 'GET', url.pathname + url.search, {
      host: AUTHORITY,
      origin: ORIGIN,
      'content-length': data.byteLength,
      ...(init.headers as Record<string, string>),
    });
    const res = new FakeResponse();
    const response = Promise.withResolvers<Response>();
    const abort = () => res.destroy();
    transfer.pending++;
    init.signal?.addEventListener('abort', abort);
    res.on('finish', () => {
      const body = Buffer.concat(res.data);
      if (url.pathname === ROUTES.receive) {
        if (trace && res.status === 200) {
          const poll = JSON.parse(body.toString('utf8'));
          trace.capture(() => {
            for (const { seq, message } of poll.messages) trace.encoded(seq, message);
          });
        }
        transfer.replyBytes += body.byteLength;
        if (transfer.dropNext) {
          transfer.dropNext = false;
          response.reject(new Error('dropped poll answer'));
          return;
        }
      }
      const answer = new Response(body, {
        status: res.status,
        headers: res.headers as Record<string, string>,
      });
      if (url.pathname === ROUTES.receive && transfer.holdNext) {
        const gate = transfer.holdNext;
        transfer.holdNext = null;
        const hold: Hold = {};
        hold.resume = (ok) => {
          delete hold.resume;
          deliveries.delete(hold);
          if (ok) response.resolve(answer);
          else response.reject(new Error('delivery refused'));
        };
        deliveries.add(hold);
        waitForDelivery(gate, hold);
      } else response.resolve(answer);
    });
    res.once('close', () => {
      transfer.pending--;
      init.signal?.removeEventListener('abort', abort);
      if (!res.ended) response.reject(new Error('closed'));
    });
    endpoint.handle(req as unknown as IncomingMessage, res as unknown as ServerResponse);
    req.emit('data', data);
    req.emit('end');
    return response.promise;
  }) as typeof globalThis.fetch;
  return {
    fetch,
    transfer,
    release: () => {
      transfer.holdNext = null;
      for (const hold of deliveries) hold.resume?.(true);
    },
  };
}

export async function session(
  variant: Variant,
  limits?: Partial<LoopbackLimits>,
  trace?: Trace,
  fault?: 'unverified-cleanup'
) {
  const bytes = quantity(variant);
  const phase = {
    attempts: 0,
    waiting: false,
    deliveries: 0,
    publications: 0,
    evaluations: 0,
    errors: 0,
    reused: 0,
    warmRebuilds: 0,
    faults: 0,
    cancelled: 0,
    revision: 0,
    sequence: 0,
  };
  const gate = Promise.withResolvers<void>();
  const host = calculationWriterHost({
    extra: (worker) => ({
      async view(context) {
        const finish = trace?.enter(context);
        const answer = await worker.view(context);
        finish?.(answer);
        return answer;
      },
      async write(context) {
        const finish = trace?.enter(context);
        const answer = await worker.write(context);
        finish?.(answer);
        return answer;
      },
      async calculate(context) {
        const finish = trace?.enter(context);
        trace?.boundary?.('admit');
        phase.attempts++;
        if (phase.attempts === 2) {
          phase.waiting = true;
          await gate.promise;
          phase.waiting = false;
        }
        trace?.boundary?.('execute');
        const result = await worker.calculate(context);
        finish?.(result);
        return result;
      },
    }),
  });
  if (fault === 'unverified-cleanup') {
    host.exec.scripts.unshift({ cleanup: 'group-remains' });
    host.exec.reapCode = 'leftovers';
  }
  const f = fixture();
  const edits = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, {
    operations: ['workbook.read', 'workbook.edit', 'workbook.calculate'],
  });
  const timers = new ManualScheduler();
  const digest = createHash('sha256').update(bytes).digest('hex');
  // Run every release even after a failed setup or an assertion during the hold.
  const releases: (() => Promise<unknown>)[] = [
    async () => {
      const result = await host.settle(host.supervisor.close());
      if (!supervisorClean({ ...result })) throw Error('supervisor cleanup');
      trace?.closed(result);
    },
  ];
  let closing: Promise<void> | undefined;
  function close() {
    return (closing ??= dispose());
  }
  async function dispose() {
    gate.resolve();
    let failed = false;
    for (const release of releases.splice(0).reverse()) {
      try {
        await release();
      } catch {
        failed = true;
      }
    }
    if (failed || timers.pending || f.authority.counters().activeDecisions)
      throw Error('session cleanup');
  }
  try {
    const opened = await host.settle(
      edits.open({
        token,
        tenant: f.a.tenant,
        principal: 'user-1',
        document: f.a.document,
        upload: input(bytes),
      })
    );
    if (!opened.ok) throw new Error('open');
    const { handle, revision, summary } = opened.value;
    releases.push(() => host.settle(edits.close(handle)));
    const endpoint = createConnectedHost({
      host: {
        handle,
        revision,
        summary,
        grant: () => token,
        mode: 'manual',
        sheets: ['Items'],
        sourceSha256: digest,
        edits: {
          read: (...args) => edits.read(...args),
          write: (...args) => edits.write(...args),
          save: (...args) => edits.save(...args),
          async calculate(...args) {
            trace?.boundary?.('arrive');
            const result = await edits.calculate(...args);
            trace?.boundary?.('reply');
            if (!result.ok) {
              if (result.failure === 'preempted' || result.failure === 'cancelled')
                phase.cancelled++;
              else phase.faults++;
            } else {
              const v = result.value;
              phase.deliveries++;
              if (v.resultSequence > phase.sequence) phase.publications++;
              phase.evaluations += v.counts.evaluations;
              phase.errors += v.counts.errors;
              phase.reused += v.counts.reused;
              if (v.run === 'rebuild' && phase.deliveries > 1) phase.warmRebuilds++;
              if (
                v.diagnostic ||
                v.joined ||
                v.counts.current !== 3 ||
                v.counts.unsupported ||
                v.counts.missing ||
                v.counts.participants ||
                v.counts.held ||
                v.resultSequence < phase.sequence ||
                (v.resultSequence === phase.sequence && v.revision !== phase.revision) ||
                v.revision < phase.revision
              )
                phase.faults++;
              phase.revision = v.revision;
              phase.sequence = v.resultSequence;
            }
            return result;
          },
        },
      },
      pristine: bytes,
      limits,
      allowedOrigin: ORIGIN,
      authority: AUTHORITY,
      timers,
    });
    releases.push(() => host.settle(endpoint.close()));
    const { transfer, fetch, release } = exchange(endpoint, trace);
    releases.push(async () => release());
    const wire = createLoopbackTransport({ base: 'http://' + AUTHORITY, fetch, timers });
    releases.push(() => wire.close());
    await wire.attach();
    const workbook = await wire.workbook();
    return {
      wire,
      timers,
      phase,
      resume: gate.resolve,
      revoke: () => f.authority.revokeGrant(token),
      host,
      digest,
      summary,
      close,
      transfer,
      workbook,
      counters: endpoint.counters,
    };
  } catch (e) {
    await close();
    throw e;
  }
}
